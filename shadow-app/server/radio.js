// Radio & Alarm (the warehouse laptop): the laptop opens an outbound
// WebSocket to /ws/radio (it is behind the router, so Render can't reach it)
// and keeps it open; a button in the page goes to the laptop at once over that
// socket, the laptop writes it into its own alarms.db (the one source of
// truth -- its AlarmEngine / RadioEngine read it) and answers with the state.
//
// One laptop. Auth: Authorization: Bearer <RADIO_TOKEN>. The last full setup
// the laptop sent (alarms, events, stations, weekly timer) is kept in
// Postgres: shown read-only while the laptop is offline, and a copy of it.

import crypto from "node:crypto";
import { WebSocketServer } from "ws";
import { getRadioSnapshot, saveRadioSnapshot } from "./db.js";

export const RADIO_COMMAND_TIMEOUT_MS = 5000;
const RADIO_UPLOAD_TIMEOUT_MS = 30000;
const RADIO_PING_MS = 25000;
// An audio upload of 8 MB is ~10.7 MB as base64.
const RADIO_MAX_PAYLOAD = 12 * 1024 * 1024;

export const RADIO_ACTIONS = new Set([
  "snapshot", "play", "stop", "volume", "station",
  "save_preset", "save_schedule",
  "set_alarm", "update_alarm", "delete_alarm", "toggle_alarm", "cancel_alarm",
  "save_event", "update_event", "delete_event", "toggle_event",
  "emergency", "upload_audio",
]);

let laptop = null; // { socket, connectedAt, remote, alive }
let lastSeen = null;
let lastState = null;
let snapshot = null;
let snapshotAt = null;
let snapshotKey = "";
let snapshotLoaded = false;
const pending = new Map(); // id -> { resolve, reject, timer, socket }

function radioToken() {
  return String(process.env.RADIO_TOKEN || "").trim();
}

function tokenFromRequest(req) {
  const authorization = String(req.headers.authorization || "").trim();
  if (authorization.toLowerCase().startsWith("bearer ")) return authorization.slice(7).trim();
  return String(req.headers["x-radio-token"] || "").trim();
}

function tokenMatches(given) {
  const wanted = radioToken();
  if (!wanted || !given) return false;
  const left = crypto.createHash("sha256").update(given).digest();
  const right = crypto.createHash("sha256").update(wanted).digest();
  return crypto.timingSafeEqual(left, right);
}

function refuseUpgrade(socket, status, text) {
  try {
    socket.write(`HTTP/1.1 ${status} ${text}\r\nConnection: close\r\nContent-Length: 0\r\n\r\n`);
  } catch {
    // gone already
  }
  socket.destroy();
}

async function loadSnapshotOnce() {
  if (snapshotLoaded) return;
  snapshotLoaded = true;
  try {
    const row = await getRadioSnapshot();
    if (row && !snapshot) {
      snapshot = row.data || null;
      snapshotAt = row.updated_at ? new Date(row.updated_at).toISOString() : null;
      snapshotKey = JSON.stringify(snapshot || null);
      if (!lastState && snapshot?.state) lastState = snapshot.state;
    }
  } catch (error) {
    snapshotLoaded = false;
    console.warn(`[radio] could not load the stored setup: ${error.message}`);
  }
}

// The laptop's full setup: kept in memory, stored when it changed.
function keepSnapshot(data) {
  if (!data || typeof data !== "object") return;
  snapshot = data;
  snapshotAt = new Date().toISOString();
  if (data.state) lastState = data.state;
  const key = JSON.stringify(data);
  if (key === snapshotKey) return;
  snapshotKey = key;
  saveRadioSnapshot(data).catch((error) => console.warn(`[radio] could not store the setup: ${error.message}`));
}

function onMessage(socket, raw) {
  lastSeen = new Date().toISOString();
  let message;
  try {
    message = JSON.parse(String(raw));
  } catch {
    return;
  }
  if (!message || typeof message !== "object") return;
  if (message.state && typeof message.state === "object") lastState = message.state;
  if (message.snapshot) keepSnapshot(message.snapshot);
  if (message.type === "heartbeat") {
    try {
      socket.send(JSON.stringify({ type: "heartbeat_ack", at: lastSeen }));
    } catch {
      // closing
    }
    return;
  }
  if (message.id && pending.has(message.id)) {
    const entry = pending.get(message.id);
    pending.delete(message.id);
    clearTimeout(entry.timer);
    entry.resolve(message);
  }
}

function onConnect(socket, req) {
  if (laptop?.socket && laptop.socket !== socket) {
    // One laptop: the new connection wins (a restart, a second copy).
    try {
      laptop.socket.close(4000, "replaced by a new connection");
    } catch {
      // gone
    }
  }
  const remote = String(req.headers["x-forwarded-for"] || req.socket?.remoteAddress || "").split(",")[0].trim();
  laptop = { socket, connectedAt: new Date().toISOString(), remote, alive: true };
  lastSeen = laptop.connectedAt;
  console.log(`[radio] laptop connected (${remote || "?"})`);
  socket.on("pong", () => {
    if (laptop?.socket === socket) laptop.alive = true;
    lastSeen = new Date().toISOString();
  });
  socket.on("message", (raw) => onMessage(socket, raw));
  socket.on("close", () => {
    for (const [id, entry] of pending) {
      if (entry.socket !== socket) continue;
      pending.delete(id);
      clearTimeout(entry.timer);
      entry.reject(new Error("The laptop went offline before it answered."));
    }
    if (laptop?.socket === socket) {
      laptop = null;
      console.log("[radio] laptop disconnected");
    }
  });
  socket.on("error", (error) => console.warn(`[radio] socket error: ${error.message}`));
  // Its setup at once (the page shows it).
  sendRadioCommand("snapshot").catch(() => {});
}

export function attachRadioSocket(server) {
  const wss = new WebSocketServer({ noServer: true, maxPayload: RADIO_MAX_PAYLOAD });
  server.on("upgrade", (req, socket, head) => {
    let pathname = "";
    try {
      pathname = new URL(req.url || "/", "http://localhost").pathname;
    } catch {
      pathname = "";
    }
    if (pathname !== "/ws/radio") {
      socket.destroy();
      return;
    }
    if (!radioToken()) {
      refuseUpgrade(socket, 503, "RADIO_TOKEN is not set");
      return;
    }
    if (!tokenMatches(tokenFromRequest(req))) {
      console.warn("[radio] connection refused: wrong or missing token");
      refuseUpgrade(socket, 401, "Unauthorized");
      return;
    }
    wss.handleUpgrade(req, socket, head, (ws) => onConnect(ws, req));
  });
  // Pings keep Render's proxy from closing an idle socket; two missed pongs
  // and the socket is dropped (the laptop reconnects).
  let missed = 0;
  const timer = setInterval(() => {
    if (!laptop) {
      missed = 0;
      return;
    }
    if (!laptop.alive) {
      missed += 1;
      if (missed >= 2) {
        console.warn("[radio] laptop missed 2 pings -- dropped");
        laptop.socket.terminate();
        missed = 0;
        return;
      }
    } else {
      missed = 0;
    }
    laptop.alive = false;
    try {
      laptop.socket.ping();
    } catch {
      // closing
    }
  }, RADIO_PING_MS);
  timer.unref?.();
  loadSnapshotOnce();
  return wss;
}

// A command to the laptop; resolves with its reply {id, ok, state, error, ...}.
// Offline = 409, no answer = 424 (never 503 / 504: the page reads those as
// "the app is restarting").
export function sendRadioCommand(action, value = null) {
  if (!RADIO_ACTIONS.has(action)) return Promise.reject(new Error(`Unknown radio action: ${action}`));
  const current = laptop;
  if (!current?.socket || current.socket.readyState !== 1) {
    return Promise.reject(Object.assign(new Error(`The laptop is offline${lastSeen ? ` (last seen ${lastSeen})` : ""}.`), { status: 409 }));
  }
  const id = crypto.randomUUID();
  const timeoutMs = action === "upload_audio" ? RADIO_UPLOAD_TIMEOUT_MS : RADIO_COMMAND_TIMEOUT_MS;
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      pending.delete(id);
      reject(Object.assign(new Error(`The laptop did not answer in ${Math.round(timeoutMs / 1000)} s.`), { status: 424 }));
    }, timeoutMs);
    pending.set(id, { resolve, reject, timer, socket: current.socket });
    try {
      current.socket.send(JSON.stringify({ id, action, value }));
    } catch (error) {
      pending.delete(id);
      clearTimeout(timer);
      reject(Object.assign(new Error(`Could not send to the laptop: ${error.message}`), { status: 409 }));
    }
  });
}

// Not connected to this process: the stored setup again (at most every 5 s)
// -- another copy of the app (a second Render instance, or one being
// replaced by a deploy) may hold the laptop's socket; its heartbeats store
// the setup every 20 s, so the page still shows it and when it was last seen.
let storedCheckedAt = 0;
let storedSeenAt = null;
async function refreshStoredSnapshot() {
  if (Date.now() - storedCheckedAt < 5000) return;
  storedCheckedAt = Date.now();
  try {
    const row = await getRadioSnapshot();
    if (!row) return;
    const at = row.updated_at ? new Date(row.updated_at).toISOString() : null;
    storedSeenAt = at;
    if (!snapshotAt || (at && at > snapshotAt)) {
      snapshot = row.data || null;
      snapshotAt = at;
      snapshotKey = JSON.stringify(snapshot || null);
      if (snapshot?.state) lastState = snapshot.state;
    }
  } catch {
    // keep what we have
  }
}

export async function getRadioStatus() {
  await loadSnapshotOnce();
  const connected = Boolean(laptop?.socket && laptop.socket.readyState === 1);
  if (!connected) await refreshStoredSnapshot();
  const seen = [lastSeen, storedSeenAt].filter(Boolean).sort().pop() || null;
  return {
    connected,
    // Heard of within the last minute, but by another copy of the app.
    connected_elsewhere: !connected && Boolean(storedSeenAt && Date.now() - Date.parse(storedSeenAt) < 60000),
    connected_at: laptop?.connectedAt || null,
    last_seen: seen,
    token_set: Boolean(radioToken()),
    state: lastState,
    snapshot,
    snapshot_at: snapshotAt,
  };
}
