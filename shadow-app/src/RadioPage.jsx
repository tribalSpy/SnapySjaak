// Radio & Alarm: the warehouse laptop's radio, weekly timer, alarms, one-time
// events and emergency -- the Streamlit page (radioalarm.py), from anywhere.
// Each button goes to the laptop over its WebSocket (server/radio.js); the
// laptop writes it into its own alarms.db, which stays the one source of truth.
import React, { useCallback, useEffect, useRef, useState } from "react";

const DAY_KEYS = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"];
const DAY_LABELS = { mon: "Monday", tue: "Tuesday", wed: "Wednesday", thu: "Thursday", fri: "Friday", sat: "Saturday", sun: "Sunday" };
const ZONES = ["Receiving", "Storage", "Packing", "Loading Dock", "Office"];
const ORDERS = [["music_then_voice", "Music, then voice"], ["voice_then_music", "Voice, then music"]];

function timeAgo(iso) {
  if (!iso) return "never";
  const seconds = Math.max(0, Math.round((Date.now() - Date.parse(iso)) / 1000));
  if (seconds < 60) return `${seconds} s ago`;
  if (seconds < 3600) return `${Math.round(seconds / 60)} min ago`;
  if (seconds < 86400) return `${Math.round(seconds / 3600)} h ago`;
  return new Date(iso).toLocaleString();
}

function stationName(url, presets) {
  if (!url) return "";
  return presets.find((preset) => preset.url && preset.url === url)?.name || "Custom URL";
}

function readFileBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || "").split(",").pop());
    reader.onerror = () => reject(reader.error || new Error("Could not read the file"));
    reader.readAsDataURL(file);
  });
}

function emptyAlarm(event) {
  return {
    name: "", zone: "Receiving", start_time: "08:00", duration: 15, music: "", voice: "", play_order: "music_then_voice",
    volume: 1, priority: true, enabled: true, days: [...DAY_KEYS],
    ...(event ? { event_date: new Date().toISOString().slice(0, 10) } : {}),
  };
}

// Create / edit an alarm or a one-time event: the Streamlit form's fields.
function RadioAlarmForm({ initial, event, audio, disabled, onSave, onCancel }) {
  const [form, setForm] = useState(() => ({ ...emptyAlarm(event), ...initial, music: initial?.music || "", voice: initial?.voice || "" }));
  const set = (key, value) => setForm((current) => ({ ...current, [key]: value }));
  const audioSelect = (key) => (
    <select value={form[key] || ""} onChange={(e) => set(key, e.target.value)}>
      <option value="">(none)</option>
      {form[key] && !audio.some((file) => file.name === form[key]) && <option value={form[key]}>{form[key]} (not in audio\)</option>}
      {audio.map((file) => <option key={file.name} value={file.name}>{file.name}</option>)}
    </select>
  );
  return (
    <div className="radio-form">
      <label>Name<input value={form.name} onChange={(e) => set("name", e.target.value)} placeholder={event ? "Event" : "Alarm"} /></label>
      <label>Zone<select value={form.zone} onChange={(e) => set("zone", e.target.value)}>
        {[...new Set([...ZONES, form.zone].filter(Boolean))].map((zone) => <option key={zone}>{zone}</option>)}
      </select></label>
      {event && <label>Date<input type="date" value={form.event_date} onChange={(e) => set("event_date", e.target.value)} /></label>}
      <label>Start time<input type="time" value={form.start_time} onChange={(e) => set("start_time", e.target.value)} /></label>
      <label>Duration (s)<input type="number" min={1} max={300} value={form.duration} onChange={(e) => set("duration", Number(e.target.value))} /></label>
      <label>Music{audioSelect("music")}</label>
      <label>Voice{audioSelect("voice")}</label>
      <label>Order<select value={form.play_order} onChange={(e) => set("play_order", e.target.value)}>
        {ORDERS.map(([value, label]) => <option key={value} value={value}>{label}</option>)}
      </select></label>
      <label>Volume {Math.round(form.volume * 100)}%<input type="range" min={0} max={1} step={0.05} value={form.volume} onChange={(e) => set("volume", Number(e.target.value))} /></label>
      <label className="checkbox-label"><input type="checkbox" checked={form.priority} onChange={(e) => set("priority", e.target.checked)} /><span>High priority</span></label>
      <label className="checkbox-label"><input type="checkbox" checked={form.enabled} onChange={(e) => set("enabled", e.target.checked)} /><span>Enabled</span></label>
      {!event && (
        <div className="radio-days">
          {DAY_KEYS.map((day) => (
            <label key={day} className="checkbox-label">
              <input type="checkbox" checked={form.days.includes(day)}
                onChange={(e) => set("days", e.target.checked ? DAY_KEYS.filter((d) => d === day || form.days.includes(d)) : form.days.filter((d) => d !== day))} />
              <span>{day.charAt(0).toUpperCase() + day.slice(1)}</span>
            </label>
          ))}
        </div>
      )}
      <div className="radio-actions">
        <button type="button" className="primary" disabled={disabled || !form.start_time} onClick={() => onSave({ ...form, music: form.music || null, voice: form.voice || null })}>Save</button>
        <button type="button" onClick={onCancel}>Cancel</button>
      </div>
    </div>
  );
}

function RadioItems({ title, event, items, audio, online, busy, send }) {
  const [editing, setEditing] = useState(null); // "new" | id
  const action = (name) => (event ? name.replace("alarm", "event") : name);
  const save = async (form) => {
    const ok = await send(editing === "new" ? (event ? "save_event" : "set_alarm") : action("update_alarm"), editing === "new" ? form : { ...form, id: editing });
    if (ok) setEditing(null);
  };
  return (
    <details className="data-table-card radio-card radio-fold">
      <summary>
        <strong>{title}</strong> <span className="muted">{items.length}{items.length ? ` · ${items.filter((item) => item.enabled).length} on` : ""}</span>
      </summary>
      <div className="radio-actions">
        <button type="button" disabled={!online || busy} onClick={() => setEditing(editing === "new" ? null : "new")}>{event ? "📅 New event" : "➕ New alarm"}</button>
      </div>
      {editing === "new" && <RadioAlarmForm event={event} audio={audio} disabled={!online || busy} onSave={save} onCancel={() => setEditing(null)} />}
      <div className="table-wrap">
        <table className="data-table">
          <thead>
            <tr><th>On</th>{event && <th>Date</th>}<th>Time</th><th>Name</th><th>Zone</th>{!event && <th>Days</th>}<th>Sound</th><th>Done today</th><th /></tr>
          </thead>
          <tbody>
            {items.map((item) => (
              <React.Fragment key={item.id}>
                <tr className={item.enabled ? "" : "radio-off"}>
                  <td><input type="checkbox" checked={item.enabled} disabled={!online || busy} title={item.enabled ? "Turn off" : "Turn on"}
                    onChange={(e) => send(action("toggle_alarm"), { id: item.id, enabled: e.target.checked })} /></td>
                  {event && <td>{item.event_date}</td>}
                  <td><strong>{item.start_time}</strong></td>
                  <td>{item.name}</td>
                  <td>{item.zone}</td>
                  {!event && <td>{DAY_KEYS.filter((day) => item.days.includes(day)).map((day) => day.slice(0, 2)).join(" ") || "(none)"}</td>}
                  <td className="muted" title={`Music: ${item.music || "none"}\nVoice: ${item.voice || "none"}\n${item.duration} s, volume ${Math.round(item.volume * 100)}%`}>
                    {item.music ? "🔔" : ""}{item.voice ? " 🗣" : ""} {item.duration} s
                  </td>
                  <td>{item.triggered ? "✓" : ""}</td>
                  <td className="radio-row-actions">
                    <button type="button" className="link-button" disabled={!online || busy} onClick={() => setEditing(editing === item.id ? null : item.id)}>Edit</button>
                    <button type="button" className="link-button" disabled={!online || busy}
                      onClick={() => { if (window.confirm(`Delete ${event ? "event" : "alarm"} "${item.name}" (${item.start_time})?`)) send(action("delete_alarm"), { id: item.id }); }}>Delete</button>
                  </td>
                </tr>
                {editing === item.id && (
                  <tr><td colSpan={event ? 9 : 9}>
                    <RadioAlarmForm initial={item} event={event} audio={audio} disabled={!online || busy} onSave={save} onCancel={() => setEditing(null)} />
                  </td></tr>
                )}
              </React.Fragment>
            ))}
            {!items.length && <tr><td colSpan={9} className="muted">{event ? "No events." : "No alarms yet."}</td></tr>}
          </tbody>
        </table>
      </div>
    </details>
  );
}

function RadioSchedule({ schedule, presets, online, busy, send }) {
  const [days, setDays] = useState(schedule);
  const [dirty, setDirty] = useState(false);
  useEffect(() => { if (!dirty) setDays(schedule); }, [schedule, dirty]);
  const set = (day, key, value) => { setDirty(true); setDays((current) => current.map((row) => (row.day === day ? { ...row, [key]: value } : row))); };
  const stations = presets.filter((preset) => preset.url);
  return (
    <details className="data-table-card radio-card radio-fold">
      <summary>
        <strong>🗓 Weekly radio timer</strong> <span className="muted">{days.filter((row) => row.enabled).length} of 7 days on{dirty ? " · not saved" : ""}</span>
      </summary>
      <div className="muted">The laptop follows these times even when nobody has a page open.</div>
      <div className="table-wrap">
        <table className="data-table">
          <thead><tr><th>Day</th><th>On</th><th>Start</th><th>Stop</th><th>Station</th><th>Volume</th></tr></thead>
          <tbody>
            {days.map((row) => {
              const preset = stations.find((item) => item.url === row.url);
              return (
                <tr key={row.day} className={row.enabled ? "" : "radio-off"}>
                  <td>{DAY_LABELS[row.day]}</td>
                  <td><input type="checkbox" checked={row.enabled} onChange={(e) => set(row.day, "enabled", e.target.checked)} /></td>
                  <td><input type="time" value={row.start} onChange={(e) => set(row.day, "start", e.target.value)} /></td>
                  <td><input type="time" value={row.stop} onChange={(e) => set(row.day, "stop", e.target.value)} /></td>
                  <td>
                    <select value={preset ? row.url : "__custom__"} onChange={(e) => { if (e.target.value !== "__custom__") set(row.day, "url", e.target.value); }}>
                      {stations.map((item) => <option key={item.slot} value={item.url}>{item.name}</option>)}
                      <option value="__custom__">Custom URL…</option>
                    </select>
                    {!preset && <input className="radio-url" value={row.url} placeholder="https://…" onChange={(e) => set(row.day, "url", e.target.value)} />}
                  </td>
                  <td><input type="range" min={0} max={100} value={row.volume} onChange={(e) => set(row.day, "volume", Number(e.target.value))} /> {row.volume}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <div className="radio-actions">
        <button type="button" className="primary" disabled={!online || busy || !dirty} onClick={async () => { if (await send("save_schedule", days)) setDirty(false); }}>Save weekly timer</button>
        {dirty && <button type="button" onClick={() => { setDirty(false); setDays(schedule); }}>Undo changes</button>}
      </div>
    </details>
  );
}

function RadioAudio({ audio, online, busy, send }) {
  const [replace, setReplace] = useState(false);
  const input = useRef(null);
  const upload = async (file) => {
    if (!file) return;
    if (file.size > 8 * 1024 * 1024) { window.alert("The file is larger than 8 MB."); return; }
    const base64 = await readFileBase64(file);
    await send("upload_audio", { name: file.name, base64, replace });
    if (input.current) input.current.value = "";
  };
  return (
    <details className="data-table-card radio-card radio-fold">
      <summary><strong>🎵 Sounds on the laptop</strong> <span className="muted">{audio.length}</span></summary>
      <div className="radio-card-head">
        <span className="radio-actions">
          <input ref={input} type="file" accept=".mp3,.wav,audio/mpeg,audio/wav" disabled={!online || busy} onChange={(e) => upload(e.target.files?.[0])} />
          <label className="checkbox-label"><input type="checkbox" checked={replace} onChange={(e) => setReplace(e.target.checked)} /><span>Replace a file with the same name</span></label>
        </span>
      </div>
      <div className="radio-audio-list">
        {audio.map((file) => <span key={file.name} className="radio-audio">{file.name} <small className="muted">{Math.round(file.size / 1024)} KB</small></span>)}
        {!audio.length && <span className="muted">No sounds listed.</span>}
      </div>
    </details>
  );
}

export default function RadioPage({ apiJson }) {
  const [status, setStatus] = useState(null);
  const [error, setError] = useState("");
  const [message, setMessage] = useState("");
  const [busy, setBusy] = useState(false);
  const [editSlot, setEditSlot] = useState(null);
  const [presetForm, setPresetForm] = useState({ name: "", url: "" });
  const [manualUrl, setManualUrl] = useState("");
  const [showUrl, setShowUrl] = useState(false);
  const [volume, setVolume] = useState(null);

  const load = useCallback(async () => {
    try {
      setStatus(await apiJson("/api/radio/status"));
      setError("");
    } catch (loadError) {
      setError(loadError.message);
    }
  }, [apiJson]);
  useEffect(() => {
    load();
    const timer = window.setInterval(load, 3000);
    return () => window.clearInterval(timer);
  }, [load]);

  // One command to the laptop; true when it did it.
  const send = useCallback(async (action, value = null) => {
    setBusy(true);
    setMessage("");
    try {
      const reply = await apiJson("/api/radio/command", { method: "POST", body: JSON.stringify({ action, value }) });
      if (reply?.ok === false) throw new Error(reply.error || "The laptop refused it.");
      setError("");
      await load();
      return true;
    } catch (sendError) {
      setError(sendError.message);
      return false;
    } finally {
      setBusy(false);
    }
  }, [apiJson, load]);

  if (!status) return error ? <div className="notice danger">{error}</div> : <div className="muted">Loading…</div>;
  const online = status.connected;
  const snap = status.snapshot || {};
  const state = status.state || snap.state || {};
  const presets = snap.presets || [];
  const audio = snap.audio || [];
  const shownVolume = volume ?? state.volume ?? 70;

  return (
    <div className="radio-page">
      {!status.token_set && <div className="notice danger">RADIO_TOKEN is not set on the server: the laptop can't connect. Set it in Render (Environment) and on the laptop (.env).</div>}
      {error && <div className="notice danger">{error} <button type="button" className="link-button" onClick={() => setError("")}>✕</button></div>}
      {message && <div className="notice info">{message}</div>}
      {state.emergency && (
        <div className="notice danger radio-emergency-banner">
          🚨 EMERGENCY ACTIVE on the laptop
          <button type="button" className="primary" disabled={!online || busy} onClick={() => send("emergency", "off")}>🛑 Reset emergency</button>
        </div>
      )}

      <div className="data-table-card radio-card radio-status">
        <div className="radio-emergency">
          <button type="button" className="danger" disabled={!online || busy || state.emergency}
            onClick={() => { if (window.confirm("Trigger the EMERGENCY alarm in the warehouse?")) send("emergency", "on"); }}>🚨 Emergency</button>
          {state.emergency && <button type="button" disabled={!online || busy} onClick={() => send("emergency", "off")}>🛑 Reset</button>}
        </div>
        <div>
          <span className={`radio-dot ${online ? "on" : "off"}`} />
          <strong>{online ? "Laptop online" : "Laptop offline"}</strong>
          <span className="muted"> · last seen {timeAgo(status.last_seen)}</span>
          {!online && snap.state && <span className="muted"> · showing the setup it sent {timeAgo(status.snapshot_at)} (read-only)</span>}
          {status.connected_elsewhere && <div className="notice">The laptop is connected to another copy of the app (a second Render instance, or one a deploy is replacing): buttons work only on the copy it is connected to. Set the service to 1 instance in Render, or wait a minute after a deploy.</div>}
        </div>
        <div className="radio-now">
          {state.playing ? "▶" : "⏹"} <strong>{state.playing ? (state.station || stationName(state.station_url, presets) || "Playing") : "Stopped"}</strong>
          <span className="muted"> · volume {state.volume ?? "?"} · {state.source === "schedule" ? "weekly timer" : "manual"}</span>
          {state.override === "__SILENCE__" && <span className="radio-tag">🔕 an alarm is playing (radio muted)</span>}
        </div>
        <div className="muted">
          Next alarm: {state.alarm ? <strong>{state.alarm}</strong> : "none"}{state.alarm_name ? ` ${state.alarm_name}` : ""}
          {state.alarm_day && state.alarm_day !== state.laptop_time?.slice(0, 10) ? ` (${state.alarm_day})` : ""}
          {state.laptop_time ? ` · laptop clock ${state.laptop_time.slice(11, 16)}` : ""}
        </div>
      </div>

      <div className="data-table-card radio-card">
        <div className="radio-card-head"><h3>📻 Radio</h3></div>
        <div className="radio-controls">
          <button type="button" className="primary" disabled={!online || busy} onClick={() => send("play", { url: state.station_url || undefined })}>▶ Play</button>
          <button type="button" disabled={!online || busy} onClick={() => send("stop")}>⏹ Stop</button>
          <button type="button" disabled={!online || busy} onClick={() => send("volume", "-5")} title="Volume -5">🔉 −</button>
          <input type="range" min={0} max={100} value={shownVolume} disabled={!online}
            onChange={(e) => setVolume(Number(e.target.value))}
            onPointerUp={() => { if (volume !== null) send("volume", { set: volume }).finally(() => setVolume(null)); }}
            onKeyUp={() => { if (volume !== null) send("volume", { set: volume }).finally(() => setVolume(null)); }} />
          <span className="radio-volume">{shownVolume}</span>
          <button type="button" disabled={!online || busy} onClick={() => send("volume", "+5")} title="Volume +5">🔊 +</button>
          <button type="button" className={`link-button${showUrl ? " on" : ""}`} title="Play a manual stream URL" onClick={() => setShowUrl((value) => !value)}>🔗 URL</button>
        </div>
        <div className="radio-stations">
          {presets.map((preset) => (
            <div key={preset.slot} className={`radio-station${preset.url && preset.url === state.station_url ? " on" : ""}`}>
              <button type="button" disabled={!online || busy || !preset.url} title={preset.url || "No URL yet"} onClick={() => send("station", preset.slot)}>
                {preset.name || `Preset ${preset.slot}`}
              </button>
              <button type="button" className="link-button" disabled={!online} title="Edit name / URL"
                onClick={() => { setEditSlot(editSlot === preset.slot ? null : preset.slot); setPresetForm({ name: preset.name, url: preset.url }); }}>✏️</button>
            </div>
          ))}
        </div>
        {editSlot && (
          <div className="radio-form">
            <label>Name<input value={presetForm.name} onChange={(e) => setPresetForm((f) => ({ ...f, name: e.target.value }))} /></label>
            <label className="radio-wide">Stream URL<input value={presetForm.url} onChange={(e) => setPresetForm((f) => ({ ...f, url: e.target.value }))} placeholder="https://…" /></label>
            <div className="radio-actions">
              <button type="button" className="primary" disabled={!online || busy} onClick={async () => { if (await send("save_preset", { slot: editSlot, ...presetForm })) setEditSlot(null); }}>Save preset {editSlot}</button>
              <button type="button" onClick={() => setEditSlot(null)}>Cancel</button>
            </div>
          </div>
        )}
        {showUrl && (
        <div className="radio-controls">
          <input className="radio-url" value={manualUrl} placeholder="Manual stream URL (https://…)" onChange={(e) => setManualUrl(e.target.value)} />
          <button type="button" disabled={!online || busy || !/^https?:\/\//i.test(manualUrl.trim())} onClick={() => send("play", { url: manualUrl.trim() })}>▶ Play this URL</button>
        </div>
        )}
      </div>

      <RadioSchedule schedule={snap.schedule || []} presets={presets} online={online} busy={busy} send={send} />
      <RadioItems title="⏰ Alarms" items={snap.alarms || []} audio={audio} online={online} busy={busy} send={send} />
      <RadioItems title="📅 One-time events" event items={snap.events || []} audio={audio} online={online} busy={busy} send={send} />
      <RadioAudio audio={audio} online={online} busy={busy} send={send} />
    </div>
  );
}
