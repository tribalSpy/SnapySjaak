// Sales manager (Portugal first): new-account intake forms (filled in the
// app during a visit, or by the shop itself through a one-time link without
// a login), shop visits with their reports, and follow-ups (also a task in
// the Tasks widget). Everything lives in its own sales_* tables
// (server/db.js); the PT / ES Connect customers are only read (customer_map).
// Customers (PT + ES): the Connect customer cards uploaded here, Klant
// inzicht's purchase figures and a map (src/iberia-geo.js). Phase 2 adds
// sales history, Fust uit and transport.
import crypto from "node:crypto";
import { dbQuery, isDatabaseEnabled } from "./db.js";
import { createSystemTask } from "./tasks.js";

// "lead": a possible customer found online (OpenStreetMap) near our customers.
// "submitted": a signed new-account form is in, waiting for the financial
// control; only "Activate" (after that check) makes it active for purchases.
export const SALES_ACCOUNT_STATUSES = ["lead", "prospect", "submitted", "active", "lost"];
export const SALES_INTAKE_STATUSES = ["draft", "sent", "submitted", "approved", "rejected"];
export const SALES_VISIT_STATUSES = ["planned", "done", "cancelled"];
// Connect writes the land as "POR" / "SPA" (klant gegevens and the cards).
export const SALES_PT_LANDS = new Set(["PT", "P", "PRT", "POR", "PORTUGAL"]);
export const SALES_ES_LANDS = new Set(["ES", "E", "ESP", "SPA", "SPAIN", "SPANJE", "ESPANA", "ESPAÑA"]);
// "PT" / "ES" for a land as Connect writes it, else "".
export function salesCountryOf(land) {
  const key = String(land || "").trim().toUpperCase();
  if (SALES_PT_LANDS.has(key)) return "PT";
  if (SALES_ES_LANDS.has(key)) return "ES";
  return "";
}
const INTAKE_LINK_DAYS = 14;

// The form's fields (all text) -- anything else in a posted form is dropped.
export const SALES_INTAKE_FIELDS = [
  "legal_form", "company_name", "trading_name", "nif", "address", "postcode", "city", "district",
  "owner", "contact_name", "contact_position", "phone", "mobile", "email", "website",
  "iban", "bic", "payment_method", "notes",
];

function text(value, max = 500) {
  return String(value ?? "").trim().slice(0, max);
}
function isoDay(value) {
  const day = text(value, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(day) ? day : "";
}
function hhmm(value) {
  const time = text(value, 5);
  return /^\d{2}:\d{2}$/.test(time) ? time : "";
}
function id(value) {
  const number = Number(value);
  return Number.isInteger(number) && number > 0 ? number : 0;
}
export function hashIntakeToken(token) {
  return crypto.createHash("sha256").update(String(token || "")).digest("hex");
}

// ---- Checks (also used by the page) ---------------------------------------
// Portuguese NIF: 9 digits, the last a mod-11 check digit.
export function validPtNif(value) {
  const digits = String(value || "").replace(/\s+/g, "");
  if (!/^\d{9}$/.test(digits)) return false;
  let sum = 0;
  for (let index = 0; index < 8; index += 1) sum += Number(digits[index]) * (9 - index);
  const rest = 11 - (sum % 11);
  return (rest >= 10 ? 0 : rest) === Number(digits[8]);
}
// IBAN: mod 97 = 1.
export function validIban(value) {
  const iban = String(value || "").replace(/\s+/g, "").toUpperCase();
  if (!/^[A-Z]{2}\d{2}[A-Z0-9]{10,30}$/.test(iban)) return false;
  const moved = `${iban.slice(4)}${iban.slice(0, 4)}`.replace(/[A-Z]/g, (letter) => String(letter.charCodeAt(0) - 55));
  let rest = 0;
  for (const digit of moved) rest = (rest * 10 + Number(digit)) % 97;
  return rest === 1;
}

function cleanIntakeData(source) {
  const data = {};
  for (const key of SALES_INTAKE_FIELDS) data[key] = text(source?.[key], key === "notes" || key === "address" ? 1000 : 200);
  data.nif = data.nif.replace(/\s+/g, "");
  data.iban = data.iban.replace(/\s+/g, "").toUpperCase();
  data.bic = data.bic.replace(/\s+/g, "").toUpperCase();
  return data;
}

// A signature: a small PNG data URL (the canvas drawing), else empty.
function cleanSignature(value) {
  const signature = String(value || "");
  return /^data:image\/png;base64,[A-Za-z0-9+/=]+$/.test(signature) && signature.length < 250000 ? signature : "";
}

// What a submitted form still lacks (the shop sees it before it can send).
export function intakeProblems(data, signature, signedName) {
  const problems = [];
  if (!data.company_name) problems.push("company name");
  if (!validPtNif(data.nif)) problems.push("a valid NIF (9 digits)");
  if (!data.address || !/^\d{4}-\d{3}$/.test(data.postcode) || !data.city) problems.push("address, postcode (0000-000) and city");
  if (!data.contact_name) problems.push("contact person");
  if (!data.email.includes("@")) problems.push("email address");
  if (data.iban && !validIban(data.iban)) problems.push("a valid IBAN (or leave it empty)");
  if (!signature) problems.push("signature");
  if (!signedName) problems.push("the name of who signs");
  return problems;
}

// ---- Rows -----------------------------------------------------------------
function accountRow(row) {
  return row ? { ...row, id: Number(row.id) } : null;
}
function intakeRow(row, { withSignature = false } = {}) {
  if (!row) return null;
  const out = { ...row, id: Number(row.id), account_id: row.account_id ? Number(row.account_id) : null, has_signature: Boolean(row.signature_png) };
  delete out.token_hash;
  if (!withSignature) delete out.signature_png;
  return out;
}
function visitRow(row) {
  return row ? { ...row, id: Number(row.id), account_id: Number(row.account_id) } : null;
}
function followupRow(row) {
  if (!row) return null;
  const done = Boolean(row.done_at) || row.task_status === "done";
  return { ...row, id: Number(row.id), account_id: Number(row.account_id), visit_id: row.visit_id ? Number(row.visit_id) : null, done };
}

const ACCOUNT_COLUMNS = ["status", "connect_code", "name", "legal_form", "nif", "address", "postcode", "city", "district", "phone", "mobile", "email",
  "website", "contact_name", "contact_position", "owner", "salesman", "notes"];
function cleanAccount(source, current = {}) {
  const out = {};
  for (const key of ACCOUNT_COLUMNS) {
    const value = source?.[key] === undefined ? current[key] : source[key];
    out[key] = text(value, key === "notes" || key === "address" ? 2000 : 200);
  }
  out.status = SALES_ACCOUNT_STATUSES.includes(out.status) ? out.status : "prospect";
  out.connect_code = out.connect_code.toUpperCase();
  return out;
}

// ---- Settings -------------------------------------------------------------
function normalizeSettings(value) {
  const source = value && typeof value === "object" ? value : {};
  return {
    seller_name: text(source.seller_name, 200) || "Sjaak van der Vijver B.V.",
    seller_address: text(source.seller_address, 400) || "Jupiter 322, 2675 LW Honselersdijk, Netherlands",
    seller_phone: text(source.seller_phone, 80),
    seller_email: text(source.seller_email, 120),
    seller_vat: text(source.seller_vat, 60),
    bank_text: text(source.bank_text, 600),
    logo: text(source.logo, 200) || "/logosjaak.png",
    terms_url: text(source.terms_url, 300),
    notify_emails: text(source.notify_emails, 600),
    // Where a signed new-account form goes for processing and the financial
    // control before the customer is activated (e.g. support@...).
    control_emails: text(source.control_emails, 600),
    // Our webshop and its demo login (for showing it to a shop on a visit).
    webshop_url: /^https?:\/\//i.test(text(source.webshop_url, 300)) ? text(source.webshop_url, 300) : "",
    webshop_login: text(source.webshop_login, 160),
    webshop_password: text(source.webshop_password, 160),
  };
}
async function readSalesSettings() {
  if (!isDatabaseEnabled()) return normalizeSettings(null);
  const result = await dbQuery("SELECT value FROM sales_settings WHERE key = 'config'");
  return normalizeSettings(result.rows[0]?.value);
}
async function writeSalesSettings(value, by) {
  const normalized = normalizeSettings(value);
  await dbQuery(
    `INSERT INTO sales_settings (key, value, updated_by, updated_at) VALUES ('config', $1, $2, now())
     ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_by = EXCLUDED.updated_by, updated_at = now()`,
    [JSON.stringify(normalized), by || ""],
  );
  return normalized;
}
// What the shop sees of our settings (no notification addresses).
function publicSettings(settings) {
  const { notify_emails: _hidden, webshop_url: _shop, webshop_login: _login, webshop_password: _password, ...rest } = settings;
  return rest;
}

// ---- Accounts -------------------------------------------------------------
async function insertAccount(fields, by) {
  const clean = cleanAccount(fields);
  const result = await dbQuery(
    `INSERT INTO sales_accounts (${ACCOUNT_COLUMNS.join(", ")}, created_by)
     VALUES (${ACCOUNT_COLUMNS.map((_, index) => `$${index + 1}`).join(", ")}, $${ACCOUNT_COLUMNS.length + 1}) RETURNING *`,
    [...ACCOUNT_COLUMNS.map((key) => clean[key]), by || ""],
  );
  return accountRow(result.rows[0]);
}
async function updateAccount(accountId, fields) {
  const current = (await dbQuery("SELECT * FROM sales_accounts WHERE id = $1", [accountId])).rows[0];
  if (!current) return null;
  const clean = cleanAccount(fields, current);
  const result = await dbQuery(
    `UPDATE sales_accounts SET ${ACCOUNT_COLUMNS.map((key, index) => `${key} = $${index + 2}`).join(", ")}, updated_at = now() WHERE id = $1 RETURNING *`,
    [accountId, ...ACCOUNT_COLUMNS.map((key) => clean[key])],
  );
  return accountRow(result.rows[0]);
}
// A PT / ES Connect customer gets its account row the first time it is used.
async function accountForConnectCode(code, ptCustomers, by) {
  const key = text(code, 40).toUpperCase();
  if (!key) return null;
  const existing = (await dbQuery("SELECT * FROM sales_accounts WHERE upper(connect_code) = $1 ORDER BY id LIMIT 1", [key])).rows[0];
  if (existing) return accountRow(existing);
  const customer = (await ptCustomers()).find((entry) => entry.code === key);
  const card = (await dbQuery("SELECT data FROM sales_customer_cards WHERE code = $1", [key]).catch(() => ({ rows: [] }))).rows[0]?.data || null;
  if (!customer && !card) {
    // A former customer (relation list only): a prospect again, never active
    // before the financial control.
    const old = (await dbQuery("SELECT country, data FROM sales_former_customers WHERE code = $1", [key]).catch(() => ({ rows: [] }))).rows[0];
    if (!old) return null;
    return insertAccount({
      status: "prospect", connect_code: key, name: old.data?.name || key, address: old.data?.address || "", city: old.data?.city || "", postcode: old.data?.postcode || "",
      phone: old.data?.phone_broken ? "" : old.data?.phone || "", notes: `Former customer (Connect ${key}); details from the old relation list, may be out of date.`,
    }, by);
  }
  const phone = card && !card.phone_broken ? card.phone : "";
  const contact = card?.contacts?.[0] || null;
  return insertAccount({
    status: "active", connect_code: key, name: card?.name || customer?.name || key,
    address: card?.address || "", city: card?.city || customer?.city || "", postcode: card?.postcode || customer?.postcode || "",
    phone, contact_name: contact?.name || "", contact_position: contact?.role || "",
  }, by);
}

// ---- Connect customer cards (Sales manager › Customers) ---------------------
// Connect's "klantkaart" print saved as CSV (";"): a block per customer that
// starts with "Verkorte naam :;<code>;Rekening :;<account>", the name on the
// next line, then Adres / Postcode / Plaats (two columns: the second is the
// other address when there is one), Land, Telefoon, the contacts, remarks,
// language, credit limit, payment term and codes 1-9. Connect writes the text
// in code page 850 (ñ = byte 0xA4); a file saved again as UTF-8 also reads.
const CP850_HIGH = "ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜø£Ø×ƒáíóúñÑªº¿®¬½¼¡«»░▒▓│┤ÁÂÀ©╣║╗╝¢¥┐└┴┬├─┼ãÃ╚╔╩╦╠═╬¤ðÐÊËÈıÍÎÏ┘┌█▄¦Ì▀ÓßÔÒõÕµþÞÚÛÙýÝ¯´­±‗¾¶§÷¸°¨·¹³²■ ";
export function decodeConnectText(buffer) {
  const bytes = Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer || []);
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes).replace(/^﻿/, "");
  } catch {
    let out = "";
    for (const byte of bytes) out += byte < 128 ? String.fromCharCode(byte) : CP850_HIGH[byte - 128];
    return out;
  }
}
export function parseConnectCustomerCards(textValue) {
  const cards = [];
  let card = null;
  let mode = "";
  const both = (cells) => [text(cells[1], 200), text(cells[2], 200)];
  for (const raw of String(textValue || "").split(/\r?\n/)) {
    const cells = raw.split(";").map((cell) => cell.trim());
    const label = cells[0] || "";
    if (/^=+$/.test(label)) { mode = ""; continue; }
    if (/^Verkorte naam/i.test(label)) {
      card = { code: text(cells[1], 40).toUpperCase(), account: text(cells[3], 40), name: "", name2: "", contacts: [], notes: [], codes: {} };
      if (card.code) cards.push(card);
      mode = "name";
      continue;
    }
    if (!card) continue;
    if (/^-+$/.test(label)) {
      if (mode === "contacthead") mode = "contacts";
      else mode = "";
      continue;
    }
    if (mode === "name") {
      if (!card.name) { card.name = text(label, 200); card.name2 = text(cells[1], 200); } else if (label) card.name2 = [card.name2, text(label, 200)].filter(Boolean).join(" ");
      continue;
    }
    if (/^Opmerkingen/i.test(label)) { mode = "notes"; continue; }
    if (/^Adres\b/i.test(label)) { [card.address, card.address2] = both(cells); mode = ""; continue; }
    if (/^Postcode\b/i.test(label)) { [card.postcode, card.postcode2] = both(cells); continue; }
    if (/^Plaats\b/i.test(label)) { [card.city, card.city2] = both(cells); continue; }
    if (/^Land\b/i.test(label)) { card.land = text(cells[1], 20).toUpperCase(); card.land_name = text(cells[2], 60); continue; }
    if (/^Telefoon\s*:/i.test(label)) { card.phone = text(cells[1], 40); card.bank_name = text(cells[3], 80); continue; }
    if (/^Tel\.prive/i.test(label)) { card.phone2 = text(cells[1], 40); card.bank_number = text(cells[3], 80); continue; }
    if (/^Telefax/i.test(label)) { card.fax = text(cells[1], 40); continue; }
    if (/^Modem/i.test(label)) continue;
    if (/^Kontakt persoon/i.test(label)) { mode = "contacthead"; continue; }
    if (mode === "contacts") {
      if (label) card.contacts.push({ name: text(label, 120), role: text(cells[1], 120), phone: text(cells[2], 40) });
      continue;
    }
    if (mode === "notes") {
      const note = cells.filter(Boolean).join(" ");
      if (note) card.notes.push(text(note, 300));
      continue;
    }
    if (/^Taal-code/i.test(label)) { card.language = text(cells[2], 20).replace(/[()]/g, ""); card.credit_limit = Number(cells[4]) || 0; continue; }
    if (/^Valuta-code/i.test(label)) { card.currency = text(cells[1], 10); continue; }
    if (/^TariefGrp/i.test(label)) { card.tariff_group = cells.slice(1, 4).filter(Boolean).join(" / "); continue; }
    if (/^Betalingsconditie/i.test(label)) { card.payment_term = text(cells[1], 20); continue; }
    if (/^Bankrelatie/i.test(label)) { card.commission = text(cells[3], 40); continue; }
    if (label === "Code" && cells[3]) { card.codes[text(cells[1], 4)] = text(cells[3], 120); continue; }
  }
  for (const entry of cards) {
    // A second column equal to the first is the same address.
    if (entry.address2 === entry.address) entry.address2 = "";
    if (entry.postcode2 === entry.postcode) entry.postcode2 = "";
    if (entry.city2 === entry.city) entry.city2 = "";
    // A phone that went through Excel ("3,51263E+11") lost its digits.
    entry.phone_broken = /\d[.,]\d+E\+\d+/i.test(entry.phone || "");
    entry.country = salesCountryOf(entry.land);
  }
  return cards;
}
// New values fill in or replace; an empty value never wipes a known one.
function mergeCard(current, next) {
  const out = { ...(current || {}) };
  for (const [key, value] of Object.entries(next || {})) {
    if (Array.isArray(value)) { if (value.length) out[key] = value; continue; }
    if (value && typeof value === "object") { if (Object.keys(value).length) out[key] = value; continue; }
    if (key === "phone" && next.phone_broken && current?.phone && !current.phone_broken) continue;
    if (key === "phone_broken" && next.phone_broken && current?.phone && !current.phone_broken) continue;
    if (value !== "" && value !== null && value !== undefined && value !== 0) out[key] = value;
    else if (!(key in out)) out[key] = value;
  }
  return out;
}
async function importCustomerCards(buffer, fileName, by) {
  const cards = parseConnectCustomerCards(decodeConnectText(buffer));
  if (!cards.length) throw new Error("No customer cards found (expected Connect's klantkaart print: \"Verkorte naam :;<code>;Rekening :;…\")");
  const kept = cards.filter((card) => card.country);
  const skipped = cards.filter((card) => !card.country).map((card) => `${card.code} (${card.land || "?"})`);
  const existing = new Map((await dbQuery("SELECT code, data FROM sales_customer_cards WHERE code = ANY($1::text[])", [kept.map((card) => card.code)])).rows.map((row) => [row.code, row.data]));
  let added = 0;
  let updated = 0;
  for (const card of kept) {
    const merged = mergeCard(existing.get(card.code), card);
    if (existing.has(card.code)) updated += 1; else added += 1;
    await dbQuery(
      `INSERT INTO sales_customer_cards (code, account, country, data, source_file, imported_by, imported_at) VALUES ($1, $2, $3, $4, $5, $6, now())
       ON CONFLICT (code) DO UPDATE SET account = COALESCE(NULLIF(EXCLUDED.account, ''), sales_customer_cards.account), country = EXCLUDED.country,
         data = EXCLUDED.data, source_file = EXCLUDED.source_file, imported_by = EXCLUDED.imported_by, imported_at = now()`,
      [card.code, card.account || "", card.country, JSON.stringify(merged), text(fileName, 200), by || ""],
    );
  }
  return {
    cards: kept.length, added, updated, skipped,
    by_country: kept.reduce((counts, card) => ({ ...counts, [card.country]: (counts[card.country] || 0) + 1 }), {}),
    broken_phones: kept.filter((card) => card.phone_broken).length,
  };
}

// ---- Connect "Relatie Lijst" (all customers, old and current) ------------------
// Connect's relation list print saved as CSV: per customer code a block of
// lines -- code; name; address; phone / "Rekeningnr"; name 2; postcode; town /
// account; land / other address; phone 2 / other postcode; country name --
// with page headers in between. Codes that start with "*" are marked in
// Connect (kept, flagged). A Spanish postcode that lost its leading 0 in
// Excel (8340) gets it back; a phone that went through Excel is flagged.
export function isConnectRelationList(textValue) {
  return /Relatie Lijst/i.test(String(textValue || "").slice(0, 3000)) || /^\s*Rekeningnr\s*;/m.test(String(textValue || "").slice(0, 20000));
}
export function parseConnectRelationList(textValue) {
  const lines = String(textValue || "").split(/\r\n|\r|\n|\u0085/);
  const cells = (line) => String(line || "").split(";").map((cell) => cell.trim());
  const rows = [];
  for (let index = 0; index < lines.length - 2; index += 1) {
    const second = cells(lines[index + 1]);
    if (second[0] !== "Rekeningnr") continue;
    const first = cells(lines[index]);
    const third = cells(lines[index + 2]);
    const fourth = cells(lines[index + 3]);
    const fifth = cells(lines[index + 4]);
    const rawCode = text(first[0], 40);
    const code = rawCode.replace(/^\*+/, "").trim().toUpperCase();
    if (!code || !/^\d+$/.test(third[0] || "")) continue;
    const land = text(third[1], 20).toUpperCase();
    const country = salesCountryOf(land);
    let postcode = text(second[2], 20);
    if (country === "ES" && /^\d{4}$/.test(postcode)) postcode = `0${postcode}`;
    let postcode2 = text(fifth[0], 20);
    if (country === "ES" && /^\d{4}$/.test(postcode2)) postcode2 = `0${postcode2}`;
    const phone = text(first[3], 40);
    const row = {
      code, marked: rawCode.startsWith("*"), account: text(third[0], 40), land, country,
      name: text(first[1], 200), name2: text(second[1], 200), address: text(first[2], 200), postcode, city: text(second[3], 120),
      phone, phone_broken: /\d[.,]\d+E\+\d+/i.test(phone),
      address2: text(fourth[0], 200), phone2: /\d[.,]\d+E\+\d+/i.test(fourth[1] || "") ? "" : text(fourth[1], 40), postcode2, country_name: text(fifth[1], 60),
    };
    if (row.address2 === row.address) row.address2 = "";
    if (row.postcode2 === row.postcode) row.postcode2 = "";
    rows.push(row);
    index += 2;
  }
  return rows;
}
const formerGeoJob = { running: false, towns: 0, done: 0, found: 0, started_at: "", finished_at: "", error: "" };
// The towns of the former customers that were not looked up yet (Nominatim,
// town + postcode only, one a second, in the background).
async function placeFormerTowns() {
  if (formerGeoJob.running) return;
  const rows = (await dbQuery("SELECT country, data->>'city' AS city, data->>'postcode' AS postcode FROM sales_former_customers")).rows;
  const known = new Set((await dbQuery("SELECT key FROM sales_geo_cache")).rows.map((row) => row.key));
  const towns = new Map();
  for (const row of rows) {
    if (!row.city || !["PT", "ES"].includes(row.country)) continue;
    const key = townKey(row.country, row.city, row.postcode);
    if (!known.has(key) && !towns.has(key)) towns.set(key, { country: row.country, city: row.city, postcode: row.postcode });
  }
  Object.assign(formerGeoJob, { running: true, towns: towns.size, done: 0, found: 0, started_at: new Date().toISOString(), finished_at: "", error: "" });
  try {
    for (const town of towns.values()) {
      const point = await townPoint(town).catch(() => null);
      formerGeoJob.done += 1;
      if (point) formerGeoJob.found += 1;
    }
  } catch (error) {
    formerGeoJob.error = error instanceof Error ? error.message : String(error);
  } finally {
    formerGeoJob.running = false;
    formerGeoJob.finished_at = new Date().toISOString();
  }
}
// Towns still to look up after a restart (or a lookup that failed): tried
// again when the customer list is opened -- not more than every 30 minutes.
function resumeFormerTowns() {
  if (formerGeoJob.running) return;
  const last = Date.parse(formerGeoJob.finished_at || "") || 0;
  if (last && Date.now() - last < 30 * 60 * 1000) return;
  formerGeoJob.finished_at = new Date().toISOString();
  placeFormerTowns().catch((error) => console.error("Former customer towns:", error?.message || error));
}
async function importRelationList(textValue, fileName, by) {
  const rows = parseConnectRelationList(textValue);
  if (!rows.length) throw new Error("No customers found in the relation list");
  const kept = rows.filter((row) => row.country);
  const skipped = rows.filter((row) => !row.country).map((row) => `${row.code} (${row.land || "?"})`);
  const existing = new Map((await dbQuery("SELECT code, data FROM sales_former_customers WHERE code = ANY($1::text[])", [kept.map((row) => row.code)])).rows.map((row) => [row.code, row.data]));
  let added = 0;
  let updated = 0;
  for (const row of kept) {
    const merged = mergeCard(existing.get(row.code), row);
    if (existing.has(row.code)) updated += 1; else added += 1;
    await dbQuery(
      `INSERT INTO sales_former_customers (code, account, country, data, source_file, imported_by, imported_at) VALUES ($1, $2, $3, $4, $5, $6, now())
       ON CONFLICT (code) DO UPDATE SET account = COALESCE(NULLIF(EXCLUDED.account, ''), sales_former_customers.account), country = EXCLUDED.country,
         data = EXCLUDED.data, source_file = EXCLUDED.source_file, imported_by = EXCLUDED.imported_by, imported_at = now()`,
      [row.code, row.account, row.country, JSON.stringify(merged), text(fileName, 200), by || ""],
    );
  }
  placeFormerTowns().catch((error) => console.error("Former customer towns:", error?.message || error));
  return {
    kind: "relations", relations: kept.length, added, updated, skipped,
    accounts: new Set(kept.map((row) => row.account)).size,
    by_country: kept.reduce((counts, row) => ({ ...counts, [row.country]: (counts[row.country] || 0) + 1 }), {}),
    broken_phones: kept.filter((row) => row.phone_broken).length,
  };
}

// The customer table: every PT / ES customer we know -- its card, its
// klant gegevens entry, its Klant inzicht figures (purchase value per month,
// groups, vs last year) and what the sales manager has on it (account,
// visits, follow-ups). One row per Connect code; the page groups codes of one
// Connect account (Rekening) into a company.
// Transport companies are in Connect as customers too (for their invoices).
// They are left out of the customer lists (Customers, Visits, Dashboard) and
// shown in Carriers instead: a code filed under a carrier, a name that says
// transport / logistics, or a name that holds a carrier's whole name -- unless
// it was marked "not a transport company" (sales_settings not_carriers).
const TRANSPORT_NAME = /transport|logisti|\bcargo\b|\bfreight\b|\bspedi/i;
const CARRIER_NAME_STOP = new Set(["transportes", "transporte", "transports", "transport", "trans", "logistic", "logistics", "logistica", "grupo", "group", "flowers", "flores", "sl", "sa", "lda", "bv", "j"]);
async function readNotCarrierCodes() {
  const row = (await dbQuery("SELECT value FROM sales_settings WHERE key = 'not_carriers'").catch(() => ({ rows: [] }))).rows[0];
  return new Set((Array.isArray(row?.value?.codes) ? row.value.codes : []).map((code) => String(code).toUpperCase()));
}
async function carrierDetector() {
  const [carriers, notCarriers] = await Promise.all([
    dbQuery("SELECT id, name, connect_codes FROM sales_carriers").catch(() => ({ rows: [] })),
    readNotCarrierCodes(),
  ]);
  const byCode = new Map();
  for (const row of carriers.rows) for (const code of row.connect_codes || []) byCode.set(String(code).toUpperCase(), Number(row.id));
  const names = carriers.rows.map((row) => {
    const plain = plainName(row.name);
    const core = plain.split(" ").filter((word) => !CARRIER_NAME_STOP.has(word)).join(" ");
    return { id: Number(row.id), plain, core };
  });
  return (code, name) => {
    const key = String(code || "").toUpperCase();
    if (byCode.has(key)) return { carrier_id: byCode.get(key), how: "filed" };
    if (notCarriers.has(key)) return null;
    const plain = ` ${plainName(name)} `;
    const whole = names.find((entry) => entry.plain.length >= 4 && plain.includes(` ${entry.plain} `));
    if (!whole && !TRANSPORT_NAME.test(String(name || ""))) return null;
    const guess = whole || names.find((entry) => entry.core.length >= 5 && plain.includes(` ${entry.core} `));
    return { carrier_id: guess ? guess.id : null, how: "name" };
  };
}
// A former customer that is also a possible customer from OpenStreetMap (the
// same shop, maybe under a new name / owner): one row -- the former customer
// gets the OSM shop's name, position, phone and sales account, the possible
// customer row goes. Same phone (last 9 digits), or the same town (name,
// postcode or within 5 km) and a shared word of the name that is not just
// "florist" / "flowers" / "garden".
const SHOP_NAME_STOP = new Set(["floristeria", "floristerias", "florista", "floristas", "floristaria", "flores", "flor", "flors", "fleurs", "fleur", "flowers", "flower", "plantas", "planta", "plants", "jardin", "jardineria", "jardim", "jardinagem", "garden", "centro", "center", "centre", "viveros", "vivero", "viveiro", "viveiros", "arte", "deco", "decoracion", "decoracao", "casa", "loja", "tienda", "shop", "comercio", "unipessoal", "lda", "limitada", "sociedad", "comercial", "hijos", "filhos", "irmaos", "hermanos", "store", "estudio", "studio", "eventos", "nova", "novo", "nuevo", "nueva", "santa", "santo", "sao", "san"]);
function nameWords(value) {
  return new Set(plainName(value).split(" ").filter((word) => word.length >= 4 && !SHOP_NAME_STOP.has(word) && !/^\d+$/.test(word)));
}
function phoneKey(value) {
  const digits = String(value || "").replace(/\D/g, "");
  return digits.length >= 9 ? digits.slice(-9) : "";
}
function mergeFormerWithLeads(rows, notSame = new Set()) {
  const removed = new Set();
  const leads = rows.filter((row) => row.account_only && row.lead && row.sales?.status === "lead");
  if (!leads.length) return removed;
  const byPhone = new Map();
  for (const lead of leads) { const key = phoneKey(lead.phone); if (key) byPhone.set(`${lead.country}|${key}`, lead); }
  const leadInfo = leads.map((lead) => ({ lead, words: nameWords(lead.name), town: plainName(lead.city), code: String(lead.postcode || "").slice(0, lead.country === "PT" ? 4 : 5) }));
  const matchOf = (row) => {
    const phone = phoneKey(row.phone) || phoneKey(row.former?.phone2);
    const byPhoneLead = phone ? byPhone.get(`${row.country}|${phone}`) : null;
    if (byPhoneLead && !notSame.has(`${row.code}|${byPhoneLead.account_id}`)) return { lead: byPhoneLead, how: "same phone" };
    const words = nameWords(row.name);
    for (const word of nameWords(row.name2)) words.add(word);
    if (!words.size) return null;
    const town = plainName(row.city);
    // The town's own name in a shop name says nothing ("… de Lisboa").
    for (const word of nameWords(row.city)) words.delete(word);
    if (!words.size) return null;
    const code = String(row.postcode || "").slice(0, row.country === "PT" ? 4 : 5);
    let best = null;
    for (const info of leadInfo) {
      if (info.lead.country !== row.country || notSame.has(`${row.code}|${info.lead.account_id}`)) continue;
      const sameTown = (town && info.town && town === info.town) || (code.length >= 4 && info.code === code)
        || (row.point && Number.isFinite(info.lead.lead?.lat) && kmBetween(row.point.lat, row.point.lon, info.lead.lead.lat, info.lead.lead.lon) <= 5);
      if (!sameTown) continue;
      const shared = [...words].filter((word) => info.words.has(word));
      if (shared.length && (!best || shared.length > best.shared.length)) best = { lead: info.lead, shared };
    }
    return best ? { lead: best.lead, how: `same town, name shares "${best.shared.join(", ")}"` } : null;
  };
  for (const row of rows) {
    if (!row.former) continue;
    const match = matchOf(row);
    if (!match) continue;
    const { lead, how } = match;
    row.osm = { how, account_id: lead.account_id, name: lead.name, kind: lead.lead.kind || "", phone: lead.phone || "", email: lead.email || "", website: lead.lead.website || "", address: lead.address || "", lat: lead.lead.lat, lon: lead.lead.lon };
    if (Number.isFinite(lead.lead.lat)) row.point = { lat: lead.lead.lat, lon: lead.lead.lon };
    if (!row.sales) row.sales = lead.sales;
    removed.add(lead);
  }
  return removed;
}
async function buildCustomerList({ connectCustomers, customerFigures, fresh }) {
  const [cards, accounts, customers, figures, geo] = await Promise.all([
    dbQuery("SELECT code, account, country, data, imported_at FROM sales_customer_cards"),
    dbQuery(`SELECT a.id, a.name, a.status, a.salesman, upper(COALESCE(a.connect_code, '')) AS code, a.address, a.postcode, a.city, a.district, a.phone, a.email, a.contact_name,
        a.country, a.website, a.notes, a.lat, a.lon, a.shop_kind, a.near_customer, a.near_km, a.source,
        (SELECT max(planned_date) FROM sales_visits v WHERE v.account_id = a.id AND v.status = 'done') AS last_visit,
        (SELECT min(planned_date) FROM sales_visits v WHERE v.account_id = a.id AND v.status = 'planned') AS next_visit,
        (SELECT count(*)::int FROM sales_visits v WHERE v.account_id = a.id AND v.status = 'done') AS visits,
        (SELECT count(*)::int FROM sales_followups f LEFT JOIN app_tasks t ON t.id = f.task_id WHERE f.account_id = a.id AND f.done_at IS NULL AND COALESCE(t.status, '') <> 'done') AS open_followups
      FROM sales_accounts a`),
    connectCustomers(),
    customerFigures({ fresh }).catch((error) => ({ error: error instanceof Error ? error.message : String(error), by_code: {} })),
    dbQuery("SELECT key, lat, lon FROM sales_geo_cache WHERE lat IS NOT NULL").catch(() => ({ rows: [] })),
  ]);
  const formers = await dbQuery("SELECT code, account, country, data FROM sales_former_customers").catch(() => ({ rows: [] }));
  const formerByCode = new Map(formers.rows.map((row) => [row.code, row]));
  const isCarrier = await carrierDetector();
  const carrierCustomers = [];
  // A customer's town position (found by the possible-customer search), for
  // distances when planning visits; null when the town was not looked up yet.
  const geoByKey = new Map(geo.rows.map((row) => [row.key, { lat: Number(row.lat), lon: Number(row.lon) }]));
  const pointOf = (country, city, postcode) => (country && city ? geoByKey.get(townKey(country, city, postcode)) || null : null);
  const cardByCode = new Map(cards.rows.map((row) => [row.code, row]));
  const accountByCode = new Map(accounts.rows.filter((row) => row.code).map((row) => [row.code, row]));
  const connectByCode = new Map(customers.map((row) => [row.code, row]));
  const figureByCode = figures.by_code || {};
  const codes = new Set([...cardByCode.keys(), ...connectByCode.keys(), ...Object.keys(figureByCode), ...formerByCode.keys()]);
  const rows = [];
  for (const code of codes) {
    const cardRow = cardByCode.get(code);
    const card = cardRow?.data || null;
    const connect = connectByCode.get(code) || null;
    const formerRow = formerByCode.get(code) || null;
    const old = formerRow?.data || null;
    const country = cardRow?.country || salesCountryOf(connect?.land) || figureByCode[code]?.country || formerRow?.country || "";
    if (!country) continue;
    const account = accountByCode.get(code) || null;
    const name = card?.name || connect?.name || figureByCode[code]?.name || old?.name || code;
    const city = card?.city || connect?.city || old?.city || "";
    const postcode = card?.postcode || connect?.postcode || old?.postcode || "";
    const carrierHit = isCarrier(code, name);
    if (carrierHit) {
      carrierCustomers.push({
        code, country, name, city, postcode, phone: card ? (card.phone_broken ? "" : card.phone || "") : old && !old.phone_broken ? old.phone || "" : "", ...carrierHit,
      });
      continue;
    }
    // A former customer: in the relation list, without a card and without
    // purchases in the last 12 months (its details can be out of date).
    const former = formerRow && !cardRow && !(Number(figureByCode[code]?.value) > 0) ? {
      account: formerRow.account || "", marked: Boolean(old?.marked), phone: old?.phone_broken ? "" : old?.phone || "", phone_lost: Boolean(old?.phone_broken),
      phone2: old?.phone2 || "", name2: old?.name2 || "", address2: old?.address2 || "", postcode2: old?.postcode2 || "", country_name: old?.country_name || "",
    } : null;
    rows.push({
      code,
      former,
      account_number: cardRow?.account || formerRow?.account || "",
      country,
      name,
      name2: card?.name2 || old?.name2 || "",
      address: card?.address || old?.address || "",
      postcode,
      city,
      phone: former?.phone || "",
      address2: card?.address2 || "",
      postcode2: card?.postcode2 || "",
      city2: card?.city2 || "",
      card,
      point: pointOf(country, city, postcode),
      card_imported_at: cardRow?.imported_at || null,
      gebied: connect?.gebied || "",
      type: connect?.type || "",
      is_retour: Boolean(connect?.is_retour),
      figures: figureByCode[code] || null,
      sales: account ? {
        account_id: Number(account.id), status: account.status, salesman: account.salesman || "", last_visit: account.last_visit, next_visit: account.next_visit,
        visits: account.visits || 0, open_followups: account.open_followups || 0,
      } : null,
    });
  }
  // Accounts without a Connect code yet: prospects and signed forms waiting
  // for the financial control ("submitted"). Their country from the postcode
  // (0000-000 Portugal, 00000 Spain; the form is Portuguese, so else PT).
  for (const account of accounts.rows) {
    if (account.code && (cardByCode.has(account.code) || connectByCode.has(account.code) || figureByCode[account.code] || formerByCode.has(account.code))) continue;
    const postcode = String(account.postcode || "").trim();
    const country = account.status === "lead" && ["PT", "ES"].includes(account.country) ? account.country : /^\d{5}$/.test(postcode) ? "ES" : "PT";
    rows.push({
      lead: account.status === "lead" || account.source === "osm" ? {
        lat: account.lat === null ? null : Number(account.lat), lon: account.lon === null ? null : Number(account.lon), kind: account.shop_kind || "",
        near: account.near_customer || "", km: account.near_km === null ? null : Number(account.near_km), website: account.website || "", notes: account.notes || "",
      } : null,
      code: account.code || "", account_id: Number(account.id), account_only: true, account_number: "", country,
      name: account.name || `Account ${account.id}`, name2: account.contact_name || "", address: account.address || "", postcode, city: account.city || "",
      district: account.district || "", phone: account.phone || "", email: account.email || "",
      address2: "", postcode2: "", city2: "", card: null, card_imported_at: null, gebied: "", type: "", is_retour: false, figures: null,
      point: account.lat !== null && account.lat !== undefined ? { lat: Number(account.lat), lon: Number(account.lon) } : pointOf(country, account.city, postcode),
      sales: {
        account_id: Number(account.id), status: account.status, salesman: account.salesman || "", last_visit: account.last_visit, next_visit: account.next_visit,
        visits: account.visits || 0, open_followups: account.open_followups || 0,
      },
    });
  }
  const notSameRow = (await dbQuery("SELECT value FROM sales_settings WHERE key = 'former_not_same'").catch(() => ({ rows: [] }))).rows[0];
  const merged = mergeFormerWithLeads(rows, new Set(Array.isArray(notSameRow?.value?.pairs) ? notSameRow.value.pairs : []));
  rows.sort((left, right) => (right.figures?.value || 0) - (left.figures?.value || 0) || left.name.localeCompare(right.name));
  return {
    customers: rows.filter((row) => !merged.has(row)),
    former_customers: rows.filter((row) => row.former && !merged.has(row)).length,
    former_geo: { ...formerGeoJob },
    carrier_customers: carrierCustomers.sort((left, right) => left.name.localeCompare(right.name)),
    range: figures.range || null,
    last_year: figures.last_year || null,
    sales_lines: figures.sales_lines || null,
    figures_error: figures.error || "",
    figures_made_at: figures.made_at || "",
    cards: cards.rows.length,
  };
}

// ---- Possible customers (OpenStreetMap) ---------------------------------------
// Around every town where we have a customer (its Connect card, or an active /
// submitted account): the florists and garden centres / plant shops (deco-only
// shops are left out: in OpenStreetMap they are mostly furniture stores)
// within the radius, from OpenStreetMap. Each becomes an account with status
// "lead" (a possible customer) and its place, kind and the customer it was
// found near; found again later, only empty details are filled in (a lead
// you worked on keeps its status and name). Only the town name / postcode is
// sent out (Nominatim, to find the town) and a point + radius (Overpass) --
// never a customer's name. One run at a time, in the background; Nominatim
// asks for at most one request a second, Overpass for some patience.
const LEAD_KINDS = { florist: "florist", garden_centre: "garden centre" };
const LEAD_HEADERS = { "User-Agent": "SnappySjaak-sales/1.0 (internal sales tool)", Accept: "application/json" };
const OVERPASS_URLS = ["https://overpass-api.de/api/interpreter", "https://overpass.kumi.systems/api/interpreter"];
// A name that is only the kind of shop says nothing about which shop it is.
const GENERIC_SHOP_NAME = /^(florista|florist|floristeria|florister[ií]a|flores|flowers|fleurs|garden cent(er|re)|centro de jardinagem|viveiro|viveros?|decora[cç][aã]o|decoraci[oó]n|loja|tienda|shop)$/i;
const leadJob = { running: false, started_at: "", finished_at: "", by: "", step: "", towns: 0, towns_done: 0, centres: 0, centres_done: 0, found: 0, added: 0, updated: 0, skipped: 0, error: "", problems: [] };
const pause = (ms) => new Promise((resolve) => { setTimeout(resolve, ms); });
const plainName = (value) => String(value || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
function kmBetween(lat1, lon1, lat2, lon2) {
  const rad = Math.PI / 180;
  const a = Math.sin(((lat2 - lat1) * rad) / 2) ** 2 + Math.cos(lat1 * rad) * Math.cos(lat2 * rad) * Math.sin(((lon2 - lon1) * rad) / 2) ** 2;
  return 6371 * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}
let lastNominatimAt = 0;
async function nominatimSearch(query, country) {
  const wait = 1100 - (Date.now() - lastNominatimAt);
  if (wait > 0) await pause(wait);
  lastNominatimAt = Date.now();
  const params = new URLSearchParams({ q: query, format: "jsonv2", limit: "1", countrycodes: country.toLowerCase() });
  const response = await fetch(`https://nominatim.openstreetmap.org/search?${params}`, { headers: LEAD_HEADERS, signal: AbortSignal.timeout(20000) });
  if (!response.ok) throw new Error(`Nominatim ${response.status}`);
  const rows = await response.json();
  return rows[0] ? { lat: Number(rows[0].lat), lon: Number(rows[0].lon), label: String(rows[0].display_name || "").slice(0, 200) } : null;
}
// A town -> its point, straight from Nominatim (no cache): tries the town with
// its postcode, the town, the part in brackets, the part before a comma, and
// the postcode alone.
export async function lookupTown({ country, city, postcode }) {
  const cleanCity = String(city || "").replace(/[()]/g, " ").replace(/\s*,\s*/g, " ").replace(/\s+/g, " ").trim();
  const shortCode = townPostcode(country, postcode);
  const countryName = country === "PT" ? "Portugal" : "España";
  const inside = (String(city || "").match(/\(([^)]+)\)/) || [])[1] || "";
  const tries = [
    cleanCity && shortCode ? `${cleanCity} ${shortCode}` : "",
    cleanCity,
    inside.trim(),
    String(city || "").split(/[,(]/)[0].trim(),
    shortCode,
  ].filter((entry, index, all) => entry && all.indexOf(entry) === index);
  for (const query of tries) {
    const point = await nominatimSearch(`${query}, ${countryName}`, country);
    if (point) return point;
  }
  return null;
}
// "Lameira (ORTIGOSA)" / "CHIPIONA ( CADIZ )" -> "Lameira ORTIGOSA" (for a label in brackets).
export function townLabel(city) {
  return String(city || "").replace(/[()]/g, " ").replace(/\s+/g, " ").trim();
}
function townPostcode(country, postcode) {
  const code = String(postcode || "").trim();
  return country === "PT" ? (code.match(/^\d{4}/) || [""])[0] : (code.match(/^\d{5}$/) || [""])[0];
}
// The key of a town in sales_geo_cache.
function townKey(country, city, postcode) {
  return `${country}|${plainName(String(city || "").replace(/[()]/g, " ").replace(/\s*,\s*/g, " "))}|${townPostcode(country, postcode)}`;
}
// The same, looked up once and kept in sales_geo_cache.
async function townPoint(town) {
  const key = townKey(town.country, town.city, town.postcode);
  const cached = (await dbQuery("SELECT lat, lon, label FROM sales_geo_cache WHERE key = $1", [key])).rows[0];
  if (cached) return cached.lat === null ? null : { lat: Number(cached.lat), lon: Number(cached.lon), label: cached.label };
  const point = await lookupTown(town);
  await dbQuery(
    `INSERT INTO sales_geo_cache (key, lat, lon, label) VALUES ($1, $2, $3, $4)
     ON CONFLICT (key) DO UPDATE SET lat = EXCLUDED.lat, lon = EXCLUDED.lon, label = EXCLUDED.label, looked_up_at = now()`,
    [key, point?.lat ?? null, point?.lon ?? null, point?.label || ""],
  );
  return point;
}
// One Overpass request for several places at once (a union of circles).
// Overpass answers "busy" / "too many requests" with an XML or HTML page
// (sometimes with status 200): that is waited out (20 s, 45 s, 90 s) and
// tried again, also on the second server.
async function overpassShops(centres, radiusKm, kinds) {
  const filter = `nwr["shop"~"^(${kinds.join("|")})$"]`;
  const query = `[out:json][timeout:180];(${centres.map((centre) => `${filter}(around:${Math.round(radiusKm * 1000)},${centre.lat.toFixed(5)},${centre.lon.toFixed(5)});`).join("")});out center tags;`;
  const waits = [20000, 45000, 90000];
  let lastError = null;
  for (let attempt = 0; attempt <= waits.length; attempt += 1) {
    const endpoint = OVERPASS_URLS[attempt % OVERPASS_URLS.length];
    try {
      const response = await fetch(endpoint, {
        method: "POST",
        headers: { ...LEAD_HEADERS, "Content-Type": "application/x-www-form-urlencoded" },
        body: `data=${encodeURIComponent(query)}`,
        signal: AbortSignal.timeout(240000),
      });
      const body = await response.text();
      let parsed = null;
      try { parsed = JSON.parse(body); } catch { parsed = null; }
      if (!response.ok || !parsed) {
        const said = (body.match(/<remark>([\s\S]*?)<\/remark>/i) || body.match(/<p>([\s\S]*?)<\/p>/i) || [])[1] || body.slice(0, 120);
        throw new Error(`Overpass ${response.status}: ${String(said).replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim().slice(0, 160)}`);
      }
      if (parsed.remark && /runtime error|timed out|out of memory/i.test(parsed.remark)) throw new Error(`Overpass: ${parsed.remark.slice(0, 160)}`);
      return parsed.elements || [];
    } catch (error) {
      lastError = error;
      if (attempt < waits.length) await pause(waits[attempt]);
    }
  }
  throw lastError || new Error("Overpass did not answer");
}
function leadFromElement(element) {
  const tags = element.tags || {};
  const name = String(tags.name || tags.brand || "").trim();
  const lat = Number(element.lat ?? element.center?.lat);
  const lon = Number(element.lon ?? element.center?.lon);
  if (!name || GENERIC_SHOP_NAME.test(name) || !Number.isFinite(lat) || !Number.isFinite(lon)) return null;
  return {
    source_ref: `osm:${element.type}/${element.id}`,
    name: text(name, 200),
    shop_kind: LEAD_KINDS[tags.shop] || text(tags.shop, 40),
    address: text([tags["addr:street"], tags["addr:housenumber"]].filter(Boolean).join(" "), 300),
    postcode: text(tags["addr:postcode"], 20),
    city: text(tags["addr:city"] || tags["addr:place"] || "", 120),
    phone: text(tags.phone || tags["contact:phone"] || tags["contact:mobile"] || "", 60),
    email: text(tags.email || tags["contact:email"] || "", 160),
    website: text(tags.website || tags["contact:website"] || tags["contact:facebook"] || tags["contact:instagram"] || "", 300),
    notes: tags.opening_hours ? text(`Opening hours: ${tags.opening_hours}`, 400) : "",
    lat,
    lon,
  };
}

// Our customers' towns (both card addresses; active / submitted accounts) and
// the names we already know (a shop that is ours is not a possible customer).
export function collectLeadTowns(cardRows, accountRows, countries) {
  const towns = new Map();
  const known = new Set();
  const addTown = (country, city, postcode, who) => {
    if (!countries.includes(country) || !String(city || "").trim()) return;
    const key = `${country}|${plainName(city)}|${String(postcode || "").slice(0, 5)}`;
    const town = towns.get(key) || { country, city, postcode, customers: new Set() };
    town.customers.add(who);
    towns.set(key, town);
  };
  for (const row of cardRows) {
    const data = row.data || {};
    known.add(plainName(data.name));
    if (data.name2) known.add(plainName(data.name2));
    addTown(row.country, data.city, data.postcode, data.name || row.code);
    if (data.city2) addTown(row.country, data.city2, data.postcode2, data.name || row.code);
  }
  for (const row of accountRows) {
    if (row.status === "lead") continue;
    known.add(plainName(row.name));
    if (["active", "submitted"].includes(row.status)) addTown(/^\d{5}$/.test(String(row.postcode || "").trim()) ? "ES" : "PT", row.city, row.postcode, row.name);
  }
  known.delete("");
  return { towns: [...towns.values()].map((town) => ({ ...town, customers: [...town.customers] })), known };
}

// The towns of the former customers (Connect's relation list), to search
// around them too: their shops become possible customers like the others,
// found "near former customers". Transport companies are left out; a town
// that is also a customer town keeps the customers.
export function addFormerLeadTowns(towns, formerRows, countries, isCarrier = () => null) {
  const byKey = new Map(towns.map((town) => [`${town.country}|${plainName(town.city)}|${String(town.postcode || "").slice(0, 5)}`, town]));
  const added = new Map();
  for (const row of formerRows) {
    const data = row.data || {};
    if (!countries.includes(row.country) || !String(data.city || "").trim() || isCarrier(row.code, data.name || "")) continue;
    const key = `${row.country}|${plainName(data.city)}|${String(data.postcode || "").slice(0, 5)}`;
    if (byKey.has(key)) continue;
    const town = added.get(key) || { country: row.country, city: data.city, postcode: data.postcode || "", customers: [], former: true };
    if (!town.customers.includes(data.name || row.code)) town.customers.push(data.name || row.code);
    added.set(key, town);
  }
  return [...towns, ...added.values()];
}

// The search itself (no database): towns -> points -> shops within the
// radius of the nearest customer town. `locate` finds a town's point;
// `progress` is told how far it is.
export async function searchLeads({ towns, known, radiusKm, kinds, locate = lookupTown, progress = () => {} }) {
  const problems = [];
  const points = [];
  progress({ step: "Looking up where the towns are (OpenStreetMap)", towns: towns.length, towns_done: 0 });
  for (const [index, town] of towns.entries()) {
    try {
      const point = await locate(town);
      if (point) points.push({ ...point, country: town.country, city: town.city, customers: town.customers, former: Boolean(town.former) });
      else problems.push(`Town not found: ${town.city} (${town.country})`);
    } catch (error) {
      problems.push(`${town.city}: ${error instanceof Error ? error.message : error}`);
    }
    progress({ towns_done: index + 1 });
  }
  // Towns close together are searched once (their circles overlap anyway).
  const centres = [];
  for (const point of points) {
    const near = centres.find((centre) => kmBetween(centre.lat, centre.lon, point.lat, point.lon) < Math.max(5, radiusKm / 3));
    if (!near) centres.push(point);
  }
  // Several places per request: far fewer requests, so Overpass does not
  // turn us away.
  const batches = [];
  for (let index = 0; index < centres.length; index += 5) batches.push(centres.slice(index, index + 5));
  progress({ step: "Searching shops around them (OpenStreetMap)", centres: centres.length, centres_done: 0 });
  const leads = new Map();
  let skipped = 0;
  let done = 0;
  for (const batch of batches) {
    try {
      const elements = await overpassShops(batch, radiusKm, kinds);
      for (const element of elements) {
        const lead = leadFromElement(element);
        if (!lead) { skipped += 1; continue; }
        let best = null;
        for (const point of points) {
          const km = kmBetween(point.lat, point.lon, lead.lat, lead.lon);
          if (!best || km < best.km) best = { km, point };
        }
        if (!best || best.km > radiusKm) continue;
        if (known.has(plainName(lead.name))) { skipped += 1; continue; }
        if (!leads.has(lead.source_ref)) {
          leads.set(lead.source_ref, { ...lead, country: best.point.country, near_customer: text(`${best.point.former ? "former customer " : ""}${best.point.customers.slice(0, 3).join(", ")} (${townLabel(best.point.city)})`, 300), near_km: Math.round(best.km * 10) / 10 });
        }
      }
    } catch (error) {
      problems.push(`Around ${batch.map((centre) => centre.city).join(", ")}: ${error instanceof Error ? error.message : error}`);
    }
    done += batch.length;
    progress({ centres_done: done, found: leads.size, skipped });
    await pause(5000);
  }
  return { leads: [...leads.values()], problems, skipped, centres: centres.length };
}

// A lead as posted (search or a prepared file) -> clean fields, or null.
function cleanLead(source) {
  const lat = Number(source?.lat);
  const lon = Number(source?.lon);
  const ref = text(source?.source_ref, 80);
  const country = text(source?.country, 4).toUpperCase();
  if (!/^osm:(node|way|relation)\/\d+$/.test(ref) || !text(source?.name, 200) || !Number.isFinite(lat) || !Number.isFinite(lon) || !["PT", "ES"].includes(country)) return null;
  return {
    source_ref: ref, name: text(source.name, 200), shop_kind: text(source.shop_kind, 40), address: text(source.address, 300), postcode: text(source.postcode, 20),
    city: text(source.city, 120), phone: text(source.phone, 60), email: text(source.email, 160), website: text(source.website, 300), notes: text(source.notes, 400),
    lat, lon, country, near_customer: text(source.near_customer, 300), near_km: Number.isFinite(Number(source.near_km)) ? Number(source.near_km) : null,
  };
}
// Saves possible customers: new ones as accounts with status "lead"; known
// ones (same OSM object) only get their position and empty details filled in
// (a lead made a prospect / marked not interesting keeps that and its name).
// A shop with the name of one of our customers / accounts is left out.
async function saveLeads(leadList, by) {
  const [cards, accounts] = await Promise.all([
    dbQuery("SELECT code, country, data FROM sales_customer_cards"),
    dbQuery("SELECT id, name, status, city, postcode, country, source_ref FROM sales_accounts"),
  ]);
  const { known } = collectLeadTowns(cards.rows, accounts.rows, ["PT", "ES"]);
  const existing = new Map(accounts.rows.filter((row) => row.source_ref).map((row) => [row.source_ref, row]));
  const result = { added: 0, updated: 0, skipped: 0, invalid: 0 };
  for (const raw of leadList) {
    const lead = cleanLead(raw);
    if (!lead) { result.invalid += 1; continue; }
    const current = existing.get(lead.source_ref);
    if (!current && known.has(plainName(lead.name))) { result.skipped += 1; continue; }
    if (current) {
      await dbQuery(
        `UPDATE sales_accounts SET lat = $2, lon = $3, shop_kind = $4, near_customer = $5, near_km = $6,
           name = CASE WHEN status = 'lead' THEN $7 ELSE name END,
           address = COALESCE(NULLIF(address, ''), $8), postcode = COALESCE(NULLIF(postcode, ''), $9), city = COALESCE(NULLIF(city, ''), $10),
           phone = COALESCE(NULLIF(phone, ''), $11), email = COALESCE(NULLIF(email, ''), $12), website = COALESCE(NULLIF(website, ''), $13), updated_at = now()
         WHERE id = $1`,
        [current.id, lead.lat, lead.lon, lead.shop_kind, lead.near_customer, lead.near_km, lead.name, lead.address, lead.postcode, lead.city, lead.phone, lead.email, lead.website],
      );
      result.updated += 1;
    } else {
      const inserted = await dbQuery(
        `INSERT INTO sales_accounts (status, name, address, postcode, city, country, phone, email, website, notes, created_by, lat, lon, source, source_ref, shop_kind, near_customer, near_km)
         VALUES ('lead', $1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12, 'osm', $13, $14, $15, $16) ON CONFLICT DO NOTHING RETURNING id`,
        [lead.name, lead.address, lead.postcode, lead.city, lead.country, lead.phone, lead.email, lead.website, lead.notes, by || "", lead.lat, lead.lon, lead.source_ref, lead.shop_kind, lead.near_customer, lead.near_km],
      );
      if (inserted.rows.length) result.added += 1; else result.skipped += 1;
      existing.set(lead.source_ref, { id: inserted.rows[0]?.id, source_ref: lead.source_ref });
    }
  }
  return result;
}

async function runLeadSearch({ radiusKm, kinds, countries, around = "customers", by }) {
  Object.assign(leadJob, { running: true, started_at: new Date().toISOString(), finished_at: "", by, step: "Finding our customers' towns", towns: 0, towns_done: 0, centres: 0, centres_done: 0, found: 0, added: 0, updated: 0, skipped: 0, error: "", problems: [] });
  try {
    const [cards, accounts] = await Promise.all([
      dbQuery("SELECT code, country, data FROM sales_customer_cards"),
      dbQuery("SELECT id, name, status, city, postcode, country, source_ref FROM sales_accounts"),
    ]);
    const collected = collectLeadTowns(cards.rows, accounts.rows, countries);
    const { known } = collected;
    let towns = around === "former" ? [] : collected.towns;
    if (around !== "customers") {
      const formers = (await dbQuery("SELECT code, country, data FROM sales_former_customers")).rows;
      towns = addFormerLeadTowns(towns, formers, countries, await carrierDetector());
    }
    const found = await searchLeads({ towns, known, radiusKm, kinds, locate: townPoint, progress: (update) => Object.assign(leadJob, update) });
    leadJob.problems = found.problems;
    leadJob.step = "Saving the possible customers";
    const saved = await saveLeads(found.leads, by);
    Object.assign(leadJob, { added: saved.added, updated: saved.updated, skipped: found.skipped + saved.skipped, step: "Done" });
    console.log(`Sales leads: ${saved.added} new, ${saved.updated} updated (${radiusKm} km, ${kinds.join("/")}, by ${by})`);
  } catch (error) {
    leadJob.error = error instanceof Error ? error.message : String(error);
    leadJob.step = "Stopped";
    console.error("Sales lead search failed:", leadJob.error);
  } finally {
    leadJob.running = false;
    leadJob.finished_at = new Date().toISOString();
  }
}

// ---- Follow-up tasks (best effort) -----------------------------------------
// ---- Carriers (PT / ES) ---------------------------------------------------------
// Transport companies that bring the flowers from Holland to Portugal / Spain,
// and which one delivers which customer. The starting list (from the sales
// manager's research, Dec 2026) is put in once; after that it is only edited
// here (a carrier is made inactive, never deleted). Positions are the town of
// the head office / bases (town centre, enough for "on its way home").
const CARRIER_TAGS = ["flowers", "plants", "reefer", "groupage", "full loads", "express"];
const CARRIER_SEED = [
  ["transwhite", "Transwhite", "PT", "Caldas da Rainha", "Leiria", 39.4036, -9.1386, ["reefer", "groupage"], "Linha semanal regular; plataforma logística própria em Maasdijk (Westland)."],
  ["logiqueen", "Logiqueen", "PT", "Caldas da Rainha", "Leiria", 39.4036, -9.1386, ["reefer", "express"], "Temperatura controlada e serviço expresso; filial nos Países Baixos."],
  ["frigodia", "Frigodia", "PT", "Albergaria-a-Velha", "Aveiro", 40.6926, -8.4806, ["reefer", "groupage", "full loads"], "Grupagem semanal e cargas completas em temperatura controlada (−25 °C a +25 °C) para o Benelux."],
  ["flor-do-norte", "Transportes Flor do Norte", "PT", "Vila Nova de Gaia", "Porto", 41.1239, -8.6118, ["flowers", "plants", "reefer"], "Plantas, flores e carga refrigerada entre a Holanda e Portugal."],
  ["logistic-flowers", "Logistic Flowers Transport", "PT", "Montijo", "Setúbal", 38.7066, -8.9739, ["flowers", "plants"], "Carrinhos CC (flores e plantas) a partir dos leilões holandeses."],
  ["tircool", "Tircool", "PT", "Caldas da Rainha", "Leiria", 39.4036, -9.1386, ["reefer"], "Transporte internacional de frio, presença habitual na rota dos Países Baixos."],
  ["serviroad", "Serviroad", "PT", "Porto", "Porto", 41.1496, -8.6110, ["reefer", "flowers"], "Carga refrigerada, medicamentos e flores entre o Benelux e Portugal."],
  ["pascoal", "Transportes Pascoal", "PT", "Coimbra", "Coimbra", 40.2033, -8.4103, ["reefer"], "Exportação / importação frigorífica para os Países Baixos, Bélgica e Alemanha."],
  ["transbesouro", "Transbesouro", "PT", "Faro", "Faro", 37.0194, -7.9304, ["reefer", "flowers", "express"], "Frigorífico rápido (dupla tripulação) de hortofrutícolas e flores."],
  ["vougafrio", "Vougafrio", "PT", "Avanca (Estarreja)", "Aveiro", 40.8061, -8.5733, ["reefer"], "Refrigerado e congelado, rotas regulares para o Norte da Europa."],
  ["rama", "Transportes Rama", "PT", "Mealhada (Casal Comba)", "Aveiro", 40.3980, -8.4580, ["groupage"], "Rodoviário internacional, linhas regulares para o Benelux."],
  ["transfrio", "Transfrio", "PT", "Loures", "Lisboa", 38.8309, -9.1685, ["reefer"], "Temperatura controlada para os principais mercados europeus."],
  ["primafrio", "Primafrio", "ES", "Alhama de Murcia", "Murcia", 37.8517, -1.4250, ["reefer", "full loads"], "Líder europeu em frigorífico de hortofrutícolas; bases na Holanda (Roosendaal)."],
  ["grupo-mazo", "Grupo Mazo", "ES", "Alzira", "Valencia", 39.1510, -0.4351, ["reefer"], "Grande frota frigorífica, linhas diárias para os Países Baixos, Bélgica e Reino Unido."],
  ["j-carrion", "J. Carrión", "ES", "Huércal de Almería", "Almería", 36.8840, -2.4370, ["reefer"], "Uma das maiores frigoríficas de Espanha, rotas constantes para o Benelux."],
  ["campillo-palmera", "Campillo Palmera", "ES", "Molina de Segura", "Murcia", 38.0540, -1.2070, ["reefer", "full loads", "groupage"], "Temperatura controlada, carga completa e grupagem para toda a Europa."],
  ["el-mosca", "Transportes El Mosca", "ES", "Molina de Segura", "Murcia", 38.0540, -1.2070, ["reefer"], "Grande operador logístico (grupo Logista), frota frigorífica internacional."],
  ["disfrimur", "Disfrimur", "ES", "Sangonera la Seca", "Murcia", 37.9600, -1.2150, ["reefer"], "Refrigerado de alimentos e distribuição internacional."],
  ["logiflor", "Logiflor", "ES", "Vilassar de Mar", "Barcelona", 41.5050, 2.3920, ["flowers", "plants"], "Referência em Espanha no transporte de flores e plantas vivas desde os leilões holandeses."],
  ["nord-cargo", "Nord Cargo", "ES", "Sant Celoni", "Barcelona", 41.6890, 2.4890, ["reefer", "groupage", "express"], "Refrigerado e grupagem rápida (24–48 h) entre Espanha e o Benelux."],
  ["frionogalte", "Frionogalte", "ES", "Puerto Lumbreras", "Murcia", 37.5630, -1.8090, ["reefer"], "Frigorífico internacional entre o sudeste espanhol e a Europa Central / Países Baixos."],
  ["castillo-trans", "Castillo Trans", "ES", "Benejúzar", "Alicante", 38.0780, -0.8390, ["reefer"], "Frota refrigerada para Países Baixos, Alemanha e França."],
  ["trafema", "Trafema", "ES", "Vigo", "Pontevedra", 42.2406, -8.7207, ["reefer", "groupage"], "Grupagem internacional de congelados (−18 °C) e refrigerados. Bases: Vigo, Madrid, Sevilha.", [["Madrid", 40.4168, -3.7038], ["Sevilla", 37.3891, -5.9845]]],
  ["caudete", "Transportes Caudete", "ES", "Caudete", "Albacete", 38.7050, -1.0120, ["reefer"], "Temperatura controlada, linhas regulares para o Benelux."],
  ["acotral", "Acotral", "ES", "Antequera", "Málaga", 37.0190, -4.5610, ["reefer"], "Grande frota frigorífica, operação nacional e rotas internacionais regulares."],
  ["marcotran", "Marcotran", "ES", "Pedrola", "Zaragoza", 41.7890, -1.2140, ["reefer", "full loads"], "Operador logístico grande, divisão internacional de frio e cargas completas."],
  // Dutch head office; we use them for Portugal and Spain as well.
  ["getru", "Getru", "NL", "Bleiswijk", "Zuid-Holland", 51.9750, 4.5330, ["flowers", "plants", "reefer"], "Dutch carrier (head office Bleiswijk); we also use them for Portugal and Spain."],
];
// Public contact details (looked up on the companies' own websites, else a
// directory -- said so in the notes; 29-12-2026). Filled in only where the
// carrier's field is still empty, so what someone typed is never overwritten.
const CARRIER_CONTACTS = {
  transwhite: { website: "https://www.transwhite.com", email: "import@logiqueen.com", phone: "+351 262 877 248", notes: "Same group as Logiqueen (transwhite.com/contacts): import@logiqueen.com = EU -> PT, export@logiqueen.com = PT -> EU, customerservice@logiqueen.com. 2nd phone +351 262 880 493. NL warehouse: Koopvaardijweg 7, Oosterhout." },
  logiqueen: { website: "https://www.transwhite.com", email: "import@logiqueen.com", phone: "+351 262 880 493", notes: "logiqueen.com goes to transwhite.com: same group as Transwhite. import@ = EU -> PT, export@ = PT -> EU. Traffic +351 262 877 248." },
  frigodia: { website: "https://www.frigodia.pt", notes: "Their website has only a contact form (and facebook.com/Frigodia); no email or phone found." },
  "flor-do-norte": { phone: "+351 256 782 149", notes: "Phone from a directory (Transportes Flor do Norte, Lda, Rua do Loureiro de Baixo 688, V.N. Gaia) -- not checked. Not the same as Flor do Norte - Comercio de Plantas e Flores." },
  serviroad: { website: "https://www.serviroad.pt", email: "transport@serviroad.pt", phone: "+351 263 589 011", notes: "General geral@serviroad.pt. NL: Serviroad Europe BV, Hazeldonk 6253, Breda, geral@serviroad.nl." },
  pascoal: { website: "https://transpascoal.com", email: "contact@transpascoal.com", phone: "+351 239 910 240", notes: "Benelux import operations +351 915 454 008; commercial comercial@transpascoal.com. Head office Santa Luzia, Barcouço (Mealhada)." },
  transbesouro: { website: "https://www.transbesouro.com", email: "info@transbesouro.com", phone: "+351 289 832 884", notes: "Mobile +351 91 617 39 39. Sítio de Bela Salema, Faro." },
  vougafrio: { website: "https://vougafrio.pt", email: "geral@vougafrio.pt", phone: "+351 234 841 424" },
  rama: { phone: "+351 239 917 200", notes: "Phone from a directory (Transportes Rama, Lda, Santa Luzia, Mealhada); no website or email found." },
  transfrio: { website: "https://www.transfrio.pt", phone: "+351 21 303 2435", notes: "Website has only a contact form (no email). Also +351 21 303 2538." },
  primafrio: { website: "https://www.primafrio.com", email: "info@primafrio.com", phone: "+34 968 30 91 87" },
  "grupo-mazo": { website: "https://grupomazo.com", email: "mazo@grupomazo.com", phone: "+34 96 240 40 11", notes: "Also +34 96 240 30 94; barcelona@grupomazo.com." },
  "j-carrion": { website: "https://www.jcarrion.es", email: "info@jcarrion.es", phone: "+34 950 21 20 20" },
  "campillo-palmera": { website: "https://www.campillopalmera.com", phone: "+34 968 64 70 00", notes: "Phone from a directory (their website did not open); no email found." },
  "el-mosca": { website: "https://elmosca.es", email: "elmosca@elmosca.es", phone: "+34 968 389 222", notes: "Now part of Logista." },
  disfrimur: { website: "https://www.disfrimur.com", phone: "+34 968 80 40 45", notes: "Website has only a contact form; phone from a directory." },
  "nord-cargo": { website: "https://www.nordcargo.com", email: "sales@nordcargo.com", phone: "+34 937 704 900", notes: "Phone = their Barcelona office. NL (Moerdijk) +31 168 385 858." },
  frionogalte: { website: "https://frionogalte.es", email: "info@frionogalte.es", phone: "+34 968 40 00 24" },
  "castillo-trans": { website: "https://www.castillotrans.com", email: "info@castillotrans.com", phone: "+34 966 736 737" },
  trafema: { website: "https://www.trafema.com", email: "trafema@trafema.com", phone: "+34 986 487 176", notes: "Head office Mos (Pontevedra, near Vigo)." },
  acotral: { website: "https://www.acotral.com", email: "acotral@acotral.com", phone: "+34 951 117 717", notes: "Also +34 951 117 077." },
  marcotran: { website: "https://www.marcotran.com", email: "marcotran@marcotran.com", phone: "+34 976 619 001" },
  getru: { website: "https://getru.nl", email: "info@getru.com", phone: "+31 10 440 14 00" },
  "logistic-flowers": { notes: "No contact details found online under this name (29-12-2026)." },
  tircool: { notes: "No contact details found online under this name (29-12-2026)." },
  logiflor: { notes: "Not found in Vilassar de Mar. logiflor.es is a carrier in Dos Hermanas (Sevilla) -- probably another company." },
  caudete: { notes: "Transportes Caudete S.A., Ctra. La Estación s/n, 02660 Caudete; no public email / phone found (transportescaudete.com is not theirs)." },
};
let carrierSeedDone = false;
async function ensureCarrierSeed() {
  if (carrierSeedDone) return;
  for (const [key, name, country, town, region, lat, lon, tags, description, bases = []] of CARRIER_SEED) {
    await dbQuery(
      `INSERT INTO sales_carriers (seed_key, name, country, hq_town, hq_region, lat, lon, tags, description, bases, created_by)
       VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, 'starting list') ON CONFLICT (seed_key) WHERE seed_key <> '' DO NOTHING`,
      [key, name, country, town, region, lat, lon, tags, description, JSON.stringify(bases.map(([baseTown, baseLat, baseLon]) => ({ town: baseTown, lat: baseLat, lon: baseLon })))],
    );
    const contact = CARRIER_CONTACTS[key];
    if (contact) {
      await dbQuery(
        `UPDATE sales_carriers SET website = CASE WHEN website = '' THEN $2 ELSE website END, email = CASE WHEN email = '' THEN $3 ELSE email END,
           phone = CASE WHEN phone = '' THEN $4 ELSE phone END, notes = CASE WHEN notes = '' THEN $5 ELSE notes END
         WHERE seed_key = $1`,
        [key, contact.website || "", contact.email || "", contact.phone || "", contact.notes || ""],
      );
    }
  }
  carrierSeedDone = true;
}
function carrierRow(row) {
  return {
    ...row,
    id: Number(row.id),
    lat: row.lat === null ? null : Number(row.lat),
    lon: row.lon === null ? null : Number(row.lon),
    bases: Array.isArray(row.bases) ? row.bases : [],
    tags: row.tags || [],
    connect_codes: row.connect_codes || [],
  };
}
function cleanBases(value) {
  return (Array.isArray(value) ? value : []).slice(0, 10).map((base) => ({
    town: text(base?.town, 120),
    lat: Number.isFinite(Number(base?.lat)) && base?.lat !== "" && base?.lat !== null ? Number(base.lat) : null,
    lon: Number.isFinite(Number(base?.lon)) && base?.lon !== "" && base?.lon !== null ? Number(base.lon) : null,
  })).filter((base) => base.town);
}
function cleanCarrier(source, current = {}) {
  const pick = (key, max = 500) => (source?.[key] !== undefined ? text(source[key], max) : current[key] ?? "");
  const number = (key) => {
    if (source?.[key] === undefined) return current[key] ?? null;
    const value = source[key] === "" || source[key] === null ? NaN : Number(source[key]);
    return Number.isFinite(value) ? value : null;
  };
  return {
    name: pick("name", 160),
    country: ["PT", "ES", "NL", ""].includes(pick("country", 2)) ? pick("country", 2) : "",
    hq_town: pick("hq_town", 120),
    hq_region: pick("hq_region", 120),
    lat: number("lat"),
    lon: number("lon"),
    bases: source?.bases !== undefined ? cleanBases(source.bases) : current.bases || [],
    tags: source?.tags !== undefined ? (Array.isArray(source.tags) ? source.tags : []).map((tag) => text(tag, 30)).filter((tag) => CARRIER_TAGS.includes(tag)) : current.tags || [],
    description: pick("description", 1000),
    website: pick("website", 300),
    phone: pick("phone", 80),
    email: pick("email", 200),
    contact: pick("contact", 200),
    notes: pick("notes", 2000),
    active: source?.active !== undefined ? source.active !== false : current.active !== false,
    connect_codes: source?.connect_codes !== undefined
      ? [...new Set((Array.isArray(source.connect_codes) ? source.connect_codes : String(source.connect_codes || "").split(/[,;\s]+/)).map((code) => text(code, 40).toUpperCase()).filter(Boolean))].slice(0, 20)
      : current.connect_codes || [],
  };
}
// A new town without a position: looked up (town name only goes out).
async function placeCarrier(fields) {
  const country = fields.country === "ES" ? "ES" : fields.country === "PT" ? "PT" : "";
  if (country && fields.hq_town && (fields.lat === null || fields.lon === null)) {
    const point = await townPoint({ country, city: fields.hq_town, postcode: "" }).catch(() => null);
    if (point) { fields.lat = point.lat; fields.lon = point.lon; }
  }
  for (const base of fields.bases) {
    if (country && (base.lat === null || base.lon === null)) {
      const point = await townPoint({ country, city: base.town, postcode: "" }).catch(() => null);
      if (point) { base.lat = point.lat; base.lon = point.lon; }
    }
  }
  return fields;
}
const CARRIER_COLUMNS = ["name", "country", "hq_town", "hq_region", "lat", "lon", "bases", "tags", "description", "website", "phone", "email", "contact", "notes", "active", "connect_codes"];
function carrierValues(fields) {
  return CARRIER_COLUMNS.map((column) => (column === "bases" ? JSON.stringify(fields.bases) : fields[column]));
}
function cleanCustomerKey(value) {
  const key = text(value, 80);
  return /^(c:[^\s,;]{1,60}|a:\d+)$/.test(key) ? (key.startsWith("c:") ? `c:${key.slice(2).toUpperCase()}` : key) : "";
}

async function taskForFollowup(followup, accountName, by) {
  if (!followup.assigned_to) return null;
  try {
    const row = await createSystemTask({
      assignee_user: followup.assigned_to,
      title: `Sales follow-up: ${accountName} -- ${followup.text.slice(0, 120)}`,
      body: followup.text,
      due_date: followup.due_date || null,
      priority: "normal",
      source: "sales",
      source_key: `sales-followup:${followup.id}`,
      link: { page: "sales", tab: "followups", followup_id: followup.id },
      created_by: by || "system",
    });
    if (row?.id) await dbQuery("UPDATE sales_followups SET task_id = $2 WHERE id = $1", [followup.id, row.id]);
    return row;
  } catch (error) {
    console.error("Sales follow-up task not made:", error?.message || error);
    return null;
  }
}
async function closeFollowupTask(taskId, by) {
  if (!taskId) return;
  try {
    await dbQuery("UPDATE app_tasks SET status = 'done', done_by = $2, done_at = now(), updated_at = now() WHERE id = $1 AND status IN ('open', 'in_progress')", [taskId, by || ""]);
  } catch (error) {
    console.error("Sales follow-up task not closed:", error?.message || error);
  }
}

// ---- Emails ----------------------------------------------------------------
function recipientsOf(textValue) {
  return [...new Set(String(textValue || "").split(/[\s,;]+/).map((entry) => entry.trim().toLowerCase()).filter((entry) => entry.includes("@")))];
}
function linkBase(req) {
  const proto = String(req.headers["x-forwarded-proto"] || "").split(",")[0].trim() || (req.socket?.encrypted ? "https" : "http");
  const host = String(req.headers["x-forwarded-host"] || req.headers.host || "").split(",")[0].trim();
  return host ? `${proto}://${host}` : "";
}

// ---- A signed form is in ----------------------------------------------------
// The form becomes (or updates) its account at once, as "submitted" -- in
// Accounts and Customers, not active for purchases -- and the control
// address(es) in the settings get an email with everything needed to set the
// customer up in Connect and run the financial control. Activate (New
// accounts) makes it active afterwards. An account that is already active
// stays active (only its details are updated). Best effort on the email.
function accountFieldsOfIntake(data) {
  return {
    name: data.trading_name || data.company_name, legal_form: data.legal_form, nif: data.nif, address: data.address, postcode: data.postcode,
    city: data.city, district: data.district, phone: data.phone, mobile: data.mobile, email: data.email, website: data.website,
    contact_name: data.contact_name, contact_position: data.contact_position, owner: data.owner,
  };
}
async function intakeSubmitted(intakeId, { by, sendEmail, source, base }) {
  const intake = (await dbQuery("SELECT * FROM sales_intakes WHERE id = $1", [intakeId])).rows[0];
  if (!intake || intake.status !== "submitted") return { account: null, emailed: false };
  const data = intake.data || {};
  const fields = accountFieldsOfIntake(data);
  let account = null;
  const current = intake.account_id ? (await dbQuery("SELECT * FROM sales_accounts WHERE id = $1", [intake.account_id])).rows[0] : null;
  if (current) {
    account = await updateAccount(Number(current.id), { ...fields, status: current.status === "active" ? "active" : "submitted" });
  } else {
    account = await insertAccount({ ...fields, status: "submitted", salesman: intake.created_by || "" }, by || intake.created_by || "shop");
  }
  if (account?.id) await dbQuery("UPDATE sales_intakes SET account_id = $2, updated_at = now() WHERE id = $1", [intakeId, account.id]);
  const settings = await readSalesSettings();
  const recipients = [...new Set([...recipientsOf(settings.control_emails), ...recipientsOf(settings.notify_emails)])];
  let emailed = false;
  let emailError = recipients.length ? "" : "no control email in Sales manager › Settings";
  if (recipients.length) {
    const line = (label, value) => (value ? `${label}: ${value}` : "");
    const result = await sendEmail({
      recipients,
      subject: `New account to check: ${data.trading_name || data.company_name} (${data.city}) -- intake #${intakeId}`,
      body: [
        `A signed new-account form came in (${source === "shop" ? "filled in by the shop through its link" : `filled in by ${by}`}).`,
        `The account is saved as SUBMITTED -- not active for purchases until the financial control is done and it is activated in`,
        `SnappySjaak › Sales manager › New accounts (intake #${intakeId}).`,
        "",
        line("Company", data.company_name),
        line("Trading name", data.trading_name),
        line("Legal form", data.legal_form),
        line("NIF", data.nif),
        line("Address", [data.address, `${data.postcode || ""} ${data.city || ""}`.trim(), data.district].filter(Boolean).join(", ")),
        line("Owner", data.owner),
        line("Contact", [data.contact_name, data.contact_position].filter(Boolean).join(", ")),
        line("Phone", [data.phone, data.mobile].filter(Boolean).join(" / ")),
        line("Email", data.email),
        line("Website", data.website),
        line("IBAN", data.iban),
        line("BIC", data.bic),
        line("Payment", data.payment_method),
        line("Notes", data.notes),
        line("Signed by", [intake.signed_name, intake.signed_position, intake.signed_date ? String(intake.signed_date).slice(0, 10) : ""].filter(Boolean).join(", ")),
        line("Salesman", intake.created_by),
        "",
        base ? `Open: ${base}/` : "",
      ].filter((entry, index, all) => entry !== "" || (all[index - 1] !== "" && index > 0)).join("\n"),
    }).catch((error) => ({ ok: false, reason: error?.message || String(error) }));
    emailed = Boolean(result?.ok);
    emailError = result?.ok ? "" : result?.reason || "not sent";
  }
  console.log(`Sales intake ${intakeId}: submitted (${source}), account ${account?.id || "-"} submitted${emailed ? ", control emailed" : ` (${emailError})`}`);
  return { account, emailed, email_error: emailError };
}

// ---------------------------------------------------------------------------
// HTTP (logged in)

export function createSalesRoutes({ sendJson, readRequestJson, requirePermission, PERMISSIONS, ptCustomers, sendEmail, readUsers, customerFigures = async () => ({ by_code: {} }) }) {
  return async function handleSalesRoute(req, res, url, requestUser) {
    const pathname = url.pathname;
    if (pathname !== "/api/sales" && !pathname.startsWith("/api/sales/")) return false;
    if (!requirePermission(res, requestUser, PERMISSIONS.SALES_VIEW)) return true;
    if (!isDatabaseEnabled()) {
      sendJson(res, 503, { error: "The sales manager needs the database" });
      return true;
    }
    const by = requestUser.username;
    const method = req.method;
    let match;
    try {
      // ---- Settings + lists for the page
      if (pathname === "/api/sales/settings") {
        if (method === "GET") {
          const users = (await readUsers()).map((user) => user.username).sort();
          sendJson(res, 200, { settings: await readSalesSettings(), users, statuses: { account: SALES_ACCOUNT_STATUSES, intake: SALES_INTAKE_STATUSES, visit: SALES_VISIT_STATUSES } });
          return true;
        }
        if (method === "PUT") {
          sendJson(res, 200, { settings: await writeSalesSettings(await readRequestJson(req), by) });
          return true;
        }
      }

      // ---- Customers (PT / ES): the table + map, and the card upload
      if (pathname === "/api/sales/customers" && method === "GET") {
        sendJson(res, 200, await buildCustomerList({ connectCustomers: ptCustomers, customerFigures, fresh: url.searchParams.get("fresh") === "1" }));
        resumeFormerTowns();
        return true;
      }
      // "Not the same shop": a former customer wrongly matched with a possible customer.
      if (pathname === "/api/sales/former/not-same" && method === "POST") {
        const body = await readRequestJson(req);
        const pair = `${text(body?.code, 40).toUpperCase()}|${id(body?.account_id)}`;
        if (!/^.+\|[1-9]\d*$/.test(pair)) {
          sendJson(res, 400, { error: "Which former customer and possible customer?" });
          return true;
        }
        const current = (await dbQuery("SELECT value FROM sales_settings WHERE key = 'former_not_same'")).rows[0]?.value?.pairs || [];
        await dbQuery(
          `INSERT INTO sales_settings (key, value, updated_by, updated_at) VALUES ('former_not_same', $1, $2, now())
           ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_by = EXCLUDED.updated_by, updated_at = now()`,
          [JSON.stringify({ pairs: [...new Set([...current, pair])] }), by],
        );
        sendJson(res, 200, { ok: true });
        return true;
      }
      // ---- Possible customers: start a search / how far it is
      if (pathname === "/api/sales/leads/search") {
        if (method === "GET") {
          const counts = (await dbQuery("SELECT country, count(*)::int AS n FROM sales_accounts WHERE status = 'lead' GROUP BY country")).rows;
          sendJson(res, 200, { job: leadJob, leads: Object.fromEntries(counts.map((row) => [row.country || "?", row.n])) });
          return true;
        }
        if (method === "POST") {
          if (leadJob.running) {
            sendJson(res, 409, { error: "A search is already running", job: leadJob });
            return true;
          }
          const body = await readRequestJson(req);
          const radiusKm = Math.min(50, Math.max(2, Number(body?.radius_km) || 30));
          const kinds = (Array.isArray(body?.kinds) ? body.kinds : ["florist", "garden_centre"]).filter((kind) => LEAD_KINDS[kind]);
          const countries = (Array.isArray(body?.countries) ? body.countries : ["PT", "ES"]).filter((country) => ["PT", "ES"].includes(country));
          if (!kinds.length || !countries.length) {
            sendJson(res, 400, { error: "Choose at least one kind of shop and one country" });
            return true;
          }
          const around = ["customers", "former", "both"].includes(body?.around) ? body.around : "customers";
          runLeadSearch({ radiusKm, kinds, countries, around, by }).catch(() => {});
          sendJson(res, 200, { job: leadJob });
          return true;
        }
      }
      // A prepared file of possible customers (made outside the app with the
      // same search -- scripts/sales-leads-search.mjs): saved the same way.
      if (pathname === "/api/sales/leads/import" && method === "POST") {
        if (leadJob.running) {
          sendJson(res, 409, { error: "A search is running -- wait until it is done" });
          return true;
        }
        const body = await readRequestJson(req, 16 * 1024 * 1024);
        let file = body?.leads ? body : null;
        if (!file && body?.file_base64) {
          try { file = JSON.parse(Buffer.from(String(body.file_base64).replace(/^data:[^,]*,/, ""), "base64").toString("utf8")); } catch { file = null; }
        }
        if (!file || !Array.isArray(file.leads)) {
          sendJson(res, 400, { error: "Not a possible-customers file (expected JSON with \"leads\")" });
          return true;
        }
        const saved = await saveLeads(file.leads.slice(0, 20000), by);
        console.log(`Sales leads: file ${text(body?.file_name, 120)} by ${by}: ${saved.added} new, ${saved.updated} updated, ${saved.skipped} skipped, ${saved.invalid} invalid`);
        sendJson(res, 200, { ...saved, total: file.leads.length, made_at: text(file.made_at, 40), radius_km: Number(file.radius_km) || null });
        return true;
      }
      if (pathname === "/api/sales/customers/import" && method === "POST") {
        const body = await readRequestJson(req, 8 * 1024 * 1024);
        const base64 = String(body?.file_base64 || "").replace(/^data:[^,]*,/, "");
        if (!base64) {
          sendJson(res, 400, { error: "Choose the Connect customer file (CSV)" });
          return true;
        }
        try {
          const buffer = Buffer.from(base64, "base64");
          const decoded = decodeConnectText(buffer);
          // The relation list (all customers, old too) or the customer cards.
          sendJson(res, 200, isConnectRelationList(decoded) ? await importRelationList(decoded, body?.file_name, by) : await importCustomerCards(buffer, body?.file_name, by));
        } catch (importError) {
          sendJson(res, 400, { error: importError instanceof Error ? importError.message : String(importError) });
        }
        return true;
      }

      // ---- Carriers + which carrier delivers which customer
      if (pathname === "/api/sales/carriers" && method === "GET") {
        await ensureCarrierSeed();
        const [carriers, links] = await Promise.all([
          dbQuery("SELECT * FROM sales_carriers ORDER BY active DESC, country, name"),
          dbQuery("SELECT customer_key, carrier_id, role, note, created_by, created_at FROM sales_customer_carriers ORDER BY created_at"),
        ]);
        sendJson(res, 200, { carriers: carriers.rows.map(carrierRow), links: links.rows.map((row) => ({ ...row, carrier_id: Number(row.carrier_id) })), tags: CARRIER_TAGS });
        return true;
      }
      if (pathname === "/api/sales/carriers" && method === "POST") {
        const fields = await placeCarrier(cleanCarrier(await readRequestJson(req)));
        if (!fields.name) {
          sendJson(res, 400, { error: "Give the carrier a name" });
          return true;
        }
        const values = carrierValues(fields);
        const row = (await dbQuery(
          `INSERT INTO sales_carriers (${CARRIER_COLUMNS.join(", ")}, created_by) VALUES (${CARRIER_COLUMNS.map((_, index) => `$${index + 1}`).join(", ")}, $${values.length + 1}) RETURNING *`,
          [...values, by],
        )).rows[0];
        sendJson(res, 200, { carrier: carrierRow(row) });
        return true;
      }
      if ((match = pathname.match(/^\/api\/sales\/carriers\/(\d+)$/)) && method === "PATCH") {
        const carrierId = id(match[1]);
        const current = (await dbQuery("SELECT * FROM sales_carriers WHERE id = $1", [carrierId])).rows[0];
        if (!current) {
          sendJson(res, 404, { error: "No such carrier" });
          return true;
        }
        const body = await readRequestJson(req);
        const fields = cleanCarrier(body, carrierRow(current));
        // A changed town without new coordinates: look the town up again.
        if (body?.hq_town !== undefined && body.hq_town !== current.hq_town && body.lat === undefined) { fields.lat = null; fields.lon = null; }
        await placeCarrier(fields);
        if (!fields.name) {
          sendJson(res, 400, { error: "Give the carrier a name" });
          return true;
        }
        const values = carrierValues(fields);
        const row = (await dbQuery(
          `UPDATE sales_carriers SET ${CARRIER_COLUMNS.map((column, index) => `${column} = $${index + 1}`).join(", ")}, updated_at = now() WHERE id = $${values.length + 1} RETURNING *`,
          [...values, carrierId],
        )).rows[0];
        sendJson(res, 200, { carrier: carrierRow(row) });
        return true;
      }
      // "Not a transport company": a Connect customer whose name looked like one.
      if (pathname === "/api/sales/carriers/not-carrier" && method === "POST") {
        const body = await readRequestJson(req);
        const code = text(body?.code, 40).toUpperCase();
        if (!code) {
          sendJson(res, 400, { error: "Which Connect code?" });
          return true;
        }
        const codes = await readNotCarrierCodes();
        if (body?.undo) codes.delete(code); else codes.add(code);
        await dbQuery(
          `INSERT INTO sales_settings (key, value, updated_by, updated_at) VALUES ('not_carriers', $1, $2, now())
           ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_by = EXCLUDED.updated_by, updated_at = now()`,
          [JSON.stringify({ codes: [...codes].sort() }), by],
        );
        sendJson(res, 200, { ok: true });
        return true;
      }
      if (pathname === "/api/sales/carriers/links" && (method === "POST" || method === "DELETE")) {
        const body = await readRequestJson(req);
        const customerKey = cleanCustomerKey(body?.customer_key);
        const carrierId = id(body?.carrier_id);
        if (!customerKey || !carrierId) {
          sendJson(res, 400, { error: "Choose a customer and a carrier" });
          return true;
        }
        if (method === "DELETE") {
          await dbQuery("DELETE FROM sales_customer_carriers WHERE customer_key = $1 AND carrier_id = $2", [customerKey, carrierId]);
        } else {
          const role = ["main", "backup"].includes(body?.role) ? body.role : "main";
          await dbQuery(
            `INSERT INTO sales_customer_carriers (customer_key, carrier_id, role, note, created_by) VALUES ($1, $2, $3, $4, $5)
             ON CONFLICT (customer_key, carrier_id) DO UPDATE SET role = EXCLUDED.role, note = EXCLUDED.note`,
            [customerKey, carrierId, role, text(body?.note, 500), by],
          );
        }
        sendJson(res, 200, { ok: true });
        return true;
      }

      // ---- Accounts (prospects + PT / ES Connect customers to pick from)
      if (pathname === "/api/sales/accounts" && method === "GET") {
        const [rows, customers] = await Promise.all([
          dbQuery(`SELECT a.*,
              (SELECT max(planned_date) FROM sales_visits v WHERE v.account_id = a.id AND v.status = 'done') AS last_visit,
              (SELECT min(planned_date) FROM sales_visits v WHERE v.account_id = a.id AND v.status = 'planned') AS next_visit,
              (SELECT count(*)::int FROM sales_followups f LEFT JOIN app_tasks t ON t.id = f.task_id WHERE f.account_id = a.id AND f.done_at IS NULL AND COALESCE(t.status, '') <> 'done') AS open_followups
            FROM sales_accounts a ORDER BY a.name`),
          ptCustomers(),
        ]);
        const linked = new Set(rows.rows.map((row) => String(row.connect_code || "").toUpperCase()).filter(Boolean));
        const isCarrier = await carrierDetector();
        sendJson(res, 200, { accounts: rows.rows.map(accountRow), connect_customers: customers.filter((customer) => !linked.has(customer.code) && !isCarrier(customer.code, customer.name)) });
        return true;
      }
      if (pathname === "/api/sales/accounts" && method === "POST") {
        const body = await readRequestJson(req);
        const account = body?.connect_code && !body?.name
          ? await accountForConnectCode(body.connect_code, ptCustomers, by)
          : await insertAccount(body, by);
        if (!account) {
          sendJson(res, 400, { error: "Give a name (or a PT / ES Connect customer code)" });
          return true;
        }
        sendJson(res, 200, { account });
        return true;
      }
      if ((match = pathname.match(/^\/api\/sales\/accounts\/(\d+)$/))) {
        const accountId = id(match[1]);
        if (method === "GET") {
          const [account, visits, followups, intakes] = await Promise.all([
            dbQuery("SELECT * FROM sales_accounts WHERE id = $1", [accountId]),
            dbQuery("SELECT * FROM sales_visits WHERE account_id = $1 ORDER BY planned_date DESC, planned_time DESC", [accountId]),
            dbQuery("SELECT f.*, t.status AS task_status FROM sales_followups f LEFT JOIN app_tasks t ON t.id = f.task_id WHERE f.account_id = $1 ORDER BY f.due_date NULLS LAST, f.id", [accountId]),
            dbQuery("SELECT * FROM sales_intakes WHERE account_id = $1 ORDER BY id DESC", [accountId]),
          ]);
          if (!account.rows[0]) {
            sendJson(res, 404, { error: "No such account" });
            return true;
          }
          sendJson(res, 200, { account: accountRow(account.rows[0]), visits: visits.rows.map(visitRow), followups: followups.rows.map(followupRow), intakes: intakes.rows.map((row) => intakeRow(row)) });
          return true;
        }
        if (method === "PATCH") {
          const account = await updateAccount(accountId, await readRequestJson(req));
          sendJson(res, account ? 200 : 404, account ? { account } : { error: "No such account" });
          return true;
        }
      }

      // ---- Visits
      if (pathname === "/api/sales/visits" && method === "GET") {
        const from = isoDay(url.searchParams.get("from"));
        const to = isoDay(url.searchParams.get("to"));
        const salesman = text(url.searchParams.get("salesman"), 80);
        const params = [];
        const where = [];
        if (from) { params.push(from); where.push(`v.planned_date >= $${params.length}`); }
        if (to) { params.push(to); where.push(`v.planned_date <= $${params.length}`); }
        if (salesman) { params.push(salesman); where.push(`v.salesman = $${params.length}`); }
        const rows = await dbQuery(
          `SELECT v.*, a.name AS account_name, a.city AS account_city, a.connect_code AS account_code, a.status AS account_status
           FROM sales_visits v JOIN sales_accounts a ON a.id = v.account_id ${where.length ? `WHERE ${where.join(" AND ")}` : ""}
           ORDER BY v.planned_date, v.planned_time, v.id LIMIT 2000`,
          params,
        );
        sendJson(res, 200, { visits: rows.rows.map(visitRow) });
        return true;
      }
      if (pathname === "/api/sales/visits" && method === "POST") {
        const body = await readRequestJson(req);
        let accountId = id(body?.account_id);
        if (!accountId && body?.connect_code) accountId = (await accountForConnectCode(body.connect_code, ptCustomers, by))?.id || 0;
        const day = isoDay(body?.planned_date);
        if (!accountId || !day) {
          sendJson(res, 400, { error: "Pick a customer and a date" });
          return true;
        }
        const result = await dbQuery(
          `INSERT INTO sales_visits (account_id, planned_date, planned_time, salesman, purpose, status, created_by)
           VALUES ($1, $2, $3, $4, $5, 'planned', $6) RETURNING *`,
          [accountId, day, hhmm(body?.planned_time), text(body?.salesman, 80) || by, text(body?.purpose, 1000), by],
        );
        sendJson(res, 200, { visit: visitRow(result.rows[0]) });
        return true;
      }
      if ((match = pathname.match(/^\/api\/sales\/visits\/(\d+)$/)) && method === "PATCH") {
        const visitId = id(match[1]);
        const body = await readRequestJson(req);
        const current = (await dbQuery("SELECT * FROM sales_visits WHERE id = $1", [visitId])).rows[0];
        if (!current) {
          sendJson(res, 404, { error: "No such visit" });
          return true;
        }
        const pick = (key, clean) => (body?.[key] === undefined ? current[key] : clean(body[key]));
        const status = SALES_VISIT_STATUSES.includes(body?.status) ? body.status : current.status;
        const result = await dbQuery(
          `UPDATE sales_visits SET planned_date = $2, planned_time = $3, salesman = $4, purpose = $5, status = $6, report = $7, outcome = $8,
             done_at = CASE WHEN $6 = 'done' AND done_at IS NULL THEN now() WHEN $6 <> 'done' THEN NULL ELSE done_at END, updated_at = now()
           WHERE id = $1 RETURNING *`,
          [visitId, pick("planned_date", isoDay) || current.planned_date, pick("planned_time", hhmm), pick("salesman", (value) => text(value, 80)),
            pick("purpose", (value) => text(value, 1000)), status, pick("report", (value) => text(value, 8000)), pick("outcome", (value) => text(value, 200))],
        );
        sendJson(res, 200, { visit: visitRow(result.rows[0]) });
        return true;
      }

      // ---- Follow-ups
      if (pathname === "/api/sales/followups" && method === "GET") {
        const assigned = text(url.searchParams.get("assigned_to"), 80);
        const params = [];
        let where = "";
        if (assigned) { params.push(assigned); where = "WHERE f.assigned_to = $1"; }
        const rows = await dbQuery(
          `SELECT f.*, t.status AS task_status, a.name AS account_name, a.city AS account_city
           FROM sales_followups f JOIN sales_accounts a ON a.id = f.account_id LEFT JOIN app_tasks t ON t.id = f.task_id ${where}
           ORDER BY (f.done_at IS NOT NULL OR COALESCE(t.status, '') = 'done'), f.due_date NULLS LAST, f.id DESC LIMIT 2000`,
          params,
        );
        sendJson(res, 200, { followups: rows.rows.map(followupRow) });
        return true;
      }
      if (pathname === "/api/sales/followups" && method === "POST") {
        const body = await readRequestJson(req);
        const accountId = id(body?.account_id);
        const note = text(body?.text, 2000);
        if (!accountId || !note) {
          sendJson(res, 400, { error: "A follow-up needs a customer and what to do" });
          return true;
        }
        const result = await dbQuery(
          `INSERT INTO sales_followups (account_id, visit_id, due_date, assigned_to, text, created_by) VALUES ($1, $2, $3, $4, $5, $6) RETURNING *`,
          [accountId, id(body?.visit_id) || null, isoDay(body?.due_date) || null, text(body?.assigned_to, 80), note, by],
        );
        const followup = followupRow(result.rows[0]);
        const account = (await dbQuery("SELECT name FROM sales_accounts WHERE id = $1", [accountId])).rows[0];
        await taskForFollowup(followup, account?.name || "customer", by);
        sendJson(res, 200, { followup });
        return true;
      }
      if ((match = pathname.match(/^\/api\/sales\/followups\/(\d+)$/)) && method === "PATCH") {
        const followupId = id(match[1]);
        const body = await readRequestJson(req);
        const current = (await dbQuery("SELECT * FROM sales_followups WHERE id = $1", [followupId])).rows[0];
        if (!current) {
          sendJson(res, 404, { error: "No such follow-up" });
          return true;
        }
        const done = body?.done === true;
        const reopen = body?.done === false;
        const result = await dbQuery(
          `UPDATE sales_followups SET due_date = $2, text = $3,
             done_at = CASE WHEN $4 THEN COALESCE(done_at, now()) WHEN $5 THEN NULL ELSE done_at END,
             done_by = CASE WHEN $4 THEN $6 WHEN $5 THEN '' ELSE done_by END
           WHERE id = $1 RETURNING *`,
          [followupId, body?.due_date === undefined ? current.due_date : isoDay(body.due_date) || null, body?.text === undefined ? current.text : text(body.text, 2000) || current.text, done, reopen, by],
        );
        if (done) await closeFollowupTask(current.task_id, by);
        sendJson(res, 200, { followup: followupRow(result.rows[0]) });
        return true;
      }

      // ---- Intakes
      if (pathname === "/api/sales/intakes" && method === "GET") {
        const rows = await dbQuery(
          `SELECT i.*, a.name AS account_name FROM sales_intakes i LEFT JOIN sales_accounts a ON a.id = i.account_id ORDER BY i.id DESC LIMIT 1000`,
        );
        sendJson(res, 200, { intakes: rows.rows.map((row) => intakeRow(row)) });
        return true;
      }
      if (pathname === "/api/sales/intakes" && method === "POST") {
        const body = await readRequestJson(req, 600 * 1024);
        const data = cleanIntakeData(body?.data);
        const signature = cleanSignature(body?.signature_png);
        const submit = body?.submit === true;
        const signedName = text(body?.signed_name, 120);
        if (submit) {
          const problems = intakeProblems(data, signature, signedName);
          if (problems.length) {
            sendJson(res, 400, { error: `Still needed: ${problems.join(", ")}` });
            return true;
          }
        }
        const result = await dbQuery(
          `INSERT INTO sales_intakes (account_id, status, data, signature_png, signed_name, signed_position, signed_date, authority_to_sign, submitted_at, created_by)
           VALUES ($1, $2, $3, $4, $5, $6, $7, $8, ${submit ? "now()" : "NULL"}, $9) RETURNING *`,
          [id(body?.account_id) || null, submit ? "submitted" : "draft", JSON.stringify(data), signature, signedName, text(body?.signed_position, 120),
            isoDay(body?.signed_date) || null, body?.authority_to_sign === true, by],
        );
        let made = {};
        if (submit) made = await intakeSubmitted(Number(result.rows[0].id), { by, sendEmail, source: "app", base: linkBase(req) });
        const saved = (await dbQuery("SELECT * FROM sales_intakes WHERE id = $1", [result.rows[0].id])).rows[0];
        sendJson(res, 200, { intake: intakeRow(saved, { withSignature: true }), account: made.account || null, emailed: Boolean(made.emailed), email_error: made.email_error || "" });
        return true;
      }
      if ((match = pathname.match(/^\/api\/sales\/intakes\/(\d+)$/))) {
        const intakeId = id(match[1]);
        const current = (await dbQuery("SELECT * FROM sales_intakes WHERE id = $1", [intakeId])).rows[0];
        if (!current) {
          sendJson(res, 404, { error: "No such intake" });
          return true;
        }
        if (method === "GET") {
          sendJson(res, 200, { intake: intakeRow(current, { withSignature: true }) });
          return true;
        }
        if (method === "PATCH") {
          if (["approved", "rejected"].includes(current.status)) {
            sendJson(res, 409, { error: "This intake is closed" });
            return true;
          }
          const body = await readRequestJson(req, 600 * 1024);
          const data = body?.data ? cleanIntakeData(body.data) : current.data;
          const signature = body?.signature_png === undefined ? current.signature_png : cleanSignature(body.signature_png);
          const signedName = body?.signed_name === undefined ? current.signed_name : text(body.signed_name, 120);
          const submit = body?.submit === true;
          if (submit) {
            const problems = intakeProblems(data, signature, signedName);
            if (problems.length) {
              sendJson(res, 400, { error: `Still needed: ${problems.join(", ")}` });
              return true;
            }
          }
          const result = await dbQuery(
            `UPDATE sales_intakes SET data = $2, signature_png = $3, signed_name = $4, signed_position = $5, signed_date = $6, authority_to_sign = $7,
               account_id = $8, status = CASE WHEN $9 THEN 'submitted' ELSE status END, submitted_at = CASE WHEN $9 THEN now() ELSE submitted_at END, updated_at = now()
             WHERE id = $1 RETURNING *`,
            [intakeId, JSON.stringify(data), signature, signedName, body?.signed_position === undefined ? current.signed_position : text(body.signed_position, 120),
              body?.signed_date === undefined ? current.signed_date : isoDay(body.signed_date) || null,
              body?.authority_to_sign === undefined ? current.authority_to_sign : body.authority_to_sign === true,
              body?.account_id === undefined ? current.account_id : id(body.account_id) || null, submit],
          );
          let made = {};
          if (submit) made = await intakeSubmitted(intakeId, { by, sendEmail, source: "app", base: linkBase(req) });
          const saved = (await dbQuery("SELECT * FROM sales_intakes WHERE id = $1", [intakeId])).rows[0];
          sendJson(res, 200, { intake: intakeRow(saved || result.rows[0], { withSignature: true }), account: made.account || null, emailed: Boolean(made.emailed), email_error: made.email_error || "" });
          return true;
        }
      }
      // A one-time link for the shop, emailed (or only shown, without an address).
      if ((match = pathname.match(/^\/api\/sales\/intakes\/(\d+)\/send$/)) && method === "POST") {
        const intakeId = id(match[1]);
        const body = await readRequestJson(req);
        const current = (await dbQuery("SELECT * FROM sales_intakes WHERE id = $1", [intakeId])).rows[0];
        if (!current || ["submitted", "approved", "rejected"].includes(current.status)) {
          sendJson(res, 409, { error: "Only a draft or a sent intake can get a new link" });
          return true;
        }
        const email = text(body?.email, 160).toLowerCase();
        const token = crypto.randomBytes(32).toString("base64url");
        const expires = new Date(Date.now() + INTAKE_LINK_DAYS * 24 * 60 * 60 * 1000).toISOString();
        await dbQuery(
          "UPDATE sales_intakes SET token_hash = $2, token_expires_at = $3, sent_to_email = $4, status = 'sent', updated_at = now() WHERE id = $1",
          [intakeId, hashIntakeToken(token), expires, email],
        );
        const link = `${linkBase(req)}/intake/${token}`;
        let emailed = false;
        let emailError = "";
        if (email.includes("@")) {
          const settings = await readSalesSettings();
          const result = await sendEmail({
            recipients: [email],
            subject: `${settings.seller_name} -- Pedido de abertura de conta / Account application`,
            body: [
              "Olá,",
              "",
              `Para abrir a sua conta com ${settings.seller_name}, preencha e assine o formulário neste link (válido ${INTAKE_LINK_DAYS} dias):`,
              link,
              "",
              `To open your account with ${settings.seller_name}, please fill in and sign the form at the link above (valid ${INTAKE_LINK_DAYS} days).`,
              "",
              settings.seller_name,
              [settings.seller_phone, settings.seller_email].filter(Boolean).join(" · "),
            ].join("\n"),
          });
          emailed = result.ok;
          emailError = result.ok ? "" : result.reason || "not sent";
        }
        console.log(`Sales intake ${intakeId}: link made by ${by}${email ? ` for ${email}` : ""}${emailed ? " (emailed)" : ""}`);
        sendJson(res, 200, { link, expires_at: expires, emailed, email_error: emailError });
        return true;
      }
      // Approve: the form becomes (or updates) the shop's account.
      if ((match = pathname.match(/^\/api\/sales\/intakes\/(\d+)\/(approve|reject)$/)) && method === "POST") {
        const intakeId = id(match[1]);
        const current = (await dbQuery("SELECT * FROM sales_intakes WHERE id = $1", [intakeId])).rows[0];
        if (!current || current.status !== "submitted") {
          sendJson(res, 409, { error: "Only a submitted intake can be approved or rejected" });
          return true;
        }
        if (match[2] === "reject") {
          const body = await readRequestJson(req);
          await dbQuery("UPDATE sales_intakes SET status = 'rejected', approved_by = $2, approved_at = now(), review_note = $3, token_hash = '', updated_at = now() WHERE id = $1",
            [intakeId, by, text(body?.note, 1000)]);
          // Not through the control: its account goes back to prospect (an
          // active one stays active).
          if (current.account_id) await dbQuery("UPDATE sales_accounts SET status = 'prospect', updated_at = now() WHERE id = $1 AND status = 'submitted'", [current.account_id]);
          sendJson(res, 200, { ok: true });
          return true;
        }
        // Activate (the financial control is done): the account becomes active.
        const fields = accountFieldsOfIntake(current.data || {});
        const account = current.account_id
          ? await updateAccount(Number(current.account_id), { ...fields, status: "active" })
          : await insertAccount({ ...fields, status: "active", salesman: current.created_by }, by);
        await dbQuery("UPDATE sales_intakes SET status = 'approved', account_id = $2, approved_by = $3, approved_at = now(), token_hash = '', updated_at = now() WHERE id = $1",
          [intakeId, account?.id || null, by]);
        console.log(`Sales intake ${intakeId}: activated by ${by} (account ${account?.id || "-"})`);
        sendJson(res, 200, { account });
        return true;
      }
    } catch (error) {
      sendJson(res, 500, { error: error instanceof Error ? error.message : String(error) });
      return true;
    }
    sendJson(res, 404, { error: "Unknown sales route" });
    return true;
  };
}

// ---------------------------------------------------------------------------
// HTTP (no login): the shop's own form through its one-time link.

const publicHits = new Map();
function rateLimited(req) {
  const ip = String(req.headers["x-forwarded-for"] || req.socket?.remoteAddress || "").split(",")[0].trim() || "?";
  const now = Date.now();
  const hits = (publicHits.get(ip) || []).filter((at) => now - at < 10 * 60 * 1000);
  hits.push(now);
  publicHits.set(ip, hits);
  if (publicHits.size > 5000) publicHits.clear();
  return { limited: hits.length > 60, ip };
}

export function createSalesPublicRoutes({ sendJson, readRequestJson, sendEmail }) {
  return async function handleSalesPublicRoute(req, res, url) {
    const match = url.pathname.match(/^\/api\/public\/sales-intake\/([A-Za-z0-9_-]{20,100})$/);
    if (!match) return false;
    const { limited, ip } = rateLimited(req);
    if (limited) {
      sendJson(res, 429, { error: "Too many requests -- try again in a few minutes" });
      return true;
    }
    if (!isDatabaseEnabled()) {
      sendJson(res, 503, { error: "Not available right now" });
      return true;
    }
    try {
      const row = (await dbQuery("SELECT * FROM sales_intakes WHERE token_hash = $1", [hashIntakeToken(match[1])])).rows[0];
      const expired = row && (!row.token_expires_at || new Date(row.token_expires_at).getTime() < Date.now());
      if (!row || expired || row.status !== "sent") {
        const done = row && ["submitted", "approved"].includes(row.status);
        sendJson(res, done ? 409 : 404, { error: done ? "Este formulário já foi enviado. Obrigado! / This form has already been sent. Thank you!" : "Link inválido ou expirado / This link is not valid or has expired" });
        return true;
      }
      const settings = publicSettings(await readSalesSettings());
      if (req.method === "GET") {
        sendJson(res, 200, { settings, data: row.data || {}, signed_name: row.signed_name || "", signed_position: row.signed_position || "", expires_at: row.token_expires_at });
        return true;
      }
      if (req.method === "POST") {
        const body = await readRequestJson(req, 400 * 1024);
        const data = cleanIntakeData(body?.data);
        const signature = cleanSignature(body?.signature_png);
        const signedName = text(body?.signed_name, 120);
        const problems = intakeProblems(data, signature, signedName);
        if (problems.length) {
          sendJson(res, 400, { error: `Falta / Still needed: ${problems.join(", ")}` });
          return true;
        }
        await dbQuery(
          `UPDATE sales_intakes SET data = $2, signature_png = $3, signed_name = $4, signed_position = $5, signed_date = $6, authority_to_sign = $7,
             status = 'submitted', submitted_at = now(), submitted_ip = $8, token_hash = '', updated_at = now() WHERE id = $1 AND status = 'sent'`,
          [row.id, JSON.stringify(data), signature, signedName, text(body?.signed_position, 120), isoDay(body?.signed_date) || new Date().toISOString().slice(0, 10),
            body?.authority_to_sign === true, ip],
        );
        // The account (submitted) + the email to the control address.
        await intakeSubmitted(Number(row.id), { by: "", sendEmail, source: "shop", base: linkBase(req) })
          .catch((error) => console.error(`Sales intake ${row.id}: account / email failed:`, error?.message || error));
        console.log(`Sales intake ${row.id}: submitted by the shop (${data.company_name})`);
        sendJson(res, 200, { ok: true });
        return true;
      }
      sendJson(res, 405, { error: "Method not allowed" });
      return true;
    } catch (error) {
      sendJson(res, 500, { error: error instanceof Error ? error.message : String(error) });
      return true;
    }
  };
}
