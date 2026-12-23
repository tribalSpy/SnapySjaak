// Possible customers, searched outside the app (OpenStreetMap turns the
// server's shared address away quickly). Same search as Sales manager ›
// Customers › Find possible customers; the result is a JSON file to upload
// there ("Upload prepared file").
//
//   node scripts/sales-leads-search.mjs --out leads.json [--radius 30] [--kinds florist,garden_centre] [--countries PT,ES] <cards.csv> [more cards.csv]
//
// The cards are Connect's klantkaart print (CSV), as uploaded in Customers.
import fs from "node:fs";
import { collectLeadTowns, decodeConnectText, parseConnectCustomerCards, searchLeads } from "../server/sales.js";

const args = process.argv.slice(2);
const option = (name, fallback) => {
  const index = args.indexOf(`--${name}`);
  if (index === -1) return fallback;
  const [value] = args.splice(index, 2).slice(1);
  return value;
};
const out = option("out", "sales-leads.json");
const radiusKm = Math.min(50, Math.max(2, Number(option("radius", "30")) || 30));
const kinds = option("kinds", "florist,garden_centre").split(",").map((entry) => entry.trim()).filter((entry) => ["florist", "garden_centre"].includes(entry));
const countries = option("countries", "PT,ES").split(",").map((entry) => entry.trim().toUpperCase()).filter((entry) => ["PT", "ES"].includes(entry));
if (!args.length) {
  console.error("Give the Connect customer card file(s).");
  process.exit(1);
}
const cardRows = args.flatMap((file) => parseConnectCustomerCards(decodeConnectText(fs.readFileSync(file))))
  .filter((card) => card.country)
  .map((card) => ({ code: card.code, country: card.country, data: card }));
const { towns, known } = collectLeadTowns(cardRows, [], countries);
console.log(`${cardRows.length} cards, ${towns.length} towns; ${radiusKm} km; ${kinds.join(", ")}; ${countries.join(", ")}`);
let last = "";
const found = await searchLeads({
  towns, known, radiusKm, kinds,
  progress: (update) => {
    const line = update.step || `${update.towns_done !== undefined ? `towns ${update.towns_done}` : ""}${update.centres_done !== undefined ? ` searched ${update.centres_done}, found ${update.found}` : ""}`;
    if (line && line !== last) { console.log(line); last = line; }
  },
});
fs.writeFileSync(out, JSON.stringify({
  source: "OpenStreetMap (© OpenStreetMap contributors)",
  made_at: new Date().toISOString(),
  radius_km: radiusKm,
  kinds,
  countries,
  towns: towns.length,
  centres: found.centres,
  problems: found.problems,
  leads: found.leads,
}, null, 1));
const byCountry = found.leads.reduce((counts, lead) => ({ ...counts, [lead.country]: (counts[lead.country] || 0) + 1 }), {});
console.log(`${found.leads.length} possible customers (${JSON.stringify(byCountry)}), ${found.skipped} skipped -> ${out}`);
if (found.problems.length) console.log(`Problems:\n  ${found.problems.join("\n  ")}`);
