import { existsSync, promises as fs } from "node:fs";
import path from "node:path";

const REQUIRED_HEADERS = [
  "Klantcode",
  "Naam",
  "Lengte",
  "Cr2",
  "Cr3",
  "Land",
  "Aantal",
  "Som",
  "Vertrek",
  "Bestel",
  "Broncode",
  "Tak",
  "Hoes",
  "Bun",
];

const YYBU_SHEETS = {
  "Plast|3T": "YYBU3P",
  "Plast|4T": "YYBU4P",
  "Plast|5T": "YYBU5P",
  "Plast|10T": "YYB10P",
  "Kraft|3T": "YYBU3K",
  "Kraft|4T": "YYBU4K",
  "Kraft|5T": "YYBU5K",
  "Kraft|10T": "YYB10K",
};

function trimValue(value) {
  if (value == null) {
    return null;
  }
  if (typeof value === "string") {
    const trimmed = value.trim();
    return trimmed || null;
  }
  return value;
}

function parseNumber(value) {
  if (value == null || value === "") {
    return null;
  }
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : null;
  }
  const normalized = String(value).trim().replace(/\./g, "").replace(",", ".");
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : null;
}

function parseInteger(value) {
  const parsed = parseNumber(value);
  return parsed == null ? null : Math.trunc(parsed);
}

function normalizeDate(value) {
  const raw = String(value || "").trim();
  if (!raw) {
    return null;
  }
  let match = raw.match(/^(\d{2})-(\d{2})-(\d{4})$/);
  if (match) {
    return `${match[3]}-${match[2]}-${match[1]}`;
  }
  match = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (match) {
    return `${match[1]}-${match[2]}-${match[3]}`;
  }
  return raw;
}

function extractTak(name) {
  if (!name) {
    return null;
  }
  const normalized = String(name);
  for (const pattern of ["10T", "x10", "5T", "x5", "4T", "3T"]) {
    if (normalized.includes(pattern)) {
      return pattern;
    }
  }
  return null;
}

function extractHoes(name) {
  if (!name) {
    return null;
  }
  return /plast/i.test(String(name)) ? "Plast" : "Kraft";
}

function isBunRow(name) {
  return /\bbun\s/i.test(String(name || ""));
}

function parseQuotedCsvLine(line) {
  const cells = [];
  let current = "";
  let inQuote = false;
  for (let index = 0; index < line.length; index += 1) {
    const character = line[index];
    if (character === '"') {
      if (inQuote && line[index + 1] === '"') {
        current += '"';
        index += 1;
      } else {
        inQuote = !inQuote;
      }
    } else if (character === ";" && !inQuote) {
      cells.push(current);
      current = "";
    } else {
      current += character;
    }
  }
  if (current !== "" || cells.length > 0) {
    cells.push(current);
  }
  while (cells.length > 0 && cells[cells.length - 1] === "") {
    cells.pop();
  }
  return cells;
}

function parseRawCsv(text) {
  const warnings = [];
  const rows = [];
  const lines = String(text || "").split(/\r?\n/);
  let rowIndex = 0;
  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith("==") || trimmed.startsWith('"Screen') || trimmed.startsWith('"       "')) {
      continue;
    }
    const cells = parseQuotedCsvLine(line);
    if (cells.length < 20) {
      continue;
    }
    rowIndex += 1;
    const name = String(cells[2] || "").trim();
    if (!isBunRow(name)) {
      continue;
    }
    const broncode = parseInteger(cells[19]);
    if (broncode == null) {
      warnings.push(`Rij ${rowIndex}: geen broncode, overgeslagen`);
      continue;
    }
    const amountRaw = String(cells[10] || "");
    rows.push({
      _row: rowIndex,
      klantcode: trimValue(cells[0]),
      naam: name,
      lengte: parseInteger(cells[6]),
      cr2: trimValue(cells[7]),
      cr3: trimValue(cells[8]),
      land: trimValue(cells[9]),
      aantal_text: amountRaw.substring(0, 12).trim(),
      som: parseInteger(amountRaw.substring(12).trim()) ?? 0,
      vertrek: normalizeDate(cells[14]),
      bestel: trimValue(cells[15]),
      broncode,
      tak: extractTak(name),
      hoes: extractHoes(name),
      bun: "Bun",
    });
  }
  if (!rows.length) {
    warnings.push('Geen Bun-rijen gevonden in ruwe data (filter: naam moet "Bun " bevatten)');
  }
  return { rows, warnings, format: "raw" };
}

function parseBradleyPaste(text) {
  const warnings = [];
  const lines = String(text || "").split(/\r?\n/).filter((line) => line.trim() !== "");
  if (lines.length < 2) {
    return { rows: [], warnings: ["Geen data rijen gevonden"], format: "bradley" };
  }
  const separator = lines[0].includes("\t") ? "\t" : ";";
  const headers = lines[0].split(separator).map((cell) => cell.trim());
  const headerIndexes = {};
  headers.forEach((header, index) => {
    headerIndexes[header.toLowerCase()] = index;
  });
  const missing = REQUIRED_HEADERS.filter((header) => headerIndexes[header.toLowerCase()] == null);
  if (missing.length) {
    warnings.push(`Ontbrekende kolommen: ${missing.join(", ")}. Verwachte volgorde: ${REQUIRED_HEADERS.join(" | ")}`);
    if (headers.length < 14) {
      return { rows: [], warnings, format: "bradley" };
    }
  }
  const getCell = (cells, name, fallbackIndex) => {
    const index = headerIndexes[name.toLowerCase()] ?? fallbackIndex;
    return index == null ? undefined : cells[index];
  };
  const rows = [];
  for (let index = 1; index < lines.length; index += 1) {
    const cells = lines[index].split(separator);
    if (cells.every((cell) => !String(cell || "").trim())) {
      continue;
    }
    const broncode = parseInteger(getCell(cells, "Broncode", 10));
    if (broncode == null) {
      warnings.push(`Rij ${index + 1}: ongeldige Broncode, overgeslagen`);
      continue;
    }
    rows.push({
      _row: index + 1,
      klantcode: trimValue(getCell(cells, "Klantcode", 0)),
      naam: trimValue(getCell(cells, "Naam", 1)),
      lengte: parseInteger(getCell(cells, "Lengte", 2)),
      cr2: trimValue(getCell(cells, "Cr2", 3)),
      cr3: trimValue(getCell(cells, "Cr3", 4)),
      land: trimValue(getCell(cells, "Land", 5)),
      aantal_text: trimValue(getCell(cells, "Aantal", 6)),
      som: parseInteger(getCell(cells, "Som", 7)) ?? 0,
      vertrek: normalizeDate(getCell(cells, "Vertrek", 8)),
      bestel: trimValue(getCell(cells, "Bestel", 9)),
      broncode,
      tak: trimValue(getCell(cells, "Tak", 11)),
      hoes: trimValue(getCell(cells, "Hoes", 12)),
      bun: trimValue(getCell(cells, "Bun", 13)),
    });
  }
  return { rows, warnings, format: "bradley" };
}

function parsePaste(text) {
  if (!String(text || "").trim()) {
    return { rows: [], warnings: ["Lege invoer"], format: null };
  }
  const firstLines = String(text).split(/\r?\n/).slice(0, 5).join("\n");
  const isRaw = /^={5,}/m.test(firstLines) || /"Screen\s+"/.test(firstLines);
  return isRaw ? parseRawCsv(text) : parseBradleyPaste(text);
}

function normalizeArticleEntry(entry) {
  return {
    broncode: parseInteger(entry?.broncode),
    omschrijving: String(entry?.omschrijving || "").trim(),
    variant_code: String(entry?.variant_code || "").trim(),
    broncode_inlezen: parseInteger(entry?.broncode_inlezen),
    afronden: parseInteger(entry?.afronden),
    zonder_tak: Boolean(entry?.zonder_tak),
    active: entry?.active !== false,
    updated_at: String(entry?.updated_at || new Date().toISOString()),
  };
}

// Article import (Excel / CSV): one row as read from the file (raw cell
// values) checked strictly -- a cell the form would read loosely ("nee" as
// true, "1.234" as 1234) is an error here, never a guess.
const ARTICLE_IMPORT_FIELD_LABELS = {
  omschrijving: "omschrijving",
  variant_code: "variant",
  broncode_inlezen: "inlezen",
  afronden: "afronden",
  zonder_tak: "zonder tak",
};

function importCellText(value) {
  if (value == null) return "";
  if (typeof value === "number") return Number.isFinite(value) ? String(value) : "";
  return String(value).replace(/\s+/g, " ").trim();
}

// A whole number from a cell: an Excel number, or digits only ("2751476",
// "2751476.0" / "2751476,0" as Excel sometimes writes them). null = empty.
function importWholeNumber(value) {
  if (typeof value === "number") return Number.isInteger(value) && value >= 0 ? value : NaN;
  const text = importCellText(value).replace(/\s/g, "");
  if (!text) return null;
  const match = text.match(/^(\d+)(?:[.,]0+)?$/);
  return match ? Number(match[1]) : NaN;
}

const IMPORT_YES = new Set(["ja", "j", "yes", "y", "1", "x", "true", "waar", "wahr"]);
const IMPORT_NO = new Set(["nee", "n", "no", "0", "false", "onwaar", "-"]);
function importYesNo(value) {
  if (typeof value === "boolean") return value;
  const text = importCellText(value).toLowerCase();
  if (!text) return null;
  if (IMPORT_YES.has(text)) return true;
  if (IMPORT_NO.has(text)) return false;
  return undefined;
}

export function checkArticleImportRows(rows, articles) {
  const byBroncode = new Map((articles || []).map((article) => [article.broncode, article]));
  const seen = new Map();
  const checked = [];
  for (const raw of rows || []) {
    const errors = [];
    const broncode = importWholeNumber(raw.broncode);
    const omschrijving = importCellText(raw.omschrijving);
    const variantCode = importCellText(raw.variant_code);
    const inlezen = importWholeNumber(raw.broncode_inlezen);
    const afronden = importWholeNumber(raw.afronden);
    const zonderTak = importYesNo(raw.zonder_tak);
    if (broncode == null) errors.push("no broncode");
    else if (Number.isNaN(broncode) || broncode <= 0) errors.push(`broncode "${importCellText(raw.broncode)}" is not a whole number`);
    if (!omschrijving) errors.push("no omschrijving");
    if (!variantCode) errors.push("no variant");
    else if (!/\d/.test(variantCode)) errors.push(`variant "${variantCode}" has no number (the takken, e.g. YBU3K)`);
    if (Number.isNaN(inlezen)) errors.push(`inlezen "${importCellText(raw.broncode_inlezen)}" is not a whole number`);
    if (Number.isNaN(afronden)) errors.push(`afronden "${importCellText(raw.afronden)}" is not a whole number`);
    if (zonderTak === undefined) errors.push(`zonder tak "${importCellText(raw.zonder_tak)}" -- use ja / nee`);
    if (Number.isInteger(broncode) && broncode > 0) {
      if (seen.has(broncode)) errors.push(`broncode ${broncode} is also on row ${seen.get(broncode)}`);
      else seen.set(broncode, raw.row_number);
    }
    const values = {
      broncode: Number.isInteger(broncode) ? broncode : null,
      omschrijving,
      variant_code: variantCode,
      broncode_inlezen: Number.isInteger(inlezen) ? inlezen : null,
      afronden: Number.isInteger(afronden) ? afronden : null,
      zonder_tak: typeof zonderTak === "boolean" ? zonderTak : null,
    };
    if (errors.length) {
      checked.push({ row_number: raw.row_number, status: "error", errors, values, changes: [] });
      continue;
    }
    const existing = byBroncode.get(broncode);
    if (!existing) {
      checked.push({ row_number: raw.row_number, status: "new", errors: [], values, changes: [] });
      continue;
    }
    // An empty optional cell keeps what the article has.
    const next = {
      omschrijving,
      variant_code: variantCode,
      broncode_inlezen: values.broncode_inlezen ?? existing.broncode_inlezen ?? null,
      afronden: values.afronden ?? existing.afronden ?? null,
      zonder_tak: values.zonder_tak ?? Boolean(existing.zonder_tak),
    };
    const changes = Object.keys(next)
      .filter((field) => (next[field] ?? null) !== (existing[field] ?? null))
      .map((field) => ({ field, label: ARTICLE_IMPORT_FIELD_LABELS[field], from: existing[field] ?? null, to: next[field] ?? null }));
    const reactivate = existing.active === false;
    checked.push({
      row_number: raw.row_number,
      status: changes.length || reactivate ? "update" : "unchanged",
      reactivate,
      errors: [],
      values: { broncode, ...next },
      changes,
    });
  }
  const summary = { new: 0, update: 0, unchanged: 0, error: 0 };
  for (const row of checked) summary[row.status] += 1;
  return { rows: checked, summary };
}

function normalizeApeEntry(entry) {
  return {
    omschrijving: String(entry?.omschrijving || "").trim(),
    ape: parseInteger(entry?.ape) ?? 0,
    updated_at: String(entry?.updated_at || new Date().toISOString()),
  };
}

function normalizeRunEntry(entry) {
  return {
    id: parseInteger(entry?.id) ?? 0,
    created_at: String(entry?.created_at || new Date().toISOString()),
    user: String(entry?.user || ""),
    row_count: parseInteger(entry?.row_count) ?? 0,
    total_som: parseInteger(entry?.total_som) ?? 0,
    status: String(entry?.status || "ok"),
    vertrek_datum: String(entry?.vertrek_datum || ""),
    label: entry?.label == null ? "" : String(entry.label),
    warnings: Array.isArray(entry?.warnings) ? entry.warnings : [],
    result: entry?.result && typeof entry.result === "object" ? entry.result : null,
    // The parsed dump rows, so the run can be checked and run again after a
    // fix (kept on the newest runs only, see RUN_ROWS_KEPT).
    input_rows: Array.isArray(entry?.input_rows) ? entry.input_rows : null,
    rerun_at: entry?.rerun_at ? String(entry.rerun_at) : "",
  };
}

const RUN_ROWS_KEPT = 30;

// ---- APE lookup and the check table ----------------------------------------
// An APE belongs to a print-list name (the dump's Naam). Looked up exactly
// first, then ignoring spaces and upper/lower case, then by the name of the
// article with the same broncode (Artikel-beheer).
function apeKey(name) {
  return String(name || "").toLowerCase().replace(/\s+/g, "");
}

function buildApeLookup(apeEntries) {
  const exact = new Map();
  const loose = new Map();
  for (const entry of apeEntries || []) {
    if (!entry?.omschrijving || !(entry.ape > 0)) continue;
    exact.set(entry.omschrijving, entry.ape);
    if (!loose.has(apeKey(entry.omschrijving))) loose.set(apeKey(entry.omschrijving), entry.ape);
  }
  return (name, article) => {
    for (const candidate of [name, article?.omschrijving]) {
      if (!candidate) continue;
      if (exact.has(candidate)) return exact.get(candidate);
      const looseValue = loose.get(apeKey(candidate));
      if (looseValue != null) return looseValue;
    }
    return null;
  };
}

function editDistance(left, right, limit) {
  if (Math.abs(left.length - right.length) > limit) return limit + 1;
  let previous = Array.from({ length: right.length + 1 }, (_, index) => index);
  for (let i = 1; i <= left.length; i += 1) {
    const current = [i];
    let rowMin = i;
    for (let j = 1; j <= right.length; j += 1) {
      current[j] = Math.min(previous[j] + 1, current[j - 1] + 1, previous[j - 1] + (left[i - 1] === right[j - 1] ? 0 : 1));
      rowMin = Math.min(rowMin, current[j]);
    }
    if (rowMin > limit) return limit + 1;
    previous = current;
  }
  return previous[right.length];
}

// The variant from the name: 5T + kraft -> YBU5K, 10T + plast -> YB10P.
function variantFromName(name) {
  const tak = extractTak(name);
  const digits = String(tak || "").match(/(\d+)/)?.[1];
  if (!digits) return "";
  const hoesLetter = extractHoes(name) === "Plast" ? "P" : "K";
  return digits === "10" ? `YB10${hoesLetter}` : `YBU${digits}${hoesLetter}`;
}

function commonPrefixLength(left, right) {
  let index = 0;
  while (index < left.length && index < right.length && left[index] === right[index]) index += 1;
  return index;
}

// The existing article most like this name: the same plast/kraft and stems
// first, then the longest shared start of the name ("bun rose. l/it ...").
function closestArticle(name, articles) {
  const lower = String(name || "").toLowerCase();
  const tak = extractTak(name);
  const hoes = extractHoes(name);
  let best = null;
  let bestScore = -1;
  for (const article of articles) {
    if (!article.active || !article.omschrijving) continue;
    const prefix = commonPrefixLength(lower, article.omschrijving.toLowerCase());
    if (prefix < 6) continue;
    const score = prefix + (extractTak(article.omschrijving) === tak ? 100 : 0) + (extractHoes(article.omschrijving) === hoes ? 200 : 0);
    if (score > bestScore) {
      best = article;
      bestScore = score;
    }
  }
  return best;
}

function mostCommonApe(name, apeEntries) {
  const tak = extractTak(name);
  const hoes = extractHoes(name);
  const counts = new Map();
  for (const entry of apeEntries) {
    if (!(entry.ape > 0) || extractTak(entry.omschrijving) !== tak || extractHoes(entry.omschrijving) !== hoes) continue;
    counts.set(entry.ape, (counts.get(entry.ape) || 0) + 1);
  }
  let best = null;
  for (const [ape, count] of counts.entries()) {
    if (best == null || count > counts.get(best)) best = ape;
  }
  return best;
}

// One row per article (broncode + name) in the dump: what is fine, what is
// missing, and a suggestion for each fix. Nothing is saved.
export function checkImportRows(rows, state, parseWarnings = []) {
  const articlesByBroncode = new Map(state.articles.map((article) => [article.broncode, article]));
  const apeFor = buildApeLookup(state.ape);
  const groups = new Map();
  for (const row of rows) {
    const key = `${row.broncode}|${row.naam}`;
    const current = groups.get(key) || { broncode: row.broncode, naam: row.naam, hoes: row.hoes, tak: row.tak, lines: 0, bunches: 0 };
    current.lines += 1;
    current.bunches += row.som || 0;
    groups.set(key, current);
  }
  const checked = [];
  for (const group of groups.values()) {
    const article = articlesByBroncode.get(group.broncode) || null;
    const problems = [];
    let articleSuggestion = null;
    if (!article) {
      problems.push("new_article");
      const near = closestArticle(group.naam, state.articles);
      articleSuggestion = {
        broncode: group.broncode,
        omschrijving: group.naam,
        variant_code: variantFromName(group.naam) || near?.variant_code || "",
        broncode_inlezen: near ? (near.broncode_inlezen === near.broncode ? group.broncode : near.broncode_inlezen) : group.broncode,
        afronden: near?.afronden ?? null,
        zonder_tak: Boolean(near?.zonder_tak),
        like: near ? `${near.broncode} ${near.omschrijving}` : "",
      };
    } else if (!article.active) {
      problems.push("inactive_article");
    }
    const ape = apeFor(group.naam, article);
    let apeSuggestion = null;
    if (ape == null) {
      problems.push("missing_ape");
      const key = apeKey(group.naam);
      let nearEntry = null;
      let nearDistance = 3;
      for (const entry of state.ape) {
        const distance = editDistance(key, apeKey(entry.omschrijving), 2);
        if (distance < nearDistance) {
          nearEntry = entry;
          nearDistance = distance;
        }
      }
      const like = closestArticle(group.naam, state.articles.filter((item) => item.broncode !== group.broncode));
      const likeApe = like ? apeFor(like.omschrijving, like) : null;
      // A near name still used by an article is kept (that article needs
      // it): its value is only suggested, never renamed.
      const nearInUse = nearEntry ? apeNameInUse(state.articles, nearEntry.omschrijving) : false;
      apeSuggestion = {
        omschrijving: group.naam,
        ape: nearEntry?.ape ?? likeApe ?? mostCommonApe(group.naam, state.ape),
        rename_from: nearEntry && !nearInUse ? nearEntry.omschrijving : "",
        why: nearEntry
          ? (nearInUse ? `as the APE of "${nearEntry.omschrijving}" (another article, kept)` : `an APE "${nearEntry.omschrijving}" differs only a little -- probably mistyped`)
          : likeApe ? `as ${like.omschrijving}` : "most used for this hoes and stems",
      };
    }
    checked.push({
      broncode: group.broncode,
      naam: group.naam,
      hoes: group.hoes,
      tak: group.tak,
      lines: group.lines,
      bunches: group.bunches,
      article: article ? { omschrijving: article.omschrijving, variant_code: article.variant_code, broncode_inlezen: article.broncode_inlezen, active: article.active } : null,
      ape,
      problems,
      article_suggestion: articleSuggestion,
      ape_suggestion: apeSuggestion,
    });
  }
  checked.sort((left, right) => (right.problems.length > 0) - (left.problems.length > 0) || left.naam.localeCompare(right.naam));
  return {
    rows: checked,
    skipped: parseWarnings,
    summary: {
      input_rows: rows.length,
      articles: checked.length,
      ok: checked.filter((row) => !row.problems.length).length,
      new_article: checked.filter((row) => row.problems.includes("new_article")).length,
      inactive_article: checked.filter((row) => row.problems.includes("inactive_article")).length,
      missing_ape: checked.filter((row) => row.problems.includes("missing_ape")).length,
      skipped: parseWarnings.length,
    },
  };
}

// The table's fixes put into the masters (in memory; the caller saves).
// Articles: added, or reactivated; an existing article is only changed by a
// reactivation. APE: set under the dump name; "rename_from" takes the old,
// mistyped name away only when nothing else already uses the new name.
function applyFixes(state, fixes, now) {
  const result = { articles_added: 0, articles_reactivated: 0, ape_set: 0, ape_renamed: 0 };
  for (const raw of Array.isArray(fixes?.articles) ? fixes.articles : []) {
    const normalized = normalizeArticleEntry({ ...raw, active: true, updated_at: now });
    if (normalized.broncode == null || !normalized.omschrijving || !normalized.variant_code) {
      throw new Error(`Article ${raw?.broncode ?? "?"}: broncode, description and variant are needed -- nothing was saved`);
    }
    const existing = state.articles.find((entry) => entry.broncode === normalized.broncode);
    if (existing) continue;
    state.articles.push(normalized);
    result.articles_added += 1;
  }
  for (const broncode of Array.isArray(fixes?.reactivate) ? fixes.reactivate : []) {
    const article = state.articles.find((entry) => entry.broncode === parseInteger(broncode));
    if (article && !article.active) {
      article.active = true;
      article.updated_at = now;
      result.articles_reactivated += 1;
    }
  }
  for (const raw of Array.isArray(fixes?.ape) ? fixes.ape : []) {
    const normalized = normalizeApeEntry({ ...raw, updated_at: now });
    if (!normalized.omschrijving || normalized.ape <= 0) {
      throw new Error(`APE for "${raw?.omschrijving || "?"}" must be a number above 0 -- nothing was saved`);
    }
    const index = state.ape.findIndex((entry) => entry.omschrijving === normalized.omschrijving);
    const renameFrom = String(raw?.rename_from || "").trim();
    const oldIndex = renameFrom && renameFrom !== normalized.omschrijving && !apeNameInUse(state.articles, renameFrom)
      ? state.ape.findIndex((entry) => entry.omschrijving === renameFrom)
      : -1;
    if (index >= 0) {
      state.ape[index] = normalized;
    } else if (oldIndex >= 0) {
      state.ape[oldIndex] = normalized;
      result.ape_renamed += 1;
    } else {
      state.ape.push(normalized);
    }
    result.ape_set += 1;
  }
  return result;
}

function apeNameInUse(articles, name) {
  const key = apeKey(name);
  return articles.some((article) => article.omschrijving === name || apeKey(article.omschrijving) === key);
}

function runRowsForStorage(rows) {
  return rows.map(({ article, ...row }) => row);
}

function csvCell(value) {
  if (value == null) {
    return "";
  }
  const stringValue = String(value);
  if (/[",;\n\r]/.test(stringValue)) {
    return `"${stringValue.replace(/"/g, '""')}"`;
  }
  return stringValue;
}

function formatDateNL(isoDate) {
  const match = String(isoDate || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
  return match ? `${match[3]}-${match[2]}-${match[1]}` : String(isoDate || "");
}

function formatDateForFilename(isoDate) {
  const match = String(isoDate || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
  return match ? `${match[1]}-${match[2]}-${match[3]}` : String(isoDate || "").replace(/[^0-9A-Za-z-]+/g, "-");
}

function formatAmount(value) {
  if (value == null) {
    return "";
  }
  return Math.abs(value - Math.round(value)) < 0.001 ? String(Math.round(value)) : Number(value).toFixed(1);
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (character) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  }[character]));
}

function safeFilenamePart(value, fallback = "file") {
  const cleaned = String(value || "")
    .trim()
    .replace(/[\\/:*?"<>|]+/g, "-")
    .replace(/\s+/g, " ")
    .replace(/-+/g, "-")
    .trim();
  return cleaned || fallback;
}

function bunchesRunDate(run) {
  return run?.result?.vertrekDatum || run?.vertrek_datum || "";
}

function bunchesFilePrefix(run) {
  return safeFilenamePart(formatDateForFilename(bunchesRunDate(run)), "no-date");
}

function generateInlezenCsv(inlezen) {
  const sorted = [...inlezen].sort((left, right) => {
    const leftVariant = String(left.variant || "");
    const rightVariant = String(right.variant || "");
    if (leftVariant !== rightVariant) {
      return leftVariant.localeCompare(rightVariant);
    }
    return (left.broncode_inlezen || 0) - (right.broncode_inlezen || 0);
  });
  return `${sorted.map((row) => [`${row.variant} `, row.total, row.broncode_inlezen, 0, 0, 0, 0].join(";")).join("\r\n")}\r\n`;
}

function generateUniFile(sheetName, lines, dateString) {
  const rows = [
    "UNI_VERSION:3.6.34",
    `UNI_CUST_ID:${sheetName}`,
    `UNI_DATE:${formatDateNL(dateString) || "DATUM VERTREK"}`,
    "UNI_FTERM:;",
    "UNI_STANDING:J",
    "UNI_HEADER:",
    ["int_item_number", "group", "description", "remark", "amount"].join(";"),
  ];
  for (const line of lines) {
    rows.push([
      line.broncode,
      line.broncode_inlezen ?? "",
      String(line.naam || "").trim(),
      "",
      line.total_stems,
    ].join(";"));
  }
  return `${rows.join("\n")}\n`;
}

function generatePrintlijstHtml(title, items, dateString, options = {}) {
  const displayDate = formatDateNL(dateString) || dateString || "";
  const autoPrint = options?.autoPrint === true;
  const rows = items.map((item) => `
    <tr>
      <td class="check"><input type="checkbox"></td>
      <td>${escapeHtml(item.naam)}</td>
      <td class="num">${escapeHtml(item.tak || "")}</td>
      <td class="num">${item.lengte ?? ""}</td>
      <td class="num">${item.aantal_eenheden != null ? formatAmount(item.aantal_eenheden) : "?"}</td>
      <td class="num">${item.ape || "?"}</td>
      <td class="num">${item.totaal_bossen ?? ""}</td>
    </tr>
  `).join("");
  return `<!doctype html>
<html lang="nl">
<head>
  <meta charset="utf-8">
  <title>${escapeHtml(title)}</title>
  <style>
    body { font-family: Arial, sans-serif; font-size: 11pt; margin: 20px; color: #132238; }
    h1 { font-size: 14pt; margin: 0 0 10px; }
    .meta { color: #5c708a; font-size: 10pt; margin-bottom: 16px; }
    table { width: 100%; border-collapse: collapse; }
    th, td { border: 1px solid #9cb0c7; padding: 6px 8px; text-align: left; }
    th { background: #eef4fb; }
    .num { text-align: right; }
    .check { width: 34px; text-align: center; }
    .check input { width: 18px; height: 18px; }
    @media print {
      body { margin: 10mm; }
    }
  </style>
</head>
<body>
  <h1>${escapeHtml(title)}</h1>
  <div class="meta">${escapeHtml(displayDate)} - ${items.length} regels</div>
  <table>
    <thead>
      <tr>
        <th class="check">OK</th>
        <th>Naam</th>
        <th class="num">Tak</th>
        <th class="num">Lengte</th>
        <th class="num">Aantal</th>
        <th class="num">APE</th>
        <th class="num">Totaal bossen</th>
      </tr>
    </thead>
    <tbody>${rows}</tbody>
  </table>
  ${autoPrint ? `<script>
    window.addEventListener("load", () => {
      setTimeout(() => {
        window.focus();
        window.print();
      }, 150);
    }, { once: true });
  </script>` : ""}
</body>
</html>`;
}

function pdfEscape(value) {
  return String(value ?? "")
    .replace(/\\/g, "\\\\")
    .replace(/\(/g, "\\(")
    .replace(/\)/g, "\\)");
}

function buildSimplePdf(title, items, dateString) {
  const displayDate = formatDateNL(dateString) || dateString || "";
  const lines = [
    title,
    `${displayDate} - ${items.length} regels`,
    "",
    "OK  Naam                             Tak  Lengte  Aantal  APE  Totaal",
    "--------------------------------------------------------------------",
    ...items.map((item) => {
      const columns = [
        "[ ]",
        String(item.naam || "").slice(0, 30).padEnd(30, " "),
        String(item.tak || "").slice(0, 4).padEnd(4, " "),
        String(item.lengte ?? "").padStart(6, " "),
        String(item.aantal_eenheden != null ? formatAmount(item.aantal_eenheden) : "?").padStart(6, " "),
        String(item.ape || "?").padStart(4, " "),
        String(item.totaal_bossen ?? "").padStart(6, " "),
      ];
      return columns.join(" ");
    }),
  ];

  const pageLineLimit = 46;
  const pageChunks = [];
  for (let index = 0; index < lines.length; index += pageLineLimit) {
    pageChunks.push(lines.slice(index, index + pageLineLimit));
  }

  const objects = [];
  const addObject = (content) => {
    objects.push(content);
    return objects.length;
  };

  const fontId = addObject("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
  const pageIds = [];

  for (const pageLines of pageChunks) {
    const contentLines = ["BT", "/F1 11 Tf", "50 800 Td", "14 TL"];
    pageLines.forEach((line, index) => {
      if (index === 0) {
        contentLines.push(`(${pdfEscape(line)}) Tj`);
      } else {
        contentLines.push(`0 -14 Td (${pdfEscape(line)}) Tj`);
      }
    });
    contentLines.push("ET");
    const contentStream = contentLines.join("\n");
    const contentId = addObject(`<< /Length ${Buffer.byteLength(contentStream, "utf8")} >>\nstream\n${contentStream}\nendstream`);
    const pageId = addObject(`<< /Type /Page /Parent PAGES_ID /MediaBox [0 0 595 842] /Resources << /Font << /F1 ${fontId} 0 R >> >> /Contents ${contentId} 0 R >>`);
    pageIds.push(pageId);
  }

  const pagesId = addObject(`<< /Type /Pages /Count ${pageIds.length} /Kids [${pageIds.map((id) => `${id} 0 R`).join(" ")}] >>`);
  const catalogId = addObject(`<< /Type /Catalog /Pages ${pagesId} 0 R >>`);

  pageIds.forEach((pageId) => {
    objects[pageId - 1] = objects[pageId - 1].replace("PAGES_ID", `${pagesId} 0 R`);
  });

  let pdf = "%PDF-1.4\n";
  const offsets = [0];
  for (let index = 0; index < objects.length; index += 1) {
    offsets.push(Buffer.byteLength(pdf, "utf8"));
    pdf += `${index + 1} 0 obj\n${objects[index]}\nendobj\n`;
  }
  const xrefOffset = Buffer.byteLength(pdf, "utf8");
  pdf += `xref\n0 ${objects.length + 1}\n`;
  pdf += "0000000000 65535 f \n";
  for (let index = 1; index < offsets.length; index += 1) {
    pdf += `${String(offsets[index]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`;
  return Buffer.from(pdf, "utf8");
}

function processData(rows, state) {
  const warnings = [];
  const articlesByBroncode = new Map(state.articles.filter((article) => article.active).map((article) => [article.broncode, article]));
  const apeFor = buildApeLookup(state.ape);
  const enriched = [];
  const missingArticles = new Set();
  for (const row of rows) {
    const article = articlesByBroncode.get(row.broncode);
    if (!article) {
      missingArticles.add(row.broncode);
      continue;
    }
    enriched.push({ ...row, article });
  }
  if (missingArticles.size) {
    warnings.push({
      type: "missing_article",
      message: `${missingArticles.size} onbekende broncode(s) - voeg toe in Artikel-beheer`,
      details: [...missingArticles].sort((left, right) => left - right),
    });
  }

  const somPerBroncode = new Map();
  for (const row of enriched) {
    somPerBroncode.set(row.broncode, (somPerBroncode.get(row.broncode) || 0) + (row.som || 0));
  }

  const inlezenGroups = new Map();
  for (const [broncode, totalSom] of somPerBroncode.entries()) {
    const article = articlesByBroncode.get(broncode);
    if (!article) {
      continue;
    }
    const match = String(article.variant_code || "").match(/(\d+)/);
    const takInt = match ? parseInteger(match[1]) || 0 : 0;
    const multiplier = article.zonder_tak ? 1 : takInt;
    let totalStems = totalSom * multiplier;
    if (article.afronden) {
      totalStems = Math.ceil(totalStems / article.afronden) * article.afronden;
    }
    const key = `Y${article.variant_code}|${article.broncode_inlezen ?? ""}`;
    inlezenGroups.set(key, (inlezenGroups.get(key) || 0) + totalStems);
  }

  const inlezen = [...inlezenGroups.entries()].map(([key, total]) => {
    const [variant, broncodeInlezen] = key.split("|");
    return {
      variant,
      total,
      broncode_inlezen: broncodeInlezen ? parseInteger(broncodeInlezen) : null,
    };
  }).filter((row) => row.total > 0);

  const missingApe = new Set();
  function buildPrintlijst(hoesFilter) {
    const groups = new Map();
    for (const row of enriched) {
      if (row.hoes !== hoesFilter) {
        continue;
      }
      const name = String(row.naam || "").trim();
      if (!name) {
        continue;
      }
      const current = groups.get(name) || { totaal_bossen: 0, lengte: null, article: row.article };
      current.totaal_bossen += row.som || 0;
      if (current.lengte == null && row.lengte != null) {
        current.lengte = row.lengte;
      }
      groups.set(name, current);
    }
    const result = [];
    for (const [name, current] of groups.entries()) {
      if (current.totaal_bossen <= 0) {
        continue;
      }
      const ape = apeFor(name, current.article);
      if (ape == null) {
        missingApe.add(name);
      }
      result.push({
        naam: name,
        tak: extractTak(name),
        lengte: current.lengte,
        aantal_eenheden: ape ? current.totaal_bossen / ape : null,
        ape: ape || 0,
        totaal_bossen: current.totaal_bossen,
      });
    }
    return result.sort((left, right) => left.naam.localeCompare(right.naam));
  }

  const printlijst_plast = buildPrintlijst("Plast");
  const printlijst_kraft = buildPrintlijst("Kraft");
  if (missingApe.size) {
    warnings.push({
      type: "missing_ape",
      message: `${missingApe.size} artikel(en) zonder APE - voeg toe in APE-beheer`,
      details: [...missingApe].sort((left, right) => left.localeCompare(right)),
    });
  }

  const yybuGroups = new Map();
  for (const row of enriched) {
    if (!row.hoes || !row.tak) {
      continue;
    }
    const sheet = YYBU_SHEETS[`${row.hoes}|${row.tak}`];
    if (!sheet) {
      continue;
    }
    if (!yybuGroups.has(sheet)) {
      yybuGroups.set(sheet, new Map());
    }
    const byBroncode = yybuGroups.get(sheet);
    const current = byBroncode.get(row.broncode) || {
      naam: row.naam,
      broncode_inlezen: row.article.broncode_inlezen,
      total_som: 0,
      total_stems: 0,
    };
    const takInt = parseInteger(String(row.tak).match(/(\d+)/)?.[1]) || 0;
    const multiplier = row.article.zonder_tak ? 1 : takInt;
    current.total_som += row.som || 0;
    current.total_stems += (row.som || 0) * multiplier;
    byBroncode.set(row.broncode, current);
  }

  const yybu_files = {};
  for (const [sheet, byBroncode] of yybuGroups.entries()) {
    yybu_files[sheet] = [...byBroncode.entries()].map(([broncode, item]) => ({
      broncode,
      broncode_inlezen: item.broncode_inlezen,
      naam: item.naam,
      total_som: item.total_som,
      total_stems: item.total_stems,
    }));
  }

  const takOrder = ["3T", "4T", "5T", "10T"];
  const plastTaks = [...new Set(printlijst_plast.map((item) => item.tak).filter(Boolean))].sort((left, right) => takOrder.indexOf(left) - takOrder.indexOf(right));
  const kraftTaks = [...new Set(printlijst_kraft.map((item) => item.tak).filter(Boolean))].sort((left, right) => takOrder.indexOf(left) - takOrder.indexOf(right));

  return {
    summary: {
      input_rows: rows.length,
      enriched_rows: enriched.length,
      total_som: rows.reduce((sum, row) => sum + (row.som || 0), 0),
      inlezen_count: inlezen.length,
      inlezen_total_stems: inlezen.reduce((sum, row) => sum + (row.total || 0), 0),
      printlijst_plast_count: printlijst_plast.length,
      printlijst_kraft_count: printlijst_kraft.length,
      yybu_sheet_count: Object.keys(yybu_files).length,
    },
    inlezen,
    printlijst_plast,
    printlijst_kraft,
    yybu_files,
    warnings,
    availableTaks: {
      Plast: takOrder.filter((tak) => plastTaks.includes(tak)),
      Kraft: takOrder.filter((tak) => kraftTaks.includes(tak)),
    },
  };
}

export function createBunchesService({ statePath, seedDir, readJsonFile = null, writeJsonFile = null }) {
  // The app's guarded file helpers when given (index.js): a save goes to a
  // new file first and is then put in place, the old one kept as .prev, and
  // nothing is written over a state file that could not be read.
  async function readJson(filePath, fallback) {
    if (readJsonFile) return readJsonFile(filePath, fallback);
    try {
      return JSON.parse(await fs.readFile(filePath, "utf8"));
    } catch {
      return fallback;
    }
  }

  async function writeJson(filePath, payload) {
    if (writeJsonFile) return writeJsonFile(filePath, payload);
    await fs.mkdir(path.dirname(filePath), { recursive: true });
    await fs.writeFile(filePath, JSON.stringify(payload, null, 2), "utf8");
  }

  async function readSeedFile(fileName) {
    const filePath = path.join(seedDir, fileName);
    if (!existsSync(filePath)) {
      return [];
    }
    return readJson(filePath, []);
  }

  async function createSeededState() {
    const rawArticles = await readSeedFile("articles.json");
    const rawApe = await readSeedFile("ape.json");
    const articleMap = new Map();
    for (const entry of rawArticles) {
      const normalized = normalizeArticleEntry(entry);
      if (normalized.broncode == null || !normalized.variant_code) {
        continue;
      }
      articleMap.set(normalized.broncode, normalized);
    }
    const apeMap = new Map();
    for (const entry of rawApe) {
      const normalized = normalizeApeEntry(entry);
      if (!normalized.omschrijving) {
        continue;
      }
      apeMap.set(normalized.omschrijving, normalized);
    }
    return {
      articles: [...articleMap.values()].sort((left, right) => left.omschrijving.localeCompare(right.omschrijving)),
      ape: [...apeMap.values()].sort((left, right) => left.omschrijving.localeCompare(right.omschrijving)),
      runs: [],
      next_run_id: 1,
      seeded_at: new Date().toISOString(),
    };
  }

  async function readState() {
    const payload = await readJson(statePath, null);
    if (!payload) {
      const seeded = await createSeededState();
      await writeJson(statePath, seeded);
      return seeded;
    }
    return {
      articles: Array.isArray(payload.articles) ? payload.articles.map(normalizeArticleEntry).filter((entry) => entry.broncode != null && entry.omschrijving && entry.variant_code) : [],
      ape: Array.isArray(payload.ape) ? payload.ape.map(normalizeApeEntry).filter((entry) => entry.omschrijving) : [],
      runs: Array.isArray(payload.runs) ? payload.runs.map(normalizeRunEntry).filter((entry) => entry.id > 0) : [],
      next_run_id: parseInteger(payload.next_run_id) ?? 1,
      seeded_at: String(payload.seeded_at || ""),
    };
  }

  async function writeState(state) {
    await writeJson(statePath, {
      articles: state.articles,
      ape: state.ape,
      runs: state.runs,
      next_run_id: state.next_run_id,
      seeded_at: state.seeded_at,
    });
  }

  function summarizeRun(run) {
    return {
      id: run.id,
      created_at: run.created_at,
      user: run.user,
      row_count: run.row_count,
      total_som: run.total_som,
      status: run.status,
      vertrek_datum: run.vertrek_datum,
      label: run.label,
      warnings: run.warnings,
      result: run.result,
      can_recheck: Array.isArray(run.input_rows) && run.input_rows.length > 0,
      rerun_at: run.rerun_at,
    };
  }

  // The masters may only grow from a check-table approve.
  function guardCounts(before, state) {
    if (state.articles.length < before.articles || state.ape.length < before.ape || state.runs.length < before.runs) {
      throw new Error("Stopped: this would remove articles, APE or runs -- nothing was saved");
    }
  }

  function pruneRunRows(state) {
    const newest = [...state.runs].sort((left, right) => right.id - left.id).slice(0, RUN_ROWS_KEPT).map((run) => run.id);
    for (const run of state.runs) {
      if (run.input_rows && !newest.includes(run.id)) run.input_rows = null;
    }
  }

  function buildRunResult(parsedRows, parseWarnings, state, vertrekDatum) {
    const result = processData(parsedRows, state);
    const warnings = [
      ...parseWarnings.map((message) => ({ type: "parse", message })),
      ...result.warnings,
    ];
    return {
      warnings,
      total_som: result.summary.total_som,
      result: { ...result, warnings, vertrekDatum, generatedAt: new Date().toISOString() },
    };
  }

  // The check table for a pasted dump (nothing saved).
  async function checkImport({ pasteText }) {
    const state = await readState();
    const parsed = parsePaste(pasteText);
    if (!parsed.rows.length) {
      throw new Error(parsed.warnings.join("; ") || "Geen bruikbare rijen gevonden");
    }
    return checkImportRows(parsed.rows, state, parsed.warnings);
  }

  // The check table for a saved run, from its kept dump rows.
  async function checkRun(runId) {
    const state = await readState();
    const run = state.runs.find((entry) => entry.id === runId);
    if (!run) throw new Error("Run not found");
    if (!run.input_rows?.length) throw new Error("This run has no dump rows kept (made before the check table, or one of the older runs) -- paste the dump again in Import.");
    return checkImportRows(run.input_rows, state);
  }

  // The fixes saved, then the same run calculated again with its kept rows:
  // the same id, label and date; the downloads follow.
  async function rerunImport(runId, fixes) {
    const state = await readState();
    const before = { articles: state.articles.length, ape: state.ape.length, runs: state.runs.length };
    const run = state.runs.find((entry) => entry.id === runId);
    if (!run) throw new Error("Run not found");
    if (!run.input_rows?.length) throw new Error("This run has no dump rows kept -- paste the dump again in Import.");
    const now = new Date().toISOString();
    const applied = applyFixes(state, fixes, now);
    const vertrekDatum = run.vertrek_datum || run.result?.vertrekDatum || now.slice(0, 10);
    const built = buildRunResult(run.input_rows, [], state, vertrekDatum);
    run.warnings = built.warnings;
    run.status = built.warnings.length ? "warnings" : "ok";
    run.total_som = built.total_som;
    run.result = built.result;
    run.rerun_at = now;
    guardCounts(before, state);
    await writeState(state);
    return { run: summarizeRun(run), applied };
  }

  async function getAppState() {
    const state = await readState();
    return {
      counts: {
        articles: state.articles.filter((entry) => entry.active).length,
        ape: state.ape.length,
        runs: state.runs.length,
      },
      articles: state.articles.sort((left, right) => left.omschrijving.localeCompare(right.omschrijving)),
      ape: state.ape.sort((left, right) => left.omschrijving.localeCompare(right.omschrijving)),
      runs: [...state.runs]
        .sort((left, right) => right.id - left.id)
        .slice(0, 100)
        .map(summarizeRun),
    };
  }

  async function processImport({ pasteText, vertrekDatum, label, user, fixes = null }) {
    const state = await readState();
    const before = { articles: state.articles.length, ape: state.ape.length, runs: state.runs.length };
    const parsed = parsePaste(pasteText);
    if (!parsed.rows.length) {
      throw new Error(parsed.warnings.join("; ") || "Geen bruikbare rijen gevonden");
    }
    const now = new Date().toISOString();
    // The check table's fixes first, in the same save as the run.
    const applied = fixes ? applyFixes(state, fixes, now) : null;
    const normalizedDate = normalizeDate(vertrekDatum) || now.slice(0, 10);
    const built = buildRunResult(parsed.rows, parsed.warnings, state, normalizedDate);
    const run = normalizeRunEntry({
      id: state.next_run_id,
      created_at: now,
      user,
      row_count: parsed.rows.length,
      total_som: built.total_som,
      status: built.warnings.length ? "warnings" : "ok",
      vertrek_datum: normalizedDate,
      label: String(label || "").trim(),
      warnings: built.warnings,
      result: built.result,
      input_rows: runRowsForStorage(parsed.rows),
    });
    state.next_run_id += 1;
    state.runs.unshift(run);
    pruneRunRows(state);
    guardCounts(before, state);
    await writeState(state);
    return { ...summarizeRun(run), applied };
  }

  async function updateRunDate(runId, vertrekDatum) {
    const state = await readState();
    const run = state.runs.find((entry) => entry.id === runId);
    if (!run) {
      throw new Error("Run not found");
    }
    const normalizedDate = normalizeDate(vertrekDatum);
    if (!normalizedDate) {
      throw new Error("Date is required");
    }
    run.vertrek_datum = normalizedDate;
    if (run.result) {
      run.result.vertrekDatum = normalizedDate;
    }
    await writeState(state);
    return summarizeRun(run);
  }

  async function updateRunLabel(runId, label) {
    const state = await readState();
    const run = state.runs.find((entry) => entry.id === runId);
    if (!run) {
      throw new Error("Run not found");
    }
    run.label = String(label || "").trim();
    await writeState(state);
    return summarizeRun(run);
  }

  async function deleteRun(runId) {
    const state = await readState();
    const nextRuns = state.runs.filter((entry) => entry.id !== runId);
    if (nextRuns.length === state.runs.length) {
      throw new Error("Run not found");
    }
    state.runs = nextRuns;
    await writeState(state);
  }

  async function upsertArticle(article) {
    const state = await readState();
    const normalized = normalizeArticleEntry(article);
    if (normalized.broncode == null || !normalized.omschrijving || !normalized.variant_code) {
      throw new Error("Broncode, omschrijving, and variant are required");
    }
    normalized.active = true;
    normalized.updated_at = new Date().toISOString();
    const index = state.articles.findIndex((entry) => entry.broncode === normalized.broncode);
    if (index >= 0) {
      state.articles[index] = { ...state.articles[index], ...normalized };
    } else {
      state.articles.push(normalized);
    }
    await writeState(state);
    return normalized;
  }

  async function previewArticleImport(rows) {
    const state = await readState();
    return checkArticleImportRows(rows, state.articles);
  }

  // The checked rows in one read-modify-write: new articles added, existing
  // ones only when asked; nothing removed, APE and runs untouched.
  async function applyArticleImport(rows, { updateExisting = false } = {}) {
    const state = await readState();
    const before = { articles: state.articles.length, ape: state.ape.length, runs: state.runs.length };
    const checked = checkArticleImportRows(rows, state.articles);
    const now = new Date().toISOString();
    let added = 0;
    let updated = 0;
    for (const row of checked.rows) {
      if (row.status === "new") {
        state.articles.push(normalizeArticleEntry({ ...row.values, zonder_tak: Boolean(row.values.zonder_tak), active: true, updated_at: now }));
        added += 1;
      } else if (row.status === "update" && updateExisting) {
        const index = state.articles.findIndex((entry) => entry.broncode === row.values.broncode);
        if (index < 0) continue;
        state.articles[index] = normalizeArticleEntry({ ...state.articles[index], ...row.values, active: true, updated_at: now });
        updated += 1;
      }
    }
    if (state.articles.length < before.articles || state.ape.length !== before.ape || state.runs.length !== before.runs) {
      throw new Error("Import stopped: it would remove articles, APE or runs -- nothing was saved");
    }
    if (added || updated) await writeState(state);
    return { added, updated, skipped_existing: updateExisting ? 0 : checked.summary.update, summary: checked.summary };
  }

  async function listArticles() {
    const state = await readState();
    return state.articles;
  }

  async function deactivateArticle(broncode) {
    const state = await readState();
    const article = state.articles.find((entry) => entry.broncode === broncode);
    if (!article) {
      throw new Error("Article not found");
    }
    article.active = false;
    article.updated_at = new Date().toISOString();
    await writeState(state);
  }

  async function bulkSetZonderTak(broncodes, value) {
    const state = await readState();
    const found = [];
    const missing = [];
    for (const broncode of broncodes) {
      const article = state.articles.find((entry) => entry.broncode === broncode);
      if (!article) {
        missing.push(broncode);
        continue;
      }
      article.zonder_tak = Boolean(value);
      article.updated_at = new Date().toISOString();
      found.push(broncode);
    }
    await writeState(state);
    return { updated: found.length, missing };
  }

  async function upsertApe(entry) {
    const state = await readState();
    const normalized = normalizeApeEntry(entry);
    if (!normalized.omschrijving || normalized.ape <= 0) {
      throw new Error("Omschrijving and APE are required");
    }
    normalized.updated_at = new Date().toISOString();
    const index = state.ape.findIndex((item) => item.omschrijving === normalized.omschrijving);
    if (index >= 0) {
      state.ape[index] = normalized;
    } else {
      state.ape.push(normalized);
    }
    await writeState(state);
    return normalized;
  }

  async function deleteApe(omschrijving) {
    const state = await readState();
    const nextApe = state.ape.filter((entry) => entry.omschrijving !== omschrijving);
    if (nextApe.length === state.ape.length) {
      throw new Error("APE entry not found");
    }
    state.ape = nextApe;
    await writeState(state);
  }

  async function findRun(runId) {
    const state = await readState();
    const run = state.runs.find((entry) => entry.id === runId);
    if (!run || !run.result) {
      return null;
    }
    return run;
  }

  async function downloadFile(runId, kind, sheet) {
    const run = await findRun(runId);
    if (!run) {
      throw new Error("Run not found");
    }
    const prefix = bunchesFilePrefix(run);
    if (kind === "inlezen") {
      return {
        contentType: "text/csv; charset=utf-8",
        filename: `${prefix} Inlezen.csv`,
        body: generateInlezenCsv(run.result.inlezen || []),
      };
    }
    if (kind === "yybu") {
      const sheetLines = run.result.yybu_files?.[sheet];
      if (!sheetLines) {
        throw new Error("YYBU sheet not found");
      }
      return {
        contentType: "text/csv; charset=utf-8",
        filename: `${prefix} ${safeFilenamePart(sheet, "YYBU")}.csv`,
        body: generateUniFile(sheet, sheetLines, run.result.vertrekDatum || run.vertrek_datum),
      };
    }
    throw new Error("Unknown download");
  }

  async function getPrintlijstData(runId, hoes, tak) {
    const run = await findRun(runId);
    if (!run) {
      throw new Error("Run not found");
    }
    const normalizedHoes = String(hoes || "").toLowerCase();
    const isPlast = normalizedHoes === "plast";
    const isKraft = normalizedHoes === "kraft";
    if (!isPlast && !isKraft) {
      throw new Error("Onbekende hoes");
    }
    let items = isPlast ? [...(run.result.printlijst_plast || [])] : [...(run.result.printlijst_kraft || [])];
    if (tak) {
      items = items.filter((item) => item.tak === tak);
    }
    const title = tak
      ? `Printlijst ${isPlast ? "Plastic" : "Kraft"} ${tak}`
      : `Printlijst ${isPlast ? "Plastic" : "Kraft"}`;
    return {
      title,
      items,
      dateString: run.result.vertrekDatum || run.vertrek_datum,
      filename: `${bunchesFilePrefix(run)} ${safeFilenamePart(title, "Printlijst")}.pdf`,
    };
  }

  async function renderPrintlijst(runId, hoes, tak, options = {}) {
    const data = await getPrintlijstData(runId, hoes, tak);
    return generatePrintlijstHtml(data.title, data.items, data.dateString, options);
  }

  async function renderPrintlijstPdf(runId, hoes, tak) {
    const data = await getPrintlijstData(runId, hoes, tak);
    return {
      contentType: "application/pdf",
      filename: data.filename,
      body: buildSimplePdf(data.title, data.items, data.dateString),
    };
  }

  return {
    getAppState,
    checkImport,
    checkRun,
    rerunImport,
    processImport,
    updateRunDate,
    updateRunLabel,
    deleteRun,
    upsertArticle,
    previewArticleImport,
    applyArticleImport,
    listArticles,
    deactivateArticle,
    bulkSetZonderTak,
    upsertApe,
    deleteApe,
    downloadFile,
    renderPrintlijst,
    renderPrintlijstPdf,
  };
}
