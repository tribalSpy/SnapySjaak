import pg from "pg";
import crypto from "node:crypto";

const { Pool } = pg;

const connectionString = String(process.env.DATABASE_URL || "").trim();
const sslEnabled = ["1", "true", "yes", "on"].includes(String(process.env.DATABASE_SSL || "").trim().toLowerCase());

let pool = null;
let databaseStatus = {
  enabled: Boolean(connectionString),
  ready: false,
  error: connectionString ? "Not initialized yet" : "DATABASE_URL is not set",
};

function createPool() {
  if (!connectionString) {
    return null;
  }
  const created = new Pool({
    connectionString,
    ssl: sslEnabled ? { rejectUnauthorized: false } : false,
    // Detect dropped connections sooner instead of finding out on the next query.
    keepAlive: true,
    // Idle connections stay a minute (default 10 s): with a query every few
    // seconds the pool kept closing and reopening them.
    idleTimeoutMillis: 60000,
  });
  // A connection the database drops (Postgres restarting / recovering,
  // network blip) emits an 'error' event; with no listener, Node treats it
  // as uncaught and the WHOLE server crashes ("Connection terminated
  // unexpectedly" -> "throw er; // Unhandled 'error' event", confirmed on
  // Render). Logged instead: the pool discards that connection and opens a
  // new one on the next query. Idle connections report on the pool,
  // checked-out ones on the client itself -- both need a listener.
  created.on("error", (error) => {
    console.error("Database connection lost (idle):", error?.message || error);
  });
  created.on("connect", (client) => {
    client.on("error", (error) => {
      console.error("Database connection lost (in use):", error?.message || error);
    });
  });
  return created;
}

export function isDatabaseEnabled() {
  return Boolean(connectionString);
}

export function getDatabaseStatus() {
  return { ...databaseStatus };
}

export async function dbQuery(text, params = []) {
  if (!pool) {
    throw new Error("Database is not initialized");
  }
  return pool.query(text, params);
}

export async function saveFustActionToDatabase(action) {
  if (!pool || !action?.id) {
    return;
  }

  await pool.query(
    `
      INSERT INTO fust_actions (
        id, type, action_date, week, day_name, country, customer_name, customer_code, connect_name,
        remark, fustbon_reference, fustfactuur_reference, dc, cctag, dcs, dco, pal, vk,
        deleted, deleted_at, deleted_by, created_by, created_at, confirmed_at, confirmed_by,
        import_source, confirmation_reminder, sheet_sync, email_sync, db_sync, updated_at
      )
      VALUES (
        $1, $2, $3, $4, $5, $6, $7, $8, $9,
        $10, $11, $12, $13, $14, $15, $16, $17, $18,
        $19, $20, $21, $22, COALESCE($23, now()), $24, $25,
        $26::jsonb, $27::jsonb, $28::jsonb, $29::jsonb, $30::jsonb, now()
      )
      ON CONFLICT (id) DO UPDATE SET
        type = EXCLUDED.type,
        action_date = EXCLUDED.action_date,
        week = EXCLUDED.week,
        day_name = EXCLUDED.day_name,
        country = EXCLUDED.country,
        customer_name = EXCLUDED.customer_name,
        customer_code = EXCLUDED.customer_code,
        connect_name = EXCLUDED.connect_name,
        remark = EXCLUDED.remark,
        fustbon_reference = EXCLUDED.fustbon_reference,
        fustfactuur_reference = EXCLUDED.fustfactuur_reference,
        dc = EXCLUDED.dc,
        cctag = EXCLUDED.cctag,
        dcs = EXCLUDED.dcs,
        dco = EXCLUDED.dco,
        pal = EXCLUDED.pal,
        vk = EXCLUDED.vk,
        deleted = EXCLUDED.deleted,
        deleted_at = EXCLUDED.deleted_at,
        deleted_by = EXCLUDED.deleted_by,
        created_by = EXCLUDED.created_by,
        created_at = COALESCE(fust_actions.created_at, EXCLUDED.created_at),
        confirmed_at = EXCLUDED.confirmed_at,
        confirmed_by = EXCLUDED.confirmed_by,
        import_source = EXCLUDED.import_source,
        confirmation_reminder = EXCLUDED.confirmation_reminder,
        sheet_sync = EXCLUDED.sheet_sync,
        email_sync = EXCLUDED.email_sync,
        db_sync = EXCLUDED.db_sync,
        updated_at = now()
    `,
    [
      action.id,
      action.type,
      action.action_date,
      action.week,
      action.day_name,
      action.country,
      action.customer_name,
      action.customer_code,
      action.connect_name,
      action.remark,
      action.fustbon_reference,
      action.fustfactuur_reference,
      Number(action.metrics?.dc || 0),
      Number(action.metrics?.cctag || 0),
      Number(action.metrics?.dcs || 0),
      Number(action.metrics?.dco || 0),
      Number(action.metrics?.pal || 0),
      Number(action.metrics?.vk || 0),
      action.deleted === true,
      action.deleted_at || null,
      action.deleted_by || "",
      action.created_by || "",
      action.created_at || null,
      action.confirmed_at || null,
      action.confirmed_by || "",
      JSON.stringify(action.import_source || {}),
      JSON.stringify(action.confirmation_reminder || {}),
      JSON.stringify(action.sheet_sync || {}),
      JSON.stringify(action.email_sync || {}),
      JSON.stringify(action.db_sync || {}),
    ],
  );

  for (const documentKind of ["cmr", "fustbon"]) {
    const documentInfo = action?.[documentKind] || {};
    await pool.query(
      `
        INSERT INTO fust_action_documents (
          action_id, document_kind, status, file_id, file_name, web_link, mime_type, folder_id,
          error, uploaded_at, uploaded_by, updated_at
        )
        VALUES (
          $1, $2, $3, $4, $5, $6, $7, $8,
          $9, $10, $11, now()
        )
        ON CONFLICT (action_id, document_kind) DO UPDATE SET
          status = EXCLUDED.status,
          file_id = EXCLUDED.file_id,
          file_name = EXCLUDED.file_name,
          web_link = EXCLUDED.web_link,
          mime_type = EXCLUDED.mime_type,
          folder_id = EXCLUDED.folder_id,
          error = EXCLUDED.error,
          uploaded_at = EXCLUDED.uploaded_at,
          uploaded_by = EXCLUDED.uploaded_by,
          updated_at = now()
      `,
      [
        action.id,
        documentKind,
        documentInfo.status || "missing",
        documentInfo.file_id || "",
        documentInfo.file_name || "",
        documentInfo.web_link || "",
        documentInfo.mime_type || "",
        documentInfo.folder_id || "",
        documentInfo.error || "",
        documentInfo.uploaded_at || null,
        documentInfo.uploaded_by || "",
      ],
    );
  }
}

function numberOrNull(value) {
  if (value === null || value === undefined || value === "") {
    return null;
  }
  const numeric = Number(value);
  return Number.isFinite(numeric) ? numeric : null;
}

function chunkArray(items, size) {
  const chunks = [];
  for (let index = 0; index < items.length; index += size) {
    chunks.push(items.slice(index, index + size));
  }
  return chunks;
}

// Postgres refuses "ON CONFLICT DO UPDATE command cannot affect row a
// second time" the moment two rows in the SAME multi-row INSERT share a
// conflict target -- confirmed real: a large enough ERP/dispatch export can
// legitimately repeat the same lot number (e.g. a lot still open across
// several of the export's covered days). Keeping the LAST occurrence for a
// given key (consistent with every other re-upload here: newer data wins)
// guarantees no batch can ever trigger it, regardless of why the source
// file happened to repeat a key.
function dedupeByKeyKeepingLast(items, keyFn) {
  const byKey = new Map();
  for (const item of items) {
    byKey.set(keyFn(item), item);
  }
  return [...byKey.values()];
}

// The ERP export alone runs ~1600+ rows a day -- one INSERT per row (the
// fust_reference_actions pattern above, fine at its tens-of-codes daily
// volume) would mean thousands of sequential round-trips inside the HTTP
// request the user is waiting on. These batch every chunk into a single
// multi-row INSERT ... ON CONFLICT instead.
const INKOOP_UPSERT_CHUNK_SIZE = 500;

// The raw jsonb of a line used to repeat every column (descriptions,
// supplier names, invoice numbers, file names) -- about half of each row.
// New rows keep only what isn't a column; reading puts the columns back, so
// every reader gets the full line, from old and new rows alike.
const ERP_LINE_COLUMN_KEYS = ["pav", "suppl", "transp", "avc", "description", "date", "deb_no", "inv_no"];
const INVOICE_LINE_COLUMN_KEYS = ["invoice_number", "invoice_type", "reference_bt", "supplier_gln", "supplier_fh_number", "supplier_name",
  "description", "source_file_name", "invoice_date", "company_number", "company_name"];

function withoutKeys(object, keys) {
  const copy = { ...(object || {}) };
  for (const key of keys) delete copy[key];
  return copy;
}

const ERP_LINE_RAW_SQL = `(raw || jsonb_build_object('pav', pav, 'suppl', suppl, 'transp', transp, 'avc', avc,
  'description', description, 'date', to_char(erp_date, 'YYYY-MM-DD'), 'deb_no', deb_no, 'inv_no', inv_no))`;
const INVOICE_LINE_RAW_SQL = `(raw || jsonb_build_object('invoice_number', invoice_number, 'invoice_type', invoice_type,
  'reference_bt', reference_bt, 'supplier_gln', supplier_gln, 'supplier_fh_number', supplier_fh_number, 'supplier_name', supplier_name,
  'description', description, 'source_file_name', source_file_name, 'invoice_date', to_char(invoice_date, 'YYYY-MM-DD'),
  'company_number', company_number, 'company_name', company_name))`;

// ---- Grower links (the "Growers" tab) -------------------------------------
// Everything the data says about which Connect grower code a FloraHolland
// supplier (GLN / FH number) is.

// Brief-number matches: the invoice line's supplier (GLN, FH number, name)
// and the three code positions of the Connect lot with that brief number.
export async function getInkoopGrowerPavPairs() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    SELECT btrim(COALESCE(i.supplier_gln, '')) AS gln, btrim(COALESCE(i.supplier_fh_number, '')) AS fh_number,
           max(i.supplier_name) AS name,
           upper(btrim(COALESCE(e.suppl, ''))) AS suppl, upper(btrim(COALESCE(e.avc, ''))) AS avc, upper(btrim(COALESCE(e.transp, ''))) AS transp,
           count(*)::int AS matches, max(i.reference_bt) AS example_pav
      FROM inkoop_invoice_lines i
      JOIN inkoop_erp_lines e ON e.pav = i.reference_bt
     WHERE btrim(COALESCE(i.reference_bt, '')) <> ''
       AND (btrim(COALESCE(i.supplier_gln, '')) <> '' OR btrim(COALESCE(i.supplier_fh_number, '')) <> '')
     GROUP BY 1, 2, 4, 5, 6
  `);
  return result.rows;
}

// Connect's own codes: how often each appears as supplier and as route
// (Transp), with lots without a brief number (those need a GLN / FH link
// to be matched to a Handel / AI2 / Connect invoice line).
// Per Connect supplier code: lots, value and last date -- for the list of
// codes without a betaalwijze (BW).
export async function getInkoopConnectCodeValues() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    SELECT upper(btrim(COALESCE(suppl, ''))) AS code, upper(btrim(COALESCE(avc, ''))) AS avc, count(*)::int AS lots,
           round(sum(COALESCE(t_price, 0))::numeric, 2)::float8 AS value,
           to_char(max(erp_date), 'YYYY-MM-DD') AS last_date,
           max(description) AS example_description
      FROM inkoop_erp_lines
     GROUP BY 1, 2
  `);
  return result.rows;
}

export async function getInkoopConnectCodeStats() {
  if (!pool) {
    return { suppliers: [], routes: [] };
  }
  const suppliers = await pool.query(`
    SELECT upper(btrim(suppl)) AS code, count(*)::int AS lots,
           count(*) FILTER (WHERE COALESCE(btrim(pav), '') = '' OR pav ~ '^0+[A-Za-z]?$')::int AS lots_without_pav,
           count(*) FILTER (WHERE upper(btrim(COALESCE(avc, ''))) = upper(btrim(suppl)))::int AS avc_same,
           count(DISTINCT upper(btrim(COALESCE(avc, ''))))::int AS avc_distinct,
           to_char(max(erp_date), 'YYYY-MM-DD') AS last_date
      FROM inkoop_erp_lines
     WHERE btrim(COALESCE(suppl, '')) <> ''
     GROUP BY 1
  `);
  const routes = await pool.query(`
    SELECT upper(btrim(transp)) AS code, count(*)::int AS lots
      FROM inkoop_erp_lines
     WHERE btrim(COALESCE(transp, '')) <> ''
     GROUP BY 1
  `);
  return { suppliers: suppliers.rows, routes: routes.rows };
}

// Evidence for a link without a brief number: Handel / AI2 lines of a
// supplier and Connect lots without a brief number with the same pieces and
// price within 4 days -- per supplier and Connect code, how many lines.
export async function getInkoopHandelCodeEvidence() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    SELECT btrim(COALESCE(i.supplier_gln, '')) AS gln, btrim(COALESCE(i.supplier_fh_number, '')) AS fh_number,
           upper(btrim(e.suppl)) AS code, count(DISTINCT i.id)::int AS lines
      FROM inkoop_invoice_lines i
      JOIN inkoop_erp_lines e
        ON e.pieces = i.quantity AND e.price = i.unit_price
       AND e.erp_date BETWEEN i.invoice_date - 4 AND i.invoice_date + 4
       AND (COALESCE(btrim(e.pav), '') = '' OR e.pav ~ '^0+[A-Za-z]?$')
       AND btrim(COALESCE(e.suppl, '')) <> ''
     WHERE i.invoice_type IN ('handel', 'ai2') AND i.quantity IS NOT NULL AND COALESCE(i.unit_price, 0) <> 0
       AND (btrim(COALESCE(i.supplier_gln, '')) <> '' OR btrim(COALESCE(i.supplier_fh_number, '')) <> '')
     GROUP BY 1, 2, 3
  `);
  return result.rows;
}

// Every supplier on the purchase invoices (not FD / HV): GLN + FH number as
// they come together on a line, with what was bought from them.
// Per invoice grower (GLN / FH number) its most bought products on the
// invoices: description and how many lines -- the five most frequent.
export async function getInkoopInvoiceSupplierProducts() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    SELECT gln, fh_number, description, lines, last_date, last_invoice
      FROM (
        SELECT btrim(COALESCE(l.supplier_gln, '')) AS gln, btrim(COALESCE(l.supplier_fh_number, '')) AS fh_number,
               btrim(l.description) AS description, count(*)::int AS lines,
               -- The latest invoice with it: look that day up in Connect.
               to_char(max(l.invoice_date), 'YYYY-MM-DD') AS last_date,
               (array_agg(l.invoice_number ORDER BY l.invoice_date DESC NULLS LAST))[1] AS last_invoice,
               row_number() OVER (PARTITION BY btrim(COALESCE(l.supplier_gln, '')), btrim(COALESCE(l.supplier_fh_number, '')) ORDER BY count(*) DESC, btrim(l.description)) AS rank
          FROM inkoop_invoice_lines l
         WHERE (btrim(COALESCE(l.supplier_gln, '')) <> '' OR btrim(COALESCE(l.supplier_fh_number, '')) <> '')
           AND btrim(COALESCE(l.description, '')) <> ''
           AND l.quantity IS NOT NULL
           AND ${INKOOP_LINE_KIND_SQL} = 'product'
         GROUP BY 1, 2, 3
      ) ranked
     WHERE rank <= 5
  `);
  return result.rows;
}

export async function getInkoopInvoiceSuppliers() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    SELECT btrim(COALESCE(l.supplier_gln, '')) AS gln, btrim(COALESCE(l.supplier_fh_number, '')) AS fh_number,
           max(l.supplier_name) AS name,
           array_agg(DISTINCT l.invoice_type) AS invoice_types,
           count(*)::int AS lines,
           count(*) FILTER (WHERE btrim(COALESCE(l.reference_bt, '')) <> '')::int AS lines_with_pav,
           round(sum(COALESCE(l.total, 0))::numeric, 2)::float8 AS total,
           to_char(max(l.invoice_date), 'YYYY-MM-DD') AS last_date
      FROM inkoop_invoice_lines l
     WHERE (btrim(COALESCE(l.supplier_gln, '')) <> '' OR btrim(COALESCE(l.supplier_fh_number, '')) <> '')
       AND l.quantity IS NOT NULL
       AND ${INKOOP_LINE_KIND_SQL} = 'product'
     GROUP BY 1, 2
  `);
  return result.rows;
}

export async function saveInkoopLeveringBb(rows, sourceFileName = "") {
  if (!pool || !Array.isArray(rows) || !rows.length) {
    return 0;
  }
  const valid = dedupeByKeyKeepingLast(rows.filter((row) => row?.lot && row?.pav), (row) => String(row.lot));
  for (const chunk of chunkArray(valid, INKOOP_UPSERT_CHUNK_SIZE)) {
    const values = [];
    const placeholders = chunk.map((row) => {
      const base = values.length;
      values.push(row.lot, row.pav, row.info || "", row.order_nr || "", row.vbn || "", row.description || "",
        numberOrNull(row.quantity), numberOrNull(row.price), row.fust || "", sourceFileName);
      return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8}, $${base + 9}, $${base + 10})`;
    });
    await pool.query(
      `
        INSERT INTO inkoop_levering_bb (lot, pav, info, order_nr, vbn, description, quantity, price, fust, source_file_name)
        VALUES ${placeholders.join(", ")}
        ON CONFLICT (lot) DO UPDATE SET
          pav = EXCLUDED.pav, info = EXCLUDED.info, order_nr = EXCLUDED.order_nr, vbn = EXCLUDED.vbn,
          description = EXCLUDED.description, quantity = EXCLUDED.quantity, price = EXCLUDED.price,
          fust = EXCLUDED.fust, source_file_name = EXCLUDED.source_file_name, imported_at = now()
      `,
      values,
    );
  }
  return valid.length;
}

// Connect lots without a PAV get the brief number from the Levering BB
// bridge (never one Connect already has). Run after a Levering BB upload and
// after every Connect upload -- that one rewrites the PAV from its own file.
// Returns the lots filled in, with their Connect date.
export async function applyInkoopLeveringBbBridge() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    UPDATE inkoop_erp_lines e
       SET pav = b.pav,
           raw = e.raw || jsonb_build_object('pav_from', 'levering bb', 'levering_order_nr', b.order_nr),
           updated_at = now()
      FROM inkoop_levering_bb b
     WHERE e.lot = b.lot AND (COALESCE(btrim(e.pav), '') = '' OR btrim(e.pav) ~ '^0+[A-Za-z]?$')
    RETURNING e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date, 'pav' AS kind
  `);
  // A lot with another number in Connect's PAV (e.g. "587757" where Levering
  // BB has "FA8845e"): Connect's stays, Levering BB's is kept next to it
  // (raw.levering_pav) -- the matcher looks for the invoice line under both.
  const extra = await pool.query(`
    UPDATE inkoop_erp_lines e
       SET raw = e.raw || jsonb_build_object('levering_pav', b.pav, 'levering_order_nr', b.order_nr),
           updated_at = now()
      FROM inkoop_levering_bb b
     WHERE e.lot = b.lot AND COALESCE(btrim(e.pav), '') <> '' AND btrim(e.pav) !~ '^0+[A-Za-z]?$'
       AND upper(btrim(e.pav)) <> upper(btrim(b.pav))
       AND COALESCE(e.raw->>'levering_pav', '') IS DISTINCT FROM b.pav
    RETURNING e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date, 'levering_pav' AS kind
  `);
  // Every lot in Levering BB: its VBN code and Omschrijving next to
  // Connect's own name (more words to match the invoice line by).
  const names = await pool.query(`
    UPDATE inkoop_erp_lines e
       SET raw = e.raw || jsonb_build_object('levering_vbn', b.vbn, 'levering_description', b.description),
           updated_at = now()
      FROM inkoop_levering_bb b
     WHERE e.lot = b.lot AND (COALESCE(b.vbn, '') <> '' OR COALESCE(b.description, '') <> '')
       AND (COALESCE(e.raw->>'levering_vbn', '') IS DISTINCT FROM COALESCE(b.vbn, '')
         OR COALESCE(e.raw->>'levering_description', '') IS DISTINCT FROM COALESCE(b.description, ''))
    RETURNING e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date, 'names' AS kind
  `);
  return [...result.rows, ...extra.rows, ...names.rows];
}

export async function saveInkoopLotEpp(rows, sourceFileName = "") {
  if (!pool || !Array.isArray(rows) || !rows.length) {
    return 0;
  }
  const valid = dedupeByKeyKeepingLast(rows.filter((row) => row?.lot && (row?.epp || row?.info || row?.aanv || row?.description || row?.trnum)), (row) => String(row.lot));
  for (const chunk of chunkArray(valid, INKOOP_UPSERT_CHUNK_SIZE)) {
    const values = [];
    const placeholders = chunk.map((row) => {
      const base = values.length;
      values.push(row.lot, row.epp || null, sourceFileName, row.info || null, row.order_number || null, row.gln || null, Array.isArray(row.refs) && row.refs.length ? row.refs : null, row.aanv || null, row.vbn || null, row.description || null, row.trnum || null);
      return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}::text[], $${base + 8}, $${base + 9}, $${base + 10}, $${base + 11})`;
    });
    await pool.query(
      `INSERT INTO inkoop_lot_epp (lot, epp, source_file_name, info, order_number, gln, refs, aanv, vbn, description, trnum) VALUES ${placeholders.join(", ")}
       ON CONFLICT (lot) DO UPDATE SET
         epp = COALESCE(EXCLUDED.epp, inkoop_lot_epp.epp), source_file_name = EXCLUDED.source_file_name,
         info = COALESCE(EXCLUDED.info, inkoop_lot_epp.info), order_number = CASE WHEN EXCLUDED.info IS NOT NULL THEN EXCLUDED.order_number ELSE inkoop_lot_epp.order_number END,
         gln = COALESCE(EXCLUDED.gln, inkoop_lot_epp.gln), refs = COALESCE(EXCLUDED.refs, inkoop_lot_epp.refs),
         aanv = COALESCE(EXCLUDED.aanv, inkoop_lot_epp.aanv), vbn = COALESCE(EXCLUDED.vbn, inkoop_lot_epp.vbn),
         description = COALESCE(EXCLUDED.description, inkoop_lot_epp.description), trnum = COALESCE(EXCLUDED.trnum, inkoop_lot_epp.trnum), imported_at = now()`,
      values,
    );
  }
  return valid.length;
}

// The order number and GLN of the night action on the Connect lots (raw:
// uniware_order / uniware_gln) -- the matcher pairs a Connect invoice line by
// its order number (ON), and the grower directory learns the GLN. Returns
// the lots changed, with their Connect date.
export async function applyInkoopLotInfo() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    UPDATE inkoop_erp_lines e
       SET raw = (e.raw - 'uniware_order') || jsonb_strip_nulls(jsonb_build_object('uniware_order', b.order_number, 'uniware_gln', b.gln, 'uniware_epp', b.epp, 'uniware_aanv', b.aanv,
                                                               'uniware_vbn', b.vbn, 'uniware_description', b.description, 'uniware_trnum', b.trnum)),
           updated_at = now()
      FROM inkoop_lot_epp b
     WHERE e.lot = b.lot AND (b.order_number IS NOT NULL OR b.gln IS NOT NULL OR b.epp IS NOT NULL OR b.aanv IS NOT NULL OR b.description IS NOT NULL OR b.trnum IS NOT NULL)
       AND (COALESCE(e.raw->>'uniware_order', '') IS DISTINCT FROM COALESCE(b.order_number, '')
         OR COALESCE(e.raw->>'uniware_trnum', '') IS DISTINCT FROM COALESCE(b.trnum, '')
         OR COALESCE(e.raw->>'uniware_gln', '') IS DISTINCT FROM COALESCE(b.gln, '')
         OR COALESCE(e.raw->>'uniware_epp', '') IS DISTINCT FROM COALESCE(b.epp, '')
         OR COALESCE(e.raw->>'uniware_aanv', '') IS DISTINCT FROM COALESCE(b.aanv, '')
         OR COALESCE(e.raw->>'uniware_vbn', '') IS DISTINCT FROM COALESCE(b.vbn, '')
         OR COALESCE(e.raw->>'uniware_description', '') IS DISTINCT FROM COALESCE(b.description, ''))
    RETURNING e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date
  `);
  return result.rows;
}

// Connect lots without a PAV whose order number (from the popup: the
// invoice's ON plus up to 3 digits) is on exactly one Connect invoice line
// with a brief number (4 days either side): that brief number.
export async function applyInkoopOrderBridge() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    WITH candidates AS (
      SELECT e.lot, min(i.reference_bt) AS pav, count(DISTINCT i.reference_bt) AS options
        FROM inkoop_erp_lines e
        JOIN inkoop_lot_epp b ON b.lot = e.lot AND btrim(COALESCE(b.order_number, '')) <> ''
        JOIN inkoop_invoice_lines i
          ON btrim(COALESCE(i.raw->>'order_number', '')) <> ''
         AND ((left(b.order_number, length(i.raw->>'order_number')) = i.raw->>'order_number'
               AND length(b.order_number) - length(i.raw->>'order_number') BETWEEN 0 AND 3)
           -- the 20-digit clock / Connect number: the same first 17 digits
           -- (the last 3 differ per lot)
           OR (length(b.order_number) >= 17 AND length(i.raw->>'order_number') >= 17
               AND left(b.order_number, 17) = left(i.raw->>'order_number', 17)))
         AND btrim(COALESCE(i.reference_bt, '')) <> ''
         AND i.invoice_date BETWEEN e.erp_date - 4 AND e.erp_date + 4
       WHERE COALESCE(btrim(e.pav), '') = '' OR e.pav ~ '^0+[A-Za-z]?$'
       GROUP BY e.lot
    )
    UPDATE inkoop_erp_lines e
       SET pav = c.pav, raw = e.raw || jsonb_build_object('pav_from', 'order number'), updated_at = now()
      FROM candidates c
     WHERE e.lot = c.lot AND c.options = 1
    RETURNING e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date
  `);
  return result.rows;
}

// After an EPP list upload: the Connect days of these lots, and how many of
// their order numbers are on an invoice line at all (its XML's ON, stored
// since 26-10 -- invoices uploaded before have none until uploaded again).
export async function inkoopLotUploadCheck(lots) {
  if (!pool || !Array.isArray(lots) || !lots.length) {
    return { dates: [], with_order: 0, order_on_invoice: 0, invoices_without_on: 0 };
  }
  const result = await pool.query(`
    WITH uploaded AS (
      SELECT b.lot, b.order_number, e.erp_date
        FROM inkoop_lot_epp b
        LEFT JOIN inkoop_erp_lines e ON e.lot = b.lot
       WHERE b.lot = ANY($1::bigint[])
    )
    SELECT
      (SELECT coalesce(array_agg(DISTINCT to_char(erp_date, 'YYYY-MM-DD')), '{}') FROM uploaded WHERE erp_date IS NOT NULL) AS dates,
      (SELECT count(*) FROM uploaded WHERE btrim(COALESCE(order_number, '')) <> '')::int AS with_order,
      (SELECT count(*) FROM uploaded u
        WHERE btrim(COALESCE(u.order_number, '')) <> ''
          AND EXISTS (SELECT 1 FROM inkoop_invoice_lines i
                       WHERE btrim(COALESCE(i.raw->>'order_number', '')) <> ''
                         AND ((left(u.order_number, length(i.raw->>'order_number')) = i.raw->>'order_number'
                               AND length(u.order_number) - length(i.raw->>'order_number') BETWEEN 0 AND 3)
                           OR (length(u.order_number) >= 17 AND length(i.raw->>'order_number') >= 17
                               AND left(u.order_number, 17) = left(i.raw->>'order_number', 17)))
                         AND i.invoice_date BETWEEN u.erp_date - 4 AND u.erp_date + 4))::int AS order_on_invoice,
      -- Connect lines of these days with a brief number, and how many of them
      -- have their order number stored (Klok invoices never carry one).
      (SELECT count(*) FROM inkoop_invoice_lines i
        WHERE i.invoice_type = 'connect' AND btrim(COALESCE(i.reference_bt, '')) <> ''
          AND i.invoice_date BETWEEN (SELECT min(erp_date) FROM uploaded) - 1 AND (SELECT max(erp_date) FROM uploaded) + 1)::int AS connect_lines,
      (SELECT count(*) FROM inkoop_invoice_lines i
        WHERE i.invoice_type = 'connect' AND btrim(COALESCE(i.reference_bt, '')) <> ''
          AND btrim(COALESCE(i.raw->>'order_number', '')) <> ''
          AND i.invoice_date BETWEEN (SELECT min(erp_date) FROM uploaded) - 1 AND (SELECT max(erp_date) FROM uploaded) + 1)::int AS connect_lines_with_on,
      (SELECT count(DISTINCT i.invoice_number) FROM inkoop_invoice_lines i
        WHERE i.invoice_type = 'connect'
          AND i.invoice_date BETWEEN (SELECT min(erp_date) FROM uploaded) - 1 AND (SELECT max(erp_date) FROM uploaded) + 1
          AND btrim(COALESCE(i.raw->>'order_number', '')) = ''
          AND NOT EXISTS (SELECT 1 FROM inkoop_invoice_lines o WHERE o.invoice_number = i.invoice_number AND btrim(COALESCE(o.raw->>'order_number', '')) <> ''))::int AS invoices_without_on
  `, [lots.map((lot) => Number(lot)).filter(Number.isFinite)]);
  return result.rows[0];
}

// Connect lots without a PAV with a popup number (13 digits) that is a
// reference of exactly one invoice line with a brief number (VN, AAG, SS or
// ADJ in its XML, 4 days either side): that brief number.
export async function applyInkoopRefBridge() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    WITH candidates AS (
      SELECT e.lot, min(i.reference_bt) AS pav, count(DISTINCT i.reference_bt) AS options
        FROM inkoop_erp_lines e
        JOIN inkoop_lot_epp b ON b.lot = e.lot AND b.refs IS NOT NULL
        JOIN inkoop_invoice_lines i
          ON btrim(COALESCE(i.reference_bt, '')) <> ''
         AND i.invoice_date BETWEEN e.erp_date - 4 AND e.erp_date + 4
         AND (i.raw->>'delivery_reference' = ANY(b.refs) OR i.raw->>'your_reference' = ANY(b.refs)
           OR i.raw->>'ref_ss' = ANY(b.refs) OR i.raw->>'ref_adj' = ANY(b.refs))
       WHERE COALESCE(btrim(e.pav), '') = '' OR e.pav ~ '^0+[A-Za-z]?$'
       GROUP BY e.lot
    )
    UPDATE inkoop_erp_lines e
       SET pav = c.pav, raw = e.raw || jsonb_build_object('pav_from', 'popup reference'), updated_at = now()
      FROM candidates c
     WHERE e.lot = c.lot AND c.options = 1
    RETURNING e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date
  `);
  return result.rows;
}

// The night action's GLN per Connect lot, with the lot's three code
// positions -- for the grower directory, like a brief-number match.
export async function getInkoopLotGlnPairs() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    SELECT btrim(b.gln) AS gln, '' AS fh_number, '' AS name,
           upper(btrim(COALESCE(e.suppl, ''))) AS suppl, upper(btrim(COALESCE(e.avc, ''))) AS avc, upper(btrim(COALESCE(e.transp, ''))) AS transp,
           count(*)::int AS matches, max(e.lot)::text AS example_pav
      FROM inkoop_lot_epp b
      JOIN inkoop_erp_lines e ON e.lot = b.lot
     WHERE btrim(COALESCE(b.gln, '')) <> ''
     GROUP BY 1, 4, 5, 6
  `);
  return result.rows;
}

// Connect lots without a PAV that have an EPP: the invoice line (Klok /
// Connect, 4 days either side) whose brief number is the EPP's last 6
// digits plus a letter gets them -- only when exactly one line fits.
export async function applyInkoopEppBridge() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(`
    WITH candidates AS (
      SELECT e.lot, min(i.reference_bt) AS pav, count(DISTINCT i.reference_bt) AS options, max(b.epp) AS epp
        FROM inkoop_erp_lines e
        JOIN inkoop_lot_epp b ON b.lot = e.lot
        JOIN inkoop_invoice_lines i
          ON i.reference_bt ~ '^[0-9]{6}[A-Za-z]?$'
         AND length(b.epp) >= 9
         AND left(i.reference_bt, 6) = right(b.epp, 6)
         AND i.invoice_type IN ('klokfactuur', 'connect')
         AND i.invoice_date BETWEEN e.erp_date - 4 AND e.erp_date + 4
       WHERE COALESCE(btrim(e.pav), '') = '' OR e.pav ~ '^0+[A-Za-z]?$'
       GROUP BY e.lot
    )
    UPDATE inkoop_erp_lines e
       SET pav = c.pav,
           raw = e.raw || jsonb_build_object('pav_from', 'epp', 'epp', c.epp),
           updated_at = now()
      FROM candidates c
     WHERE e.lot = c.lot AND c.options = 1
    RETURNING e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date
  `);
  return result.rows;
}

// For the upload message: of these lots, how many Connect already has with
// its own PAV, with the bridge's PAV, and not at all (not uploaded yet).
// Every uploaded invoice: number, type, first date and line count.
export async function listInkoopInvoiceNumbers() {
  if (!pool) return [];
  const result = await pool.query(`
    SELECT invoice_number, min(invoice_type) AS invoice_type, to_char(min(invoice_date), 'YYYY-MM-DD') AS invoice_date, count(*)::int AS lines
      FROM inkoop_invoice_lines
     GROUP BY invoice_number
     ORDER BY 3 DESC NULLS LAST, 1
  `);
  return result.rows;
}

// ---- State file history (see state_file_history) ---------------------------
export async function getLatestStateFileSha(fileName) {
  if (!pool) return "";
  const result = await pool.query("SELECT sha256 FROM state_file_history WHERE file_name = $1 ORDER BY taken_at DESC LIMIT 1", [fileName]);
  return result.rows[0]?.sha256 || "";
}

export async function saveStateFileSnapshot({ fileName, sizeBytes, sha256, records, gzipped }) {
  if (!pool) return null;
  const result = await pool.query(
    "INSERT INTO state_file_history (file_name, size_bytes, sha256, records, data) VALUES ($1, $2, $3, $4, $5) RETURNING id",
    [fileName, sizeBytes, sha256, Number.isFinite(records) ? records : null, gzipped],
  );
  return result.rows[0]?.id || null;
}

// All copies of the last 48 hours; older ones one per file per day (the
// day's last), for 60 days.
export async function pruneStateFileHistory() {
  if (!pool) return 0;
  const result = await pool.query(`
    DELETE FROM state_file_history h
     WHERE h.taken_at < now() - interval '60 days'
        OR (h.taken_at < now() - interval '48 hours'
            AND EXISTS (SELECT 1 FROM state_file_history n
                         WHERE n.file_name = h.file_name
                           AND date_trunc('day', n.taken_at) = date_trunc('day', h.taken_at)
                           AND n.taken_at > h.taken_at))
  `);
  return result.rowCount || 0;
}

export async function listStateFileHistory(fileName = "") {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT id::text, file_name, taken_at, size_bytes::float8 AS size_bytes, records
       FROM state_file_history ${fileName ? "WHERE file_name = $1" : ""}
      ORDER BY file_name, taken_at DESC LIMIT 2000`,
    fileName ? [fileName] : [],
  );
  return result.rows;
}

export async function getStateFileSnapshot(id) {
  if (!pool) return null;
  const result = await pool.query("SELECT id::text, file_name, taken_at, data FROM state_file_history WHERE id = $1", [id]);
  return result.rows[0] || null;
}

export async function saveInkoopAfgemeldMessages(rows, sourceFileName = "") {
  if (!pool || !Array.isArray(rows) || !rows.length) return 0;
  const valid = dedupeByKeyKeepingLast(rows.filter((row) => row?.trnum), (row) => String(row.trnum));
  for (const chunk of chunkArray(valid, INKOOP_UPSERT_CHUNK_SIZE)) {
    const values = [];
    const placeholders = chunk.map((row) => {
      const base = values.length;
      values.push(String(row.trnum), row.date || null, row.order_number || null, row.brief || null, row.epp || null, row.aanv || null,
        row.vbn || null, row.description || null, numberOrNull(row.boxes), numberOrNull(row.per_box), numberOrNull(row.price), row.info || null, sourceFileName);
      return `(${Array.from({ length: 13 }, (_, index) => `$${base + index + 1}`).join(", ")})`;
    });
    await pool.query(
      `INSERT INTO inkoop_afgemeld_messages (trnum, msg_date, order_number, brief, epp, aanv, vbn, description, boxes, per_box, price, info, source_file_name)
       VALUES ${placeholders.join(", ")}
       ON CONFLICT (trnum) DO UPDATE SET
         msg_date = COALESCE(EXCLUDED.msg_date, inkoop_afgemeld_messages.msg_date), order_number = COALESCE(EXCLUDED.order_number, inkoop_afgemeld_messages.order_number),
         brief = COALESCE(EXCLUDED.brief, inkoop_afgemeld_messages.brief), epp = COALESCE(EXCLUDED.epp, inkoop_afgemeld_messages.epp),
         aanv = COALESCE(EXCLUDED.aanv, inkoop_afgemeld_messages.aanv), vbn = COALESCE(EXCLUDED.vbn, inkoop_afgemeld_messages.vbn),
         description = COALESCE(EXCLUDED.description, inkoop_afgemeld_messages.description), boxes = COALESCE(EXCLUDED.boxes, inkoop_afgemeld_messages.boxes),
         per_box = COALESCE(EXCLUDED.per_box, inkoop_afgemeld_messages.per_box), price = COALESCE(EXCLUDED.price, inkoop_afgemeld_messages.price),
         info = COALESCE(EXCLUDED.info, inkoop_afgemeld_messages.info), source_file_name = EXCLUDED.source_file_name, imported_at = now()`,
      values,
    );
  }
  return valid.length;
}

export async function getInkoopAfgemeldMessages({ from, to } = {}) {
  if (!pool || !from || !to) return [];
  const result = await pool.query(
    `SELECT trnum, to_char(msg_date, 'YYYY-MM-DD') AS date, order_number, brief, epp, aanv, vbn, description,
            boxes::float8 AS boxes, per_box::float8 AS per_box, price::float8 AS price
       FROM inkoop_afgemeld_messages WHERE msg_date >= $1::date AND msg_date <= $2::date`,
    [from, to],
  );
  return result.rows;
}

// The first and last Connect date of these lots.
// The three places a Connect lot names a grower (Suppl., Avc., Transp), per lot.
export async function getInkoopErpLotCodes(lots) {
  const valid = [...new Set((lots || []).map((lot) => String(lot ?? "").trim()).filter((lot) => /^[0-9]{1,18}$/.test(lot)))];
  const codes = new Map();
  if (!pool || !valid.length) return codes;
  const result = await pool.query(
    "SELECT lot::text AS lot, COALESCE(suppl, '') AS suppl, COALESCE(avc, '') AS avc, COALESCE(transp, '') AS transp FROM inkoop_erp_lines WHERE lot = ANY($1::bigint[])",
    [valid],
  );
  for (const row of result.rows) codes.set(String(row.lot), { suppl: row.suppl, avc: row.avc, transp: row.transp });
  return codes;
}

export async function getInkoopErpDatesForLots(lots) {
  if (!pool || !Array.isArray(lots) || !lots.length) {
    return { from: "", to: "" };
  }
  const result = await pool.query(
    `SELECT to_char(min(erp_date), 'YYYY-MM-DD') AS from, to_char(max(erp_date), 'YYYY-MM-DD') AS to
       FROM inkoop_erp_lines WHERE lot = ANY($1::bigint[])`,
    [lots.map((lot) => Number(lot)).filter(Number.isFinite)],
  );
  return { from: result.rows[0]?.from || "", to: result.rows[0]?.to || "" };
}

// The "gekoppeld" rows of a Levering BB upload, by brief number (upper case).
export async function saveInkoopLeveringBbLinked(rows, sourceFileName = "") {
  const valid = dedupeByKeyKeepingLast((rows || []).filter((row) => row?.pav), (row) => String(row.pav).toUpperCase());
  if (!pool || !valid.length) return 0;
  for (const chunk of chunkArray(valid, INKOOP_UPSERT_CHUNK_SIZE)) {
    const values = [];
    const placeholders = chunk.map((row) => {
      const base = values.length;
      values.push(String(row.pav).toUpperCase(), row.info || "", row.order_nr || "", row.vbn || "", row.description || "", numberOrNull(row.quantity), numberOrNull(row.price), sourceFileName);
      return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8})`;
    });
    await pool.query(
      `INSERT INTO inkoop_levering_bb_linked (pav, info, order_nr, vbn, description, quantity, price, source_file_name)
       VALUES ${placeholders.join(", ")}
       ON CONFLICT (pav) DO UPDATE SET info = EXCLUDED.info, order_nr = EXCLUDED.order_nr, vbn = EXCLUDED.vbn, description = EXCLUDED.description,
         quantity = EXCLUDED.quantity, price = EXCLUDED.price, source_file_name = EXCLUDED.source_file_name, imported_at = now()`,
      values,
    );
  }
  return valid.length;
}

// Which Connect days a Levering BB file belongs to: its lots (by number)
// and its "gekoppeld" rows (by the lots' own brief number), per day.
// Every invoice grower as the invoices write it: its name with the GLN / FH
// numbers its lines carry (the grower naming resolves the name's Connect
// code through them).
export async function getInkoopInvoiceSupplierIdentities() {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT supplier_name, COALESCE(supplier_gln, '') AS supplier_gln, COALESCE(supplier_fh_number, '') AS supplier_fh_number
       FROM inkoop_invoice_lines
      WHERE COALESCE(btrim(supplier_name), '') <> ''
      GROUP BY 1, 2, 3`,
  );
  return result.rows;
}

// The AI2 product lines stored without their boxes (read before the
// Productnota's Aantal / ApE were kept), per nota.
export async function getInkoopAi2LinesWithoutBoxes() {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT id, invoice_number, to_char(invoice_date, 'YYYY-MM-DD') AS invoice_date, description,
            quantity::float8 AS quantity, unit_price::float8 AS unit_price, total::float8 AS total,
            COALESCE(raw->>'packages', '') <> '' AS has_boxes, COALESCE(raw->>'referentie', '') <> '' AS has_referentie,
            quantity < 0 AND COALESCE(raw->>'credit_of', '') = '' AS needs_credit_of
       FROM inkoop_invoice_lines
      WHERE (invoice_type = 'ai2' OR invoice_number LIKE 'AI2-%')
        AND quantity IS NOT NULL AND unit_price IS NOT NULL
        AND (COALESCE(raw->>'packages', '') = '' OR COALESCE(raw->>'referentie', '') = ''
             OR (quantity < 0 AND COALESCE(raw->>'credit_of', '') = ''))
      ORDER BY invoice_number, id`,
  );
  return result.rows;
}

// AI2 credit-table lines read before 2026-11-05 (+315 @ -2.40 = -756): as
// the credit they are -- -315 @ 2.40 = -756 -- with the purchase they
// credit ("*factnr:3135476") kept apart from the product name. Columns and
// raw alike (the comparison reads raw). Returns the lines fixed.
export async function fixInkoopAi2CreditSigns() {
  if (!pool) return [];
  const result = await pool.query(
    `WITH fixed AS (
       SELECT id, -abs(quantity) AS quantity, abs(unit_price) AS unit_price, -abs(total) AS total,
              btrim(regexp_replace(COALESCE(description, ''), '\\s*\\*\\s*factnr\\s*:\\s*[0-9]+', '', 'i')) AS description,
              COALESCE(substring(COALESCE(description, '') from '(?i)factnr\\s*:\\s*([0-9]+)'), '') AS credit_of
         FROM inkoop_invoice_lines
        WHERE (invoice_type = 'ai2' OR invoice_number LIKE 'AI2-%') AND quantity > 0 AND unit_price < 0
     )
     UPDATE inkoop_invoice_lines l
        SET quantity = f.quantity, unit_price = f.unit_price, total = f.total, description = f.description,
            raw = COALESCE(l.raw, '{}'::jsonb) || jsonb_build_object('quantity', f.quantity, 'unit_price', f.unit_price, 'total', f.total,
              'description', f.description, 'credit_of', f.credit_of, 'is_credit', true),
            updated_at = now()
       FROM fixed f
      WHERE l.id = f.id
      RETURNING l.id, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date`,
  );
  return result.rows;
}

// Only the boxes of some invoice lines (raw.packages / raw.per_package);
// nothing else of the line changes.
export async function setInkoopInvoiceLineBoxes(rows) {
  if (!pool || !rows?.length) return 0;
  let updated = 0;
  for (const chunk of chunkArray(rows, 500)) {
    const result = await pool.query(
      `UPDATE inkoop_invoice_lines l
          SET raw = COALESCE(l.raw, '{}'::jsonb) || jsonb_build_object('packages', v.packages, 'per_package', v.per_package)
         FROM unnest($1::text[], $2::float8[], $3::float8[]) AS v(id, packages, per_package)
        WHERE l.id = v.id AND COALESCE(l.raw->>'packages', '') = ''`,
      [chunk.map((row) => row.id), chunk.map((row) => row.packages), chunk.map((row) => row.per_package)],
    );
    updated += result.rowCount || 0;
  }
  return updated;
}

// The Referentie of some AI2 lines (read again from their nota), only where
// a line has none.
export async function setInkoopAi2LineReferentie(rows) {
  if (!pool || !rows?.length) return 0;
  let updated = 0;
  for (const chunk of chunkArray(rows, 500)) {
    const result = await pool.query(
      `UPDATE inkoop_invoice_lines l
          SET raw = COALESCE(l.raw, '{}'::jsonb) || jsonb_build_object('referentie', v.referentie)
         FROM unnest($1::text[], $2::text[]) AS v(id, referentie)
        WHERE l.id = v.id AND COALESCE(l.raw->>'referentie', '') = '' AND v.referentie <> ''`,
      [chunk.map((row) => row.id), chunk.map((row) => row.referentie)],
    );
    updated += result.rowCount || 0;
  }
  return updated;
}

// The days of the AI2 credit lines (the Credit table of a nota).
export async function getInkoopAi2CreditDates() {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT DISTINCT to_char(invoice_date, 'YYYY-MM-DD') AS date
       FROM inkoop_invoice_lines
      WHERE (invoice_type = 'ai2' OR invoice_number LIKE 'AI2-%') AND quantity < 0 AND invoice_date IS NOT NULL
      ORDER BY 1`,
  );
  return result.rows.map((row) => row.date);
}

// The purchase an AI2 credit line credits ("*factnr", read again from its
// nota), only where the line has none.
export async function setInkoopAi2LineCreditOf(rows) {
  if (!pool || !rows?.length) return 0;
  const result = await pool.query(
    `UPDATE inkoop_invoice_lines l
        SET raw = COALESCE(l.raw, '{}'::jsonb) || jsonb_build_object('credit_of', v.credit_of, 'is_credit', true)
       FROM unnest($1::text[], $2::text[]) AS v(id, credit_of)
      WHERE l.id = v.id AND COALESCE(l.raw->>'credit_of', '') = '' AND v.credit_of <> ''`,
    [rows.map((row) => row.id), rows.map((row) => row.credit_of)],
  );
  return result.rowCount || 0;
}

// Some invoice lines as they are stored now (a follow-up line saved with a
// snapshot shows them fresh: boxes filled in later, the AI2 Referentie).
// keys: [{ key, id, invoice_number, description, quantity }] -- an id, or the
// line by its invoice, product and pieces.
export async function getInkoopInvoiceLinesForKeys(keys) {
  if (!pool || !keys?.length) return [];
  const result = await pool.query(
    `WITH k AS (
       SELECT * FROM unnest($1::text[], $2::text[], $3::text[], $4::text[], $5::float8[]) AS k(key, id, invoice_number, description, quantity)
     )
     SELECT DISTINCT ON (k.key) k.key, l.id, l.reference_bt, l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total,
            l.raw->>'packages' AS packages, l.raw->>'per_package' AS per_package, COALESCE(l.raw->>'referentie', '') AS referentie
       FROM k JOIN inkoop_invoice_lines l
         ON (k.id <> '' AND l.id = k.id)
         OR (k.id = '' AND l.invoice_number = k.invoice_number AND l.description = k.description AND l.quantity = k.quantity)
      ORDER BY k.key, l.id`,
    [keys.map((key) => key.key), keys.map((key) => key.id || ""), keys.map((key) => key.invoice_number || ""), keys.map((key) => key.description || ""), keys.map((key) => Number(key.quantity) || 0)],
  );
  return result.rows;
}

// The credits of some Handel / AI2 purchase lines (no brief number): a
// later credit line of the same grower, product and price -- for AI2 one
// that names the purchase's Referentie ("factnr") when both are known.
// keys: [{ id, invoice_number, description, quantity }] (an id, or the line
// by its invoice, product and pieces).
export async function getInkoopSupplierCreditsForLines(keys) {
  if (!pool || !keys?.length) return [];
  const result = await pool.query(
    `WITH k AS (
       SELECT * FROM unnest($1::text[], $2::text[], $3::text[], $4::text[], $5::float8[]) AS k(key, id, invoice_number, description, quantity)
     ), p AS (
       SELECT k.key, l.id, l.invoice_type, l.supplier_name, l.description, l.unit_price, l.invoice_date, COALESCE(l.raw->>'referentie', '') AS referentie
         FROM k JOIN inkoop_invoice_lines l
           ON (k.id <> '' AND l.id = k.id)
           OR (k.id = '' AND l.invoice_number = k.invoice_number AND l.description = k.description AND l.quantity = k.quantity)
        WHERE l.quantity > 0 AND COALESCE(btrim(l.reference_bt), '') = ''
     )
     SELECT p.key, c.invoice_number, to_char(c.invoice_date, 'YYYY-MM-DD') AS invoice_date, c.quantity::float8 AS quantity, c.total::float8 AS total
       FROM p JOIN inkoop_invoice_lines c
         ON c.invoice_type = p.invoice_type AND c.supplier_name = p.supplier_name AND c.id <> p.id
        AND c.quantity < 0 AND abs(c.unit_price - p.unit_price) < 0.0005
        AND lower(btrim(c.description)) = lower(btrim(p.description))
        AND c.invoice_date >= p.invoice_date AND c.invoice_date <= p.invoice_date + 90
        AND (p.referentie = '' OR COALESCE(c.raw->>'credit_of', '') = '' OR c.raw->>'credit_of' = p.referentie)
      ORDER BY c.invoice_date`,
    [keys.map((key) => key.key), keys.map((key) => key.id || ""), keys.map((key) => key.invoice_number || ""), keys.map((key) => key.description || ""), keys.map((key) => Number(key.quantity) || 0)],
  );
  return result.rows;
}

// Invoices overview: per invoice how its lines matched (the stored match
// lines; a correction's "A + B" counts for each of its invoices).
export async function getInkoopInvoiceMatchFigures(invoiceNumbers) {
  const numbers = [...new Set((invoiceNumbers || []).map((number) => String(number || "").trim()).filter(Boolean))];
  if (!pool || !numbers.length) return [];
  const result = await pool.query(
    `SELECT number AS invoice_number, m.list, COUNT(*)::int AS lines,
            COALESCE(SUM(m.invoice_total), 0)::float8 AS invoice_value,
            COALESCE(SUM(m.difference_total), 0)::float8 AS difference
       FROM inkoop_match_rows m
       CROSS JOIN LATERAL unnest(string_to_array(m.invoice_number, ' + ')) AS number
      WHERE m.invoice_number <> '' AND number = ANY($1::text[])
      GROUP BY 1, 2`,
    [numbers],
  );
  return result.rows;
}

// The stored rows of these invoices that the follow-up resolved
// (Geverifieerd): an open line by its invoice line id (gap_invoice:<id>), a
// figures-differ pair by its lot (mismatch:<lot>). Each row once, with the
// line id / lot that resolved it.
export async function getInkoopInvoiceResolvedRows(invoiceNumbers, lineIds = [], lots = []) {
  const numbers = [...new Set((invoiceNumbers || []).map((number) => String(number || "").trim()).filter(Boolean))];
  if (!pool || !numbers.length || (!lineIds.length && !lots.length)) return [];
  const result = await pool.query(
    `SELECT number AS invoice_number, m.list, m.lot,
            COALESCE(m.invoice_total, 0)::float8 AS invoice_value, COALESCE(m.difference_total, 0)::float8 AS difference,
            (SELECT l.id FROM inkoop_invoice_lines l
              WHERE m.list IN ('only_in_invoice', 'supplier_not_linked', 'ambiguous_matches') AND l.id = ANY($2::text[]) AND l.invoice_number = number
                AND regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g') = m.description
                AND l.quantity = m.invoice_quantity AND l.total = m.invoice_total
              LIMIT 1) AS line_id
       FROM inkoop_match_rows m
       CROSS JOIN LATERAL unnest(string_to_array(m.invoice_number, ' + ')) AS number
      WHERE m.invoice_number <> '' AND number = ANY($1::text[])
        AND ((m.list IN ('only_in_invoice', 'supplier_not_linked', 'ambiguous_matches') AND EXISTS (
               SELECT 1 FROM inkoop_invoice_lines l
                WHERE l.id = ANY($2::text[]) AND l.invoice_number = number
                  AND regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g') = m.description
                  AND l.quantity = m.invoice_quantity AND l.total = m.invoice_total))
          OR (m.list = 'matched_mismatch' AND EXISTS (
               SELECT 1 FROM unnest(string_to_array(m.lot, '+')) AS part WHERE btrim(part) = ANY($3::text[]))))`,
    [numbers, lineIds, lots],
  );
  return result.rows;
}

// King per invoice (what was sent, delivered, its stuknummer).
export async function getKingExportsByInvoice(invoiceNumbers) {
  const numbers = [...new Set((invoiceNumbers || []).map((number) => String(number || "").trim()).filter(Boolean))];
  if (!pool || !numbers.length) return [];
  const result = await pool.query(
    `SELECT invoice_number, batch_id, stuknummer, status, exported_by, exported_at, delivered_at, error_text
       FROM king_exports WHERE invoice_number = ANY($1::text[])`,
    [numbers],
  );
  return result.rows;
}

// One invoice's own lines (every kind), its header and where it came from.
export async function getInkoopInvoiceTraceLines(invoiceNumber) {
  if (!pool || !invoiceNumber) return { lines: [], header: null };
  const [lines, header] = await Promise.all([
    pool.query(
      `SELECT l.id, l.invoice_number, l.invoice_type, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.reference_bt, l.description,
              l.supplier_name, l.supplier_gln, l.supplier_fh_number, l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total,
              l.raw->>'packages' AS packages, l.raw->>'per_package' AS per_package, l.raw->>'your_reference' AS your_reference, l.raw->>'order_number' AS order_number,
              l.raw->>'vbn_code' AS vbn_code, COALESCE(l.raw->>'credit_of', '') AS credit_of, COALESCE(l.raw->>'description_extra', '') AS description_extra, l.source_file_name, l.imported_at, l.updated_at, ${INKOOP_LINE_KIND_SQL} AS kind
         FROM inkoop_invoice_lines l WHERE l.invoice_number = $1
        ORDER BY COALESCE(NULLIF(substring(l.id from '#([0-9]+)$'), '')::int, 0), l.id`,
      [invoiceNumber],
    ),
    pool.query(
      `SELECT invoice_number, invoice_type, company_number, company_name, to_char(invoice_date, 'YYYY-MM-DD') AS invoice_date,
              grand_total::float8 AS grand_total, klok_location, source_file_name, imported_at
         FROM inkoop_invoice_headers WHERE invoice_number = $1`,
      [invoiceNumber],
    ),
  ]);
  return { lines: lines.rows, header: header.rows[0] || null };
}

// The days whose stored comparison holds lines of this invoice (a matched
// line is kept under its lot's day, which can be a few days off the line's).
export async function getInkoopInvoiceMatchDays(invoiceNumber) {
  if (!pool || !invoiceNumber) return [];
  const result = await pool.query(
    `SELECT DISTINCT to_char(m.match_date, 'YYYY-MM-DD') AS date
       FROM inkoop_match_rows m
      WHERE m.invoice_number <> '' AND $1 = ANY(string_to_array(m.invoice_number, ' + '))
      ORDER BY 1`,
    [invoiceNumber],
  );
  return result.rows.map((row) => row.date);
}

// Some Connect lots as the matcher reads them, with the night action and
// Levering BB of each.
export async function getInkoopTraceLots(lotNumbers) {
  const lots = [...new Set((lotNumbers || []).map((lot) => numberOrNull(lot)).filter((lot) => lot !== null))];
  if (!pool || !lots.length) return [];
  const result = await pool.query(
    `SELECT e.row || jsonb_build_object('lot', e.lot::text) AS row,
            epp.lot AS epp_lot, epp.epp AS epp_epp, epp.aanv AS epp_aanv, epp.trnum AS epp_trnum, epp.order_number AS epp_order, epp.description AS epp_description,
            bb.lot AS bb_lot, bb.pav AS bb_pav, bb.description AS bb_description, bb.source_file_name AS bb_file
       FROM (SELECT lot, ${ERP_LINE_RAW_SQL} AS row FROM inkoop_erp_lines WHERE lot = ANY($1::bigint[])) e
       LEFT JOIN inkoop_lot_epp epp ON epp.lot = e.lot
       LEFT JOIN inkoop_levering_bb bb ON bb.lot = e.lot`,
    [lots],
  );
  // A lot without a night action / Levering BB row: null (an empty joined
  // row can't be read as JSON -- "cannot delete from scalar").
  return result.rows.map((row) => ({
    ...row.row,
    epp: row.epp_lot ? { epp: row.epp_epp, aanv: row.epp_aanv, trnum: row.epp_trnum, order_number: row.epp_order, description: row.epp_description } : null,
    levering: row.bb_lot ? { pav: row.bb_pav, description: row.bb_description, source_file_name: row.bb_file } : null,
  }));
}

export async function getInkoopLeveringBbDays(lots, pavs) {
  if (!pool || (!lots?.length && !pavs?.length)) return [];
  const result = await pool.query(
    `WITH l AS (
       SELECT to_char(erp_date, 'YYYY-MM-DD') AS date, COUNT(*)::int AS lots FROM inkoop_erp_lines
        WHERE lot = ANY($1::bigint[]) OR (btrim(COALESCE(pav, '')) !~ '^0*$' AND upper(btrim(pav)) = ANY($2::text[]))
        GROUP BY 1
     ), i AS (
       SELECT to_char(invoice_date, 'YYYY-MM-DD') AS date, COUNT(*)::int AS invoice_lines FROM inkoop_invoice_lines
        WHERE upper(btrim(reference_bt)) = ANY($2::text[]) GROUP BY 1
     )
     SELECT COALESCE(l.date, i.date) AS date, COALESCE(l.lots, 0) AS lots, COALESCE(i.invoice_lines, 0) AS invoice_lines
       FROM l FULL JOIN i ON i.date = l.date ORDER BY 1`,
    [lots || [], (pavs || []).map((pav) => String(pav).toUpperCase())],
  );
  return result.rows;
}

export async function getInkoopLeveringBbStatus(lots) {
  if (!pool || !Array.isArray(lots) || !lots.length) {
    return { own_pav: 0, bridged: 0, not_in_connect: 0 };
  }
  const result = await pool.query(
    `
      SELECT b.lot,
             e.lot IS NOT NULL AS in_connect,
             COALESCE(e.raw->>'pav_from', '') = 'levering bb' AS bridged
        FROM inkoop_levering_bb b
        LEFT JOIN inkoop_erp_lines e ON e.lot = b.lot
       WHERE b.lot = ANY($1::bigint[])
    `,
    [lots],
  );
  const status = { own_pav: 0, bridged: 0, not_in_connect: 0 };
  for (const row of result.rows) {
    if (!row.in_connect) status.not_in_connect += 1;
    else if (row.bridged) status.bridged += 1;
    else status.own_pav += 1;
  }
  return status;
}

export async function saveInkoopErpLines(rows) {
  if (!pool || !Array.isArray(rows) || !rows.length) {
    return;
  }
  const validRows = dedupeByKeyKeepingLast(
    rows.filter((row) => numberOrNull(row?.lot) !== null),
    (row) => numberOrNull(row.lot),
  );
  for (const chunk of chunkArray(validRows, INKOOP_UPSERT_CHUNK_SIZE)) {
    const values = [];
    const placeholders = chunk.map((row) => {
      const base = values.length;
      values.push(
        numberOrNull(row.lot),
        row.date || null,
        row.pav || "",
        row.suppl || "",
        row.transp || "",
        row.avc || "",
        row.description || "",
        numberOrNull(row.pieces),
        numberOrNull(row.price),
        numberOrNull(row.t_price),
        row.deb_no || "",
        row.inv_no || "",
        JSON.stringify(withoutKeys(row, ERP_LINE_COLUMN_KEYS)),
      );
      return `($${base + 1}, $${base + 2}::date, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8}, $${base + 9}, $${base + 10}, $${base + 11}, $${base + 12}, $${base + 13}::jsonb)`;
    });
    await pool.query(
      `
        INSERT INTO inkoop_erp_lines (
          lot, erp_date, pav, suppl, transp, avc, description, pieces, price, t_price, deb_no, inv_no, raw
        )
        VALUES ${placeholders.join(", ")}
        ON CONFLICT (lot) DO UPDATE SET
          erp_date = EXCLUDED.erp_date,
          pav = EXCLUDED.pav,
          suppl = EXCLUDED.suppl,
          transp = EXCLUDED.transp,
          avc = EXCLUDED.avc,
          description = EXCLUDED.description,
          pieces = EXCLUDED.pieces,
          price = EXCLUDED.price,
          t_price = EXCLUDED.t_price,
          deb_no = EXCLUDED.deb_no,
          inv_no = EXCLUDED.inv_no,
          raw = EXCLUDED.raw,
          updated_at = now()
      `,
      values,
    );
  }
}

// "057390.FK.2026.1057 (2)": a second invoice under a number already in an
// upload (an email whose subject named another invoice). Uploading again
// files those under their own number; the old copies -- of the invoice
// numbers or source files of this upload -- go. Returns their dates.
// Stored " (2)" copies that are only the same invoice again: every line of
// the copy (brief number, pieces, price, total, product) is already in the
// invoice without the suffix -- deleted, so the original's lots aren't left
// to the copy as "only in invoice". A copy with other purchases stays.
export async function deleteDuplicateInkoopInvoiceCopies() {
  if (!pool) {
    return [];
  }
  // A copy is "the same invoice" when every line (brief number, pieces,
  // price, total) is on the original -- not the description: one copy can
  // have it and the other not (read from another source).
  const covered = await pool.query(`
    WITH lines AS (
      SELECT invoice_number,
             regexp_replace(invoice_number, '\\s*\\(\\d+\\)$', '') AS base_number,
             invoice_number ~ ' \\(\\d+\\)$' AS is_copy,
             upper(btrim(COALESCE(reference_bt, ''))) AS bt, quantity, unit_price, total
        FROM inkoop_invoice_lines
    ),
    copy_groups AS (
      SELECT invoice_number, base_number, bt, quantity, unit_price, total, count(*) AS n
        FROM lines WHERE is_copy GROUP BY 1, 2, 3, 4, 5, 6
    ),
    original_groups AS (
      SELECT invoice_number, bt, quantity, unit_price, total, count(*) AS n
        FROM lines WHERE NOT is_copy GROUP BY 1, 2, 3, 4, 5
    )
    SELECT c.invoice_number, min(c.base_number) AS base_number
      FROM copy_groups c
      LEFT JOIN original_groups o
        ON o.invoice_number = c.base_number AND o.bt = c.bt
       AND o.quantity IS NOT DISTINCT FROM c.quantity
       AND o.unit_price IS NOT DISTINCT FROM c.unit_price
       AND o.total IS NOT DISTINCT FROM c.total
     GROUP BY c.invoice_number
    HAVING bool_and(o.n IS NOT NULL AND o.n >= c.n)
  `);
  const copies = covered.rows.map((row) => row.invoice_number);
  if (!copies.length) {
    return [];
  }
  // What only the copy has (description, grower) goes onto the original's
  // lines that lack it -- the same line: brief number, pieces, price, total.
  await pool.query(`
    UPDATE inkoop_invoice_lines o
       SET description = CASE WHEN btrim(COALESCE(o.description, '')) = '' THEN c.description ELSE o.description END,
           supplier_name = CASE WHEN btrim(COALESCE(o.supplier_name, '')) = '' THEN c.supplier_name ELSE o.supplier_name END,
           supplier_gln = CASE WHEN btrim(COALESCE(o.supplier_gln, '')) = '' THEN c.supplier_gln ELSE o.supplier_gln END,
           supplier_fh_number = CASE WHEN btrim(COALESCE(o.supplier_fh_number, '')) = '' THEN c.supplier_fh_number ELSE o.supplier_fh_number END,
           raw = o.raw || jsonb_strip_nulls(jsonb_build_object(
             'description', CASE WHEN btrim(COALESCE(o.description, '')) = '' THEN c.description END,
             'supplier_name', CASE WHEN btrim(COALESCE(o.supplier_name, '')) = '' THEN c.supplier_name END)),
           updated_at = now()
      FROM (
        SELECT DISTINCT ON (regexp_replace(invoice_number, '\\s*\\(\\d+\\)$', ''), upper(btrim(COALESCE(reference_bt, ''))), quantity, unit_price, total)
               regexp_replace(invoice_number, '\\s*\\(\\d+\\)$', '') AS base_number,
               upper(btrim(COALESCE(reference_bt, ''))) AS bt, quantity, unit_price, total,
               description, supplier_name, supplier_gln, supplier_fh_number
          FROM inkoop_invoice_lines
         WHERE invoice_number = ANY($1::text[])
         ORDER BY 1, 2, 3, 4, 5, (btrim(COALESCE(description, '')) = '')
      ) c
     WHERE o.invoice_number = c.base_number AND upper(btrim(COALESCE(o.reference_bt, ''))) = c.bt
       AND o.quantity IS NOT DISTINCT FROM c.quantity AND o.unit_price IS NOT DISTINCT FROM c.unit_price AND o.total IS NOT DISTINCT FROM c.total
       AND (btrim(COALESCE(o.description, '')) = '' OR btrim(COALESCE(o.supplier_name, '')) = ''
         OR btrim(COALESCE(o.supplier_gln, '')) = '' OR btrim(COALESCE(o.supplier_fh_number, '')) = '')
  `, [copies]);
  const result = await pool.query(
    `DELETE FROM inkoop_invoice_lines WHERE invoice_number = ANY($1::text[])
     RETURNING invoice_number, to_char(invoice_date, 'YYYY-MM-DD') AS invoice_date`,
    [copies],
  );
  await pool.query("DELETE FROM inkoop_invoice_headers WHERE invoice_number = ANY($1::text[])", [copies]);
  await pool.query("DELETE FROM inkoop_invoice_totals WHERE invoice_number = ANY($1::text[])", [copies]);
  return result.rows;
}

// Connect lines of a virtual supplier (VIRTST): no real purchase.
export async function deleteInkoopVirtualErpLines(suppliers = []) {
  if (!pool || !suppliers.length) {
    return [];
  }
  const result = await pool.query(
    `DELETE FROM inkoop_erp_lines WHERE upper(btrim(COALESCE(suppl, ''))) = ANY($1::text[])
     RETURNING lot::text AS lot, to_char(erp_date, 'YYYY-MM-DD') AS erp_date`,
    [suppliers.map((code) => String(code).trim().toUpperCase())],
  );
  return result.rows;
}

export async function deleteInkoopInvoiceCopies({ invoiceNumbers = [], sourceFileNames = [] } = {}) {
  if (!pool) {
    return [];
  }
  const numbers = [...new Set(invoiceNumbers.map((number) => String(number || "").replace(/\s*\(\d+\)\s*$/, "")).filter(Boolean))];
  const files = [...new Set(sourceFileNames.map((name) => String(name || "")).filter(Boolean))];
  if (!numbers.length && !files.length) {
    return [];
  }
  const result = await pool.query(
    `
      DELETE FROM inkoop_invoice_lines
       WHERE invoice_number ~ ' \\(\\d+\\)$'
         AND (regexp_replace(invoice_number, '\\s*\\(\\d+\\)$', '') = ANY($1::text[]) OR source_file_name = ANY($2::text[]))
      RETURNING invoice_number, to_char(invoice_date, 'YYYY-MM-DD') AS invoice_date
    `,
    [numbers, files],
  );
  const removed = [...new Set(result.rows.map((row) => row.invoice_number))];
  if (removed.length) {
    await pool.query("DELETE FROM inkoop_invoice_headers WHERE invoice_number = ANY($1::text[])", [removed]);
    await pool.query("DELETE FROM inkoop_invoice_totals WHERE invoice_number = ANY($1::text[])", [removed]);
  }
  return result.rows;
}

export async function saveInkoopInvoiceLines(lines) {
  if (!pool || !Array.isArray(lines) || !lines.length) {
    return;
  }
  // Same id twice in one batch makes Postgres refuse the whole insert
  // ("cannot affect row a second time") -- e.g. one invoice sent twice.
  const validLines = dedupeByKeyKeepingLast(lines.filter((line) => line?.id), (line) => line.id);
  for (const chunk of chunkArray(validLines, INKOOP_UPSERT_CHUNK_SIZE)) {
    const values = [];
    const placeholders = chunk.map((line) => {
      const base = values.length;
      values.push(
        line.id,
        line.invoice_number || "",
        line.invoice_type || "",
        line.reference_bt || "",
        line.supplier_gln || "",
        line.supplier_fh_number || "",
        line.supplier_name || "",
        line.description || "",
        numberOrNull(line.quantity),
        numberOrNull(line.unit_price),
        numberOrNull(line.total),
        JSON.stringify(withoutKeys(line, INVOICE_LINE_COLUMN_KEYS)),
        line.source_file_name || "",
        line.invoice_date || null,
        line.company_number || "",
        line.company_name || "",
      );
      return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8}, $${base + 9}, $${base + 10}, $${base + 11}, $${base + 12}::jsonb, $${base + 13}, $${base + 14}::date, $${base + 15}, $${base + 16})`;
    });
    await pool.query(
      `
        INSERT INTO inkoop_invoice_lines (
          id, invoice_number, invoice_type, reference_bt, supplier_gln, supplier_fh_number, supplier_name,
          description, quantity, unit_price, total, raw, source_file_name, invoice_date, company_number, company_name
        )
        VALUES ${placeholders.join(", ")}
        ON CONFLICT (id) DO UPDATE SET
          invoice_number = EXCLUDED.invoice_number,
          invoice_type = EXCLUDED.invoice_type,
          reference_bt = EXCLUDED.reference_bt,
          supplier_gln = EXCLUDED.supplier_gln,
          supplier_fh_number = EXCLUDED.supplier_fh_number,
          supplier_name = EXCLUDED.supplier_name,
          description = EXCLUDED.description,
          quantity = EXCLUDED.quantity,
          unit_price = EXCLUDED.unit_price,
          total = EXCLUDED.total,
          raw = EXCLUDED.raw,
          source_file_name = EXCLUDED.source_file_name,
          invoice_date = EXCLUDED.invoice_date,
          company_number = EXCLUDED.company_number,
          company_name = EXCLUDED.company_name,
          updated_at = now()
      `,
      values,
    );
  }
}

// The dispatches already stored of some lots (lot -> list).
async function getInkoopStoredDispatches(lotNumbers) {
  const valid = [...new Set((lotNumbers || []).map((lot) => numberOrNull(lot)).filter((lot) => lot !== null))];
  const stored = new Map();
  for (const chunk of chunkArray(valid, 5000)) {
    const result = await pool.query("SELECT lot::text AS lot, pieces::float8 AS pieces, dispatches FROM inkoop_dispatch_lots WHERE lot = ANY($1::bigint[])", [chunk]);
    for (const row of result.rows) stored.set(String(row.lot), { pieces: row.pieces, dispatches: Array.isArray(row.dispatches) ? row.dispatches : [] });
  }
  return stored;
}

// A Connect export uploaded again (a week later, with the stock sold since)
// ADDS the dispatches it has; it never takes away the ones stored before --
// a file with fewer of them (a day's export uploaded again, one without the
// "Dispatched to" rows) left the lot with only those. The same dispatch
// (customer, pieces, deb / inv no) counts once. Only when the lot was sent
// out more than it holds (Connect changed a dispatch since) is the new
// file's own list kept -- if it is not shorter than the lot.
function mergeInkoopStoredDispatches(lots, stored) {
  const keyOf = (dispatch) => [String(dispatch?.code || "").trim().toUpperCase(), Number(dispatch?.pieces) || 0, String(dispatch?.deb_no || "").trim(), String(dispatch?.inv_no || "").trim()].join("|");
  const sum = (list) => list.reduce((total, dispatch) => total + (Number(dispatch?.pieces) || 0), 0);
  return lots.map((lot) => {
    const before = stored.get(String(numberOrNull(lot.lot)))?.dispatches || [];
    const incoming = Array.isArray(lot.dispatches) ? lot.dispatches : [];
    if (!before.length) return lot;
    const seen = new Set(incoming.map(keyOf));
    const merged = [...incoming, ...before.filter((dispatch) => !seen.has(keyOf(dispatch)))];
    const pieces = Number(lot.pieces) || 0;
    if (pieces > 0 && sum(merged) > pieces + 0.01 && sum(incoming) >= sum(before) - 0.01) return lot;
    if (pieces > 0 && sum(merged) > pieces + 0.01) return { ...lot, dispatches: before };
    return { ...lot, dispatches: merged };
  });
}

export async function saveInkoopDispatchLots(lots) {
  if (!pool || !Array.isArray(lots) || !lots.length) {
    return;
  }
  // parse_dispatch_dump already merges a recurring lot's dispatches into one
  // record -- this is only a backstop, so keeping the last occurrence here
  // (rather than merging again) is fine.
  const validLots = mergeInkoopStoredDispatches(dedupeByKeyKeepingLast(
    lots.filter((lot) => numberOrNull(lot?.lot) !== null),
    (lot) => numberOrNull(lot.lot),
  ), await getInkoopStoredDispatches(lots.map((lot) => lot?.lot)));
  for (const chunk of chunkArray(validLots, INKOOP_UPSERT_CHUNK_SIZE)) {
    const values = [];
    const placeholders = chunk.map((lot) => {
      const base = values.length;
      values.push(
        numberOrNull(lot.lot),
        lot.date || null,
        lot.pav || "",
        lot.suppl || "",
        lot.description || "",
        numberOrNull(lot.pieces),
        numberOrNull(lot.price),
        numberOrNull(lot.t_price),
        JSON.stringify(Array.isArray(lot.dispatches) ? lot.dispatches : []),
      );
      return `($${base + 1}, $${base + 2}::date, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7}, $${base + 8}, $${base + 9}::jsonb)`;
    });
    await pool.query(
      `
        INSERT INTO inkoop_dispatch_lots (
          lot, erp_date, pav, suppl, description, pieces, price, t_price, dispatches
        )
        VALUES ${placeholders.join(", ")}
        ON CONFLICT (lot) DO UPDATE SET
          erp_date = EXCLUDED.erp_date,
          pav = EXCLUDED.pav,
          suppl = EXCLUDED.suppl,
          description = EXCLUDED.description,
          pieces = EXCLUDED.pieces,
          price = EXCLUDED.price,
          t_price = EXCLUDED.t_price,
          dispatches = EXCLUDED.dispatches,
          updated_at = now()
      `,
      values,
    );
  }
}

export async function getInkoopDispatchLots({ from, to } = {}) {
  if (!pool) {
    return [];
  }
  const result = await pool.query(
    `
      SELECT lot, erp_date, to_char(erp_date, 'YYYY-MM-DD') AS erp_day, pav, suppl, description, pieces, price, t_price, dispatches
      FROM inkoop_dispatch_lots
      WHERE erp_date IS NULL OR (erp_date >= $1 AND erp_date <= $2)
      ORDER BY lot
    `,
    [from, to],
  );
  return result.rows;
}

// ---- Klant inzicht ----

// The product export merged in (a product id once is kept; a later upload
// updates its fields; the last sale only moves forward).
export async function saveInkoopProducts(products) {
  if (!pool || !products?.length) return 0;
  let saved = 0;
  const num = (value) => (value === null || value === undefined || value === "" || !Number.isFinite(Number(value)) ? null : Number(value));
  for (let index = 0; index < products.length; index += 2000) {
    const chunk = products.slice(index, index + 2000);
    const result = await pool.query(
      `
        INSERT INTO inkoop_products (product_id, sales_group_id, sales_group, description, height, pot_size, ready_for_sales, on_list, last_sale_date, last_client, last_price)
        SELECT * FROM unnest($1::text[], $2::text[], $3::text[], $4::text[], $5::numeric[], $6::numeric[], $7::text[], $8::text[], $9::date[], $10::text[], $11::numeric[])
        ON CONFLICT (product_id) DO UPDATE SET
          sales_group_id = EXCLUDED.sales_group_id, sales_group = EXCLUDED.sales_group, description = EXCLUDED.description,
          height = EXCLUDED.height, pot_size = EXCLUDED.pot_size, ready_for_sales = EXCLUDED.ready_for_sales, on_list = EXCLUDED.on_list,
          last_client = CASE WHEN inkoop_products.last_sale_date IS NULL OR EXCLUDED.last_sale_date >= inkoop_products.last_sale_date THEN EXCLUDED.last_client ELSE inkoop_products.last_client END,
          last_price = CASE WHEN inkoop_products.last_sale_date IS NULL OR EXCLUDED.last_sale_date >= inkoop_products.last_sale_date THEN EXCLUDED.last_price ELSE inkoop_products.last_price END,
          last_sale_date = GREATEST(inkoop_products.last_sale_date, EXCLUDED.last_sale_date),
          updated_at = now()
      `,
      [
        chunk.map((row) => row.product_id), chunk.map((row) => row.sales_group_id || ""), chunk.map((row) => row.sales_group || ""), chunk.map((row) => row.description || ""),
        chunk.map((row) => num(row.height)), chunk.map((row) => num(row.pot_size)), chunk.map((row) => row.ready_for_sales || ""), chunk.map((row) => row.on_list || ""),
        chunk.map((row) => (/^[0-9]{4}-[0-9]{2}-[0-9]{2}$/.test(row.last_sale_date || "") ? row.last_sale_date : null)),
        chunk.map((row) => row.last_client || ""), chunk.map((row) => (num(row.last_price_cents) === null ? null : num(row.last_price_cents) / 100)),
      ],
    );
    saved += result.rowCount;
  }
  return saved;
}

export async function getInkoopProducts() {
  if (!pool) return [];
  const result = await pool.query("SELECT product_id, sales_group, description FROM inkoop_products");
  return result.rows;
}

export async function getInkoopProductCount() {
  if (!pool) return { products: 0, groups: 0, names: 0, updated_at: null };
  const result = await pool.query(`
    SELECT (SELECT count(*)::int FROM inkoop_products) AS products, (SELECT count(DISTINCT sales_group)::int FROM inkoop_products) AS groups,
           (SELECT count(*)::int FROM inkoop_product_names) AS names, (SELECT max(updated_at) FROM inkoop_products) AS updated_at
  `);
  return result.rows[0];
}

// The whole name -> sales group table, as worked out from the products.
export async function replaceInkoopProductNames(names) {
  if (!pool) return 0;
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    await client.query("DELETE FROM inkoop_product_names");
    for (let index = 0; index < names.length; index += 5000) {
      const chunk = names.slice(index, index + 5000);
      await client.query(
        `INSERT INTO inkoop_product_names (name_key, sales_group, products, other_groups)
         SELECT k, g, p, o::jsonb FROM unnest($1::text[], $2::text[], $3::int[], $4::text[]) AS t(k, g, p, o)`,
        [chunk.map((row) => row.name_key), chunk.map((row) => row.sales_group), chunk.map((row) => row.products), chunk.map((row) => JSON.stringify(row.other_groups || []))],
      );
    }
    await client.query("COMMIT");
    return names.length;
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}

export async function getInkoopSalesGroupMap() {
  if (!pool) return [];
  const result = await pool.query("SELECT sales_group, main_group, updated_by, updated_at FROM inkoop_sales_group_map");
  return result.rows;
}

// main_group "" takes the hand-set group away (back to the suggestion).
export async function setInkoopSalesGroupMain(salesGroup, mainGroup, user = "") {
  if (!pool) return;
  if (!mainGroup) {
    await pool.query("DELETE FROM inkoop_sales_group_map WHERE sales_group = $1", [salesGroup]);
    return;
  }
  await pool.query(
    `INSERT INTO inkoop_sales_group_map (sales_group, main_group, updated_by) VALUES ($1, $2, $3)
     ON CONFLICT (sales_group) DO UPDATE SET main_group = EXCLUDED.main_group, updated_by = EXCLUDED.updated_by, updated_at = now()`,
    [salesGroup, mainGroup, user],
  );
}

// Places from the klant gegevens export: a field left empty in a later file
// keeps what was stored.
export async function saveInkoopCustomerPlaces(places) {
  if (!pool || !places?.length) return 0;
  const result = await pool.query(
    `
      INSERT INTO inkoop_customer_places (code, city, postcode, address, country, departement)
      SELECT * FROM unnest($1::text[], $2::text[], $3::text[], $4::text[], $5::text[], $6::text[])
      ON CONFLICT (code) DO UPDATE SET
        city = COALESCE(NULLIF(EXCLUDED.city, ''), inkoop_customer_places.city),
        postcode = COALESCE(NULLIF(EXCLUDED.postcode, ''), inkoop_customer_places.postcode),
        address = COALESCE(NULLIF(EXCLUDED.address, ''), inkoop_customer_places.address),
        country = COALESCE(NULLIF(EXCLUDED.country, ''), inkoop_customer_places.country),
        departement = COALESCE(NULLIF(EXCLUDED.departement, ''), inkoop_customer_places.departement),
        updated_at = now()
    `,
    [places.map((row) => row.code), places.map((row) => row.city || ""), places.map((row) => row.postcode || ""), places.map((row) => row.address || ""),
      places.map((row) => row.country || ""), places.map((row) => row.departement || "")],
  );
  return result.rowCount;
}

export async function getInkoopCustomerPlaces() {
  if (!pool) return [];
  const result = await pool.query("SELECT code, city, postcode, address, country, departement FROM inkoop_customer_places");
  return result.rows;
}

// The months that have dispatches (their first days), oldest first.
export async function getInkoopDispatchMonths() {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT DISTINCT to_char(date_trunc('month', erp_date), 'YYYY-MM-DD') AS month FROM inkoop_dispatch_lots WHERE erp_date IS NOT NULL ORDER BY 1`,
  );
  return result.rows.map((row) => row.month);
}

// A lot's group, first that is known: the sales list (its Partij: the
// Productgroep and Asrt), the VBN code of its invoice line (the group that
// VBN code's lots have in the sales list), its product name in the product
// export, else nothing (Connect's T decides). "src" says which; "level1" is
// the invoice line's FH account (001 / 002 / 003: VBN level 1 -- cut
// flowers, house plants, garden plants).
const INKOOP_LOT_GROUP_JOINS = `
  LEFT JOIN inkoop_erp_lines e ON e.lot = l.lot
  LEFT JOIN inkoop_lot_groups lg ON lg.lot = l.lot AND lg.product_group <> ''
  LEFT JOIN inkoop_lot_vbn lv ON lv.lot = l.lot
  LEFT JOIN inkoop_vbn_groups vg ON vg.vbn = lv.vbn
  LEFT JOIN inkoop_product_names n0 ON n0.name_key = lower(regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g'))
  LEFT JOIN inkoop_product_names n1 ON n0.name_key IS NULL
    AND n1.name_key = lower(btrim(regexp_replace(regexp_replace(btrim(COALESCE(l.description, '')), '\\s*\\([^)]*\\)\\s*$', ''), '\\s+', ' ', 'g')))
`;
const INKOOP_LOT_GROUP_SELECT = `
  COALESCE(lg.product_group, vg.product_group, n0.sales_group, n1.sales_group, '') AS sales_group,
  CASE WHEN lg.lot IS NOT NULL THEN 'list' WHEN vg.vbn IS NOT NULL THEN 'vbn' WHEN COALESCE(n0.sales_group, n1.sales_group) IS NOT NULL THEN 'name' ELSE '' END AS src,
  COALESCE(NULLIF(upper(btrim(lg.asrt)), ''), NULLIF(upper(btrim(vg.asrt)), ''), NULLIF(upper(btrim(e.raw->>'t')), ''), '') AS t,
  CASE lv.account WHEN '001' THEN '1' WHEN '002' THEN '2' WHEN '003' THEN '3' ELSE '' END AS level1,
  COALESCE(NULLIF(lg.hoofdgroep, ''), NULLIF(vg.hoofdgroep, ''), '') AS hoofdgroep
`;
const INKOOP_DISPATCH_PIECES = "CASE WHEN (d->>'pieces') ~ '^-?[0-9]+(\\.[0-9]+)?$' THEN (d->>'pieces')::numeric ELSE 0 END";

// ---- Sales list lines (extra info; never read by the comparison) ----------
export const INKOOP_SALES_LINE_COLUMNS = ["sale_date", "lot", "bedrijf", "type", "credit", "klant", "asrt", "artikelgroep", "productgroep", "omschrijving",
  "potmaat", "potsoort", "invoice", "quote_code", "intern_code", "fustcode", "kweker", "kweker_gln", "gr_article_code",
  "hoogte", "aantal", "per_unit", "stuks", "inkoop", "itotaal", "ink_incl", "iitotaal", "start_basis", "start_btotaal", "basis", "btotaal", "verkoop", "vtotaal"];
const INKOOP_SALES_NUMBER_COLUMNS = new Set(["hoogte", "aantal", "per_unit", "stuks", "inkoop", "itotaal", "ink_incl", "iitotaal", "start_basis", "start_btotaal", "basis", "btotaal", "verkoop", "vtotaal"]);

// An upload's lines (arrays in INKOOP_SALES_LINE_COLUMNS order) parked.
export async function stageInkoopSalesLines(uploadId, lines) {
  if (!pool || !lines?.length) return 0;
  await pool.query(
    "INSERT INTO inkoop_sales_lines_stage (upload_id, line) SELECT $1, x FROM unnest($2::jsonb[]) AS x",
    [uploadId, lines.map((line) => JSON.stringify(line))],
  );
  return lines.length;
}

export async function clearInkoopSalesStage(uploadId) {
  if (!pool) return;
  await pool.query("DELETE FROM inkoop_sales_lines_stage WHERE upload_id = $1", [uploadId]);
}

// The parked lines moved in, day by day: a day's stored lines are replaced
// by the file's -- unless the file has fewer than half of them (a part of a
// day: kept, reported). Other days are never touched.
export async function replaceInkoopSalesDaysFromStage(uploadId, sourceFile = "") {
  if (!pool) return { replaced: [], kept: [] };
  const days = (await pool.query(
    `SELECT line->>0 AS day, count(*)::int AS lines FROM inkoop_sales_lines_stage WHERE upload_id = $1 GROUP BY 1 ORDER BY 1`,
    [uploadId],
  )).rows;
  const replaced = [];
  const kept = [];
  const select = INKOOP_SALES_LINE_COLUMNS.map((column, index) => {
    const value = `line->${index}`;
    if (column === "sale_date") return `(line->>${index})::date`;
    if (column === "lot") return `CASE WHEN jsonb_typeof(${value}) = 'number' THEN (line->>${index})::bigint ELSE NULL END`;
    if (INKOOP_SALES_NUMBER_COLUMNS.has(column)) return `CASE WHEN jsonb_typeof(${value}) = 'number' THEN (line->>${index})::numeric ELSE NULL END`;
    return `COALESCE(line->>${index}, '')`;
  }).join(", ");
  for (const { day, lines } of days) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(day || "")) continue;
    const client = await pool.connect();
    try {
      await client.query("BEGIN");
      const stored = (await client.query("SELECT count(*)::int AS n FROM inkoop_sales_lines WHERE sale_date = $1::date", [day])).rows[0]?.n || 0;
      if (stored && lines < stored * 0.5) {
        await client.query("ROLLBACK");
        kept.push({ day, file: lines, stored });
        continue;
      }
      await client.query("DELETE FROM inkoop_sales_lines WHERE sale_date = $1::date", [day]);
      await client.query(
        `INSERT INTO inkoop_sales_lines (${INKOOP_SALES_LINE_COLUMNS.join(", ")}, source_file)
         SELECT ${select}, $3 FROM inkoop_sales_lines_stage WHERE upload_id = $1 AND line->>0 = $2`,
        [uploadId, day, sourceFile],
      );
      await client.query("COMMIT");
      replaced.push({ day, file: lines, stored });
    } catch (error) {
      await client.query("ROLLBACK").catch(() => {});
      throw error;
    } finally {
      client.release();
    }
  }
  return { replaced, kept };
}

// A 4-Attention invoice as read from its PDF: stored again as a whole when
// it is uploaded again (its lines replaced in one go).
export async function saveInkoopAttentionInvoice(parsed, fileName = "", userName = "") {
  if (!pool) throw new Error("Database is not configured");
  const number = String(parsed?.invoice_number || "").trim();
  if (!number) throw new Error("No invoice number on the PDF");
  const lines = Array.isArray(parsed?.lines) ? parsed.lines : [];
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    const before = (await client.query("SELECT 1 FROM inkoop_attention_invoices WHERE invoice_number = $1", [number])).rowCount > 0;
    await client.query(
      `INSERT INTO inkoop_attention_invoices (invoice_number, invoice_date, lines_total, base_total, vat_total, total, orders, lines, btw, file_name, uploaded_by, uploaded_at)
       VALUES ($1, $2::date, $3, $4, $5, $6, $7, $8, $9::jsonb, $10, $11, now())
       ON CONFLICT (invoice_number) DO UPDATE SET invoice_date = EXCLUDED.invoice_date, lines_total = EXCLUDED.lines_total, base_total = EXCLUDED.base_total,
         vat_total = EXCLUDED.vat_total, total = EXCLUDED.total, orders = EXCLUDED.orders, lines = EXCLUDED.lines, btw = EXCLUDED.btw,
         file_name = EXCLUDED.file_name, uploaded_by = EXCLUDED.uploaded_by, uploaded_at = now()`,
      [number, parsed.invoice_date || null, parsed.lines_total ?? null, parsed.base_total ?? null, parsed.vat_total ?? null, parsed.total ?? null,
        Number(parsed.orders) || 0, lines.length, JSON.stringify(parsed.btw || []), String(fileName || ""), String(userName || "")],
    );
    await client.query("DELETE FROM inkoop_attention_lines WHERE invoice_number = $1", [number]);
    if (lines.length) {
      await client.query(
        `INSERT INTO inkoop_attention_lines (invoice_number, line_no, order_date, order_number, klant, article, description, colour, pieces, price, total)
         SELECT $1, x.line_no, x.order_date::date, x.order_number, x.klant, x.article, x.description, x.colour, x.pieces, x.price, x.total
           FROM jsonb_to_recordset($2::jsonb) AS x(line_no int, order_date text, order_number text, klant text, article text, description text, colour text, pieces numeric, price numeric, total numeric)`,
        [number, JSON.stringify(lines.map((line, index) => ({
          line_no: Number(line.line_no) || index + 1, order_date: /^\d{4}-\d{2}-\d{2}$/.test(line.order_date || "") ? line.order_date : null,
          order_number: String(line.order_number || ""), klant: String(line.klant || ""), article: String(line.article || ""),
          description: String(line.description || ""), colour: String(line.colour || ""), pieces: Number(line.pieces), price: Number(line.price), total: Number(line.total),
        })))],
      );
    }
    await client.query("COMMIT");
    return { invoice_number: number, lines: lines.length, replaced: before };
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
}

export async function getInkoopAttentionInvoices() {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT invoice_number, to_char(invoice_date, 'YYYY-MM-DD') AS invoice_date, lines_total::float8 AS lines_total, base_total::float8 AS base_total,
       vat_total::float8 AS vat_total, total::float8 AS total, orders, lines, file_name, uploaded_by, uploaded_at,
       (SELECT to_char(min(order_date), 'YYYY-MM-DD') FROM inkoop_attention_lines l WHERE l.invoice_number = i.invoice_number) AS first_date,
       (SELECT to_char(max(order_date), 'YYYY-MM-DD') FROM inkoop_attention_lines l WHERE l.invoice_number = i.invoice_number) AS last_date
     FROM inkoop_attention_invoices i ORDER BY invoice_date DESC NULLS LAST, invoice_number DESC`,
  );
  return result.rows;
}

// Every stored 4-Attention line of the orders between these days.
export async function getInkoopAttentionLines(from, to) {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT l.invoice_number, l.line_no, to_char(l.order_date, 'YYYY-MM-DD') AS order_date, l.order_number, l.klant, l.article, l.description, l.colour,
       l.pieces::float8 AS pieces, l.price::float8 AS price, l.total::float8 AS total, to_char(i.invoice_date, 'YYYY-MM-DD') AS invoice_date
     FROM inkoop_attention_lines l JOIN inkoop_attention_invoices i USING (invoice_number)
     WHERE l.order_date BETWEEN $1::date AND $2::date ORDER BY i.invoice_date, l.invoice_number, l.line_no`,
    [from, to],
  );
  return result.rows;
}

// Radio & Alarm: the laptop's last full setup (one row).
export async function getRadioSnapshot() {
  if (!pool) return null;
  const result = await pool.query(`SELECT data, updated_at FROM radio_snapshot WHERE id = 1`);
  return result.rows[0] || null;
}

export async function saveRadioSnapshot(data) {
  if (!pool) return;
  await pool.query(
    `INSERT INTO radio_snapshot (id, data, updated_at) VALUES (1, $1::jsonb, now())
     ON CONFLICT (id) DO UPDATE SET data = EXCLUDED.data, updated_at = now()`,
    [JSON.stringify(data)],
  );
}

export async function getInkoopAttentionLinks() {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT invoice_number, line_no, lots, no_lot, note, created_by, created_at FROM inkoop_attention_links`,
  );
  return result.rows;
}

// One line's hand link (lots) or "no Connect lot" mark; a lot already
// linked by hand to another line is refused.
export async function saveInkoopAttentionLink({ invoiceNumber, lineNo, lots = [], noLot = false, note = "", userName = "" }) {
  if (!pool) throw new Error("Database is not configured");
  const list = [...new Set((lots || []).map((lot) => String(lot || "").trim()).filter((lot) => /^\d{1,18}$/.test(lot)))];
  if (!noLot && !list.length) throw new Error("Pick at least one Connect lot");
  const line = await pool.query("SELECT 1 FROM inkoop_attention_lines WHERE invoice_number = $1 AND line_no = $2", [invoiceNumber, lineNo]);
  if (!line.rowCount) throw new Error("No such invoice line");
  if (list.length) {
    const taken = await pool.query(
      `SELECT invoice_number, line_no, lot FROM inkoop_attention_links, unnest(lots) AS lot
        WHERE lot = ANY($1::text[]) AND NOT (invoice_number = $2 AND line_no = $3)`,
      [list, invoiceNumber, lineNo],
    );
    if (taken.rowCount) {
      throw new Error(`Lot ${taken.rows[0].lot} is already linked by hand to line ${taken.rows[0].line_no} of ${taken.rows[0].invoice_number}`);
    }
  }
  await pool.query(
    `INSERT INTO inkoop_attention_links (invoice_number, line_no, lots, no_lot, note, created_by, created_at)
     VALUES ($1, $2, $3::text[], $4, $5, $6, now())
     ON CONFLICT (invoice_number, line_no) DO UPDATE SET lots = EXCLUDED.lots, no_lot = EXCLUDED.no_lot, note = EXCLUDED.note,
       created_by = EXCLUDED.created_by, created_at = now()`,
    [invoiceNumber, lineNo, noLot ? [] : list, Boolean(noLot), String(note || ""), String(userName || "")],
  );
  return { invoice_number: invoiceNumber, line_no: lineNo, lots: noLot ? [] : list, no_lot: Boolean(noLot) };
}

export async function deleteInkoopAttentionLink(invoiceNumber, lineNo) {
  if (!pool) throw new Error("Database is not configured");
  const result = await pool.query("DELETE FROM inkoop_attention_links WHERE invoice_number = $1 AND line_no = $2", [invoiceNumber, lineNo]);
  return result.rowCount;
}

// Connect's lots of these supplier codes between these days, with what the
// comparison made of them (list / invoice) -- read only.
export async function getInkoopConnectLotsOfSuppliers(codes, from, to) {
  if (!pool || !codes?.length) return [];
  const result = await pool.query(
    `SELECT e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date, trim(e.suppl) AS suppl, trim(e.transp) AS transp, trim(e.pav) AS pav,
       trim(e.description) AS description, e.pieces::float8 AS pieces, e.price::float8 AS price, e.t_price::float8 AS t_price, trim(coalesce(e.raw->>'t', '')) AS t,
       m.list AS match_list, m.invoice_number AS match_invoice
     FROM inkoop_erp_lines e
     LEFT JOIN LATERAL (SELECT list, invoice_number FROM inkoop_match_lots ml WHERE ml.lot = e.lot::text ORDER BY match_date DESC LIMIT 1) m ON true
     WHERE upper(trim(e.suppl)) = ANY($1::text[]) AND e.erp_date BETWEEN $2::date AND $3::date
     ORDER BY e.erp_date, e.lot`,
    [codes.map((code) => String(code).trim().toUpperCase()), from, to],
  );
  return result.rows;
}

// Per lot (the lots of these days) what most of its stored lines say.
export async function refreshInkoopLotSales(days) {
  if (!pool || !days?.length) return 0;
  const result = await pool.query(
    `
      WITH lots AS (SELECT DISTINCT lot FROM inkoop_sales_lines WHERE sale_date = ANY($1::date[]) AND lot IS NOT NULL)
      INSERT INTO inkoop_lot_sales (lot, kweker, kweker_gln, omschrijving, productgroep, artikelgroep, asrt, hoogte, potmaat, fustcode,
        quote_codes, gr_article_code, first_date, last_date, lines, stuks, updated_at)
      SELECT s.lot,
        COALESCE(mode() WITHIN GROUP (ORDER BY s.kweker) FILTER (WHERE s.kweker <> ''), ''),
        COALESCE(mode() WITHIN GROUP (ORDER BY s.kweker_gln) FILTER (WHERE s.kweker_gln <> ''), ''),
        COALESCE(mode() WITHIN GROUP (ORDER BY s.omschrijving) FILTER (WHERE s.omschrijving <> ''), ''),
        COALESCE(mode() WITHIN GROUP (ORDER BY s.productgroep) FILTER (WHERE s.productgroep <> ''), ''),
        COALESCE(mode() WITHIN GROUP (ORDER BY s.artikelgroep) FILTER (WHERE s.artikelgroep <> ''), ''),
        COALESCE(mode() WITHIN GROUP (ORDER BY s.asrt) FILTER (WHERE s.asrt <> ''), ''),
        mode() WITHIN GROUP (ORDER BY s.hoogte) FILTER (WHERE s.hoogte IS NOT NULL),
        COALESCE(mode() WITHIN GROUP (ORDER BY s.potmaat) FILTER (WHERE s.potmaat <> ''), ''),
        COALESCE(mode() WITHIN GROUP (ORDER BY s.fustcode) FILTER (WHERE s.fustcode <> ''), ''),
        COALESCE(array_agg(DISTINCT s.quote_code) FILTER (WHERE s.quote_code <> ''), '{}'),
        COALESCE(mode() WITHIN GROUP (ORDER BY s.gr_article_code) FILTER (WHERE s.gr_article_code <> ''), ''),
        min(s.sale_date), max(s.sale_date), count(*)::int, sum(s.stuks), now()
      FROM inkoop_sales_lines s JOIN lots USING (lot)
      GROUP BY s.lot
      ON CONFLICT (lot) DO UPDATE SET kweker = EXCLUDED.kweker, kweker_gln = EXCLUDED.kweker_gln, omschrijving = EXCLUDED.omschrijving,
        productgroep = EXCLUDED.productgroep, artikelgroep = EXCLUDED.artikelgroep, asrt = EXCLUDED.asrt, hoogte = EXCLUDED.hoogte,
        potmaat = EXCLUDED.potmaat, fustcode = EXCLUDED.fustcode, quote_codes = EXCLUDED.quote_codes, gr_article_code = EXCLUDED.gr_article_code,
        first_date = EXCLUDED.first_date, last_date = EXCLUDED.last_date, lines = EXCLUDED.lines, stuks = EXCLUDED.stuks, updated_at = now()
    `,
    [days],
  );
  return result.rowCount;
}

// The sales list's info of these lots (display only).
export async function getInkoopLotSales(lots) {
  const list = [...new Set((lots || []).map((lot) => String(lot || "").trim()).filter((lot) => /^\d{1,18}$/.test(lot)))];
  if (!pool || !list.length) return [];
  const result = await pool.query(
    `SELECT lot::text AS lot, kweker, kweker_gln, omschrijving, productgroep, artikelgroep, asrt, hoogte::float8 AS hoogte, potmaat, fustcode,
       quote_codes, gr_article_code, to_char(first_date, 'YYYY-MM-DD') AS first_date, to_char(last_date, 'YYYY-MM-DD') AS last_date, lines, stuks::float8 AS stuks
     FROM inkoop_lot_sales WHERE lot = ANY($1::bigint[])`,
    [list],
  );
  return result.rows;
}

export async function getInkoopSalesLinesStatus() {
  if (!pool) return null;
  const result = await pool.query(
    `SELECT count(*)::int AS lines, to_char(min(sale_date), 'YYYY-MM-DD') AS first_date, to_char(max(sale_date), 'YYYY-MM-DD') AS last_date,
       (SELECT count(*)::int FROM inkoop_lot_sales) AS lots
     FROM inkoop_sales_lines`,
  );
  return result.rows[0] || null;
}

// Klant inzicht › vs last year: the sales list's pieces per customer, month
// and product (Asrt, Productgroep, Omschrijving) in [from, to] and in the
// same days a year earlier -- both years from the same source, so they
// compare like for like. `year` 0 = the period, 1 = a year before; `month`
// is the period's own month ("2026-11" also for the line of 2025-11).
// Stuks, else Aantal x A/E (credit lines count negative as the list has
// them). Customer codes as the sales list writes them, upper-cased.
export async function getInkoopSalesYoyRows({ from, to }) {
  if (!pool || !from || !to) return [];
  const result = await pool.query(
    `
      SELECT CASE WHEN sale_date >= $1::date THEN 0 ELSE 1 END AS year,
        to_char(CASE WHEN sale_date >= $1::date THEN sale_date ELSE (sale_date + interval '1 year')::date END, 'YYYY-MM') AS month,
        upper(trim(klant)) AS klant, upper(trim(asrt)) AS asrt, productgroep, omschrijving,
        sum(COALESCE(stuks, aantal * per_unit, aantal, 0))::float8 AS pieces,
        -- What we paid: the line's Itotaal (inkoop x stuks), else Inkoop x Stuks.
        sum(COALESCE(itotaal, inkoop * COALESCE(stuks, aantal * per_unit, aantal), 0))::float8 AS value,
        count(*)::int AS lines
      FROM inkoop_sales_lines
      WHERE (sale_date BETWEEN $1::date AND $2::date)
         OR (sale_date BETWEEN ($1::date - interval '1 year')::date AND ($2::date - interval '1 year')::date)
      GROUP BY 1, 2, 3, 4, 5, 6
    `,
    [from, to],
  );
  return result.rows;
}

// The sales list's lots (Partij -> Productgroep, Asrt), merged in.
export async function saveInkoopLotGroups(lots) {
  if (!pool || !lots?.length) return 0;
  let saved = 0;
  for (let index = 0; index < lots.length; index += 5000) {
    const chunk = lots.slice(index, index + 5000);
    const result = await pool.query(
      `
        INSERT INTO inkoop_lot_groups (lot, product_group, group_id, asrt, description, first_date, lines)
        SELECT * FROM unnest($1::bigint[], $2::text[], $3::text[], $4::text[], $5::text[], $6::date[], $7::int[])
        ON CONFLICT (lot) DO UPDATE SET product_group = EXCLUDED.product_group, group_id = EXCLUDED.group_id, asrt = EXCLUDED.asrt,
          description = EXCLUDED.description, first_date = LEAST(inkoop_lot_groups.first_date, EXCLUDED.first_date),
          lines = GREATEST(inkoop_lot_groups.lines, EXCLUDED.lines), updated_at = now()
      `,
      [chunk.map((row) => row.lot), chunk.map((row) => row.product_group || ""), chunk.map((row) => row.group_id || ""), chunk.map((row) => row.asrt || ""),
        chunk.map((row) => row.description || ""), chunk.map((row) => (/^[0-9]{4}-[0-9]{2}-[0-9]{2}$/.test(row.date || "") ? row.date : null)), chunk.map((row) => Number(row.lines) || 0)],
    );
    saved += result.rowCount;
  }
  return saved;
}

// Each matched lot's invoice VBN code and FH account, from the stored match
// rows (a pool's "A+B" gives each lot the line's code), and then each VBN
// code's group: the Productgroep most of its lots have in the sales list.
export async function refreshInkoopLotVbn() {
  if (!pool) return { lots: 0, vbn: 0 };
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    await client.query("DELETE FROM inkoop_lot_vbn");
    const lots = await client.query(`
      INSERT INTO inkoop_lot_vbn (lot, vbn, account)
      SELECT DISTINCT ON (x.lot) x.lot, x.vbn, x.account
        FROM (
          SELECT btrim(part)::bigint AS lot, NULLIF(btrim(il.raw->>'vbn_code'), '') AS vbn, COALESCE(NULLIF(btrim(il.raw->>'account_id'), ''), '') AS account, m.match_date
            FROM inkoop_match_rows m
            CROSS JOIN LATERAL unnest(string_to_array(m.lot, '+')) AS part
            JOIN inkoop_invoice_lines il ON il.invoice_number = m.invoice_number
              AND regexp_replace(btrim(COALESCE(il.description, '')), '\\s+', ' ', 'g') = m.description
              AND il.quantity = m.invoice_quantity AND il.total = m.invoice_total
           WHERE m.list IN ('matched_ok', 'matched_mismatch') AND btrim(part) ~ '^[0-9]{1,18}$'
        ) x
       WHERE x.vbn IS NOT NULL
       ORDER BY x.lot, x.match_date DESC
    `);
    await client.query("DELETE FROM inkoop_vbn_groups");
    const vbn = await client.query(`
      INSERT INTO inkoop_vbn_groups (vbn, product_group, asrt, lots, share)
      SELECT vbn, product_group, asrt, lots, round(lots::numeric / total, 3)
        FROM (
          SELECT v.vbn, g.product_group, g.asrt, count(*)::int AS lots,
                 sum(count(*)) OVER (PARTITION BY v.vbn) AS total,
                 row_number() OVER (PARTITION BY v.vbn ORDER BY count(*) DESC, g.product_group) AS rank
            FROM inkoop_lot_vbn v
            JOIN inkoop_lot_groups g ON g.lot = v.lot AND g.product_group <> ''
           GROUP BY v.vbn, g.product_group, g.asrt
        ) ranked
       WHERE rank = 1
    `);
    // ... and the Hoofdgroep most of its lots have (a lot not in the sales
    // list finds its Hoofdgroep by its invoice too).
    await client.query(`
      UPDATE inkoop_vbn_groups vg SET hoofdgroep = h.hoofdgroep
        FROM (
          SELECT DISTINCT ON (v.vbn) v.vbn, g.hoofdgroep
            FROM inkoop_lot_vbn v
            JOIN inkoop_lot_groups g ON g.lot = v.lot AND g.hoofdgroep <> ''
           GROUP BY v.vbn, g.hoofdgroep
           ORDER BY v.vbn, count(*) DESC, g.hoofdgroep
        ) h
       WHERE h.vbn = vg.vbn
    `);
    await client.query("COMMIT");
    return { lots: lots.rowCount, vbn: vbn.rowCount };
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}

export async function getInkoopLotGroupCounts() {
  if (!pool) return { list_lots: 0, list_groups: 0, vbn_lots: 0, vbn_codes: 0, list_updated_at: null };
  const result = await pool.query(`
    SELECT (SELECT count(*)::int FROM inkoop_lot_groups) AS list_lots, (SELECT count(DISTINCT product_group)::int FROM inkoop_lot_groups) AS list_groups,
           (SELECT max(updated_at) FROM inkoop_lot_groups) AS list_updated_at,
           (SELECT count(*)::int FROM inkoop_lot_vbn) AS vbn_lots, (SELECT count(*)::int FROM inkoop_vbn_groups) AS vbn_codes,
           (SELECT count(*)::int FROM inkoop_lot_groups WHERE hoofdgroep <> '') AS hoofd_lots,
           (SELECT count(DISTINCT hoofdgroep)::int FROM inkoop_lot_groups WHERE hoofdgroep <> '') AS hoofd_groups,
           (SELECT count(*)::int FROM inkoop_hoofdgroep_terms) AS hoofd_terms,
           (SELECT max(updated_at) FROM inkoop_hoofdgroep_terms) AS hoofd_terms_updated_at
  `);
  return result.rows[0];
}

// The Hoofdgroep mapping (our Product_mapping.xlsx: Zoekterm -> Product ->
// Hoofdgroep), merged on each upload -- a zoekterm uploaded again takes its
// new product / hoofdgroep, nothing is wiped.
export async function saveInkoopHoofdgroepTerms(terms) {
  if (!pool || !terms?.length) return 0;
  const result = await pool.query(
    `
      INSERT INTO inkoop_hoofdgroep_terms (term, product, hoofdgroep)
      SELECT * FROM unnest($1::text[], $2::text[], $3::text[])
      ON CONFLICT (term) DO UPDATE SET product = EXCLUDED.product, hoofdgroep = EXCLUDED.hoofdgroep, updated_at = now()
    `,
    [terms.map((row) => row.term), terms.map((row) => row.product || ""), terms.map((row) => row.hoofdgroep)],
  );
  return result.rowCount;
}

export async function getInkoopHoofdgroepTerms() {
  if (!pool) return [];
  const result = await pool.query("SELECT term, product, hoofdgroep FROM inkoop_hoofdgroep_terms");
  return result.rows;
}

// ---- Manage Hoofdgroepen (by hand) -----------------------------------------
// The groups with a note / made by hand (the others exist by their terms).
export async function getInkoopHoofdgroepList() {
  if (!pool) return [];
  const result = await pool.query("SELECT name, note FROM inkoop_hoofdgroepen ORDER BY name");
  return result.rows;
}

export async function saveInkoopHoofdgroep(name, note = null) {
  if (!pool) return;
  await pool.query(
    `INSERT INTO inkoop_hoofdgroepen (name, note) VALUES ($1, COALESCE($2, ''))
     ON CONFLICT (name) DO UPDATE SET note = COALESCE($2, inkoop_hoofdgroepen.note), updated_at = now()`,
    [name, note],
  );
}

// A Hoofdgroep renamed: its terms, its note, and the lots that have it (the
// months follow in the rebuild). An existing name: the two are merged.
export async function renameInkoopHoofdgroep(from, to) {
  if (!pool) return 0;
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    const terms = await client.query("UPDATE inkoop_hoofdgroep_terms SET hoofdgroep = $2, updated_at = now() WHERE hoofdgroep = $1", [from, to]);
    const old = await client.query("DELETE FROM inkoop_hoofdgroepen WHERE name = $1 RETURNING note", [from]);
    await client.query(
      `INSERT INTO inkoop_hoofdgroepen (name, note) VALUES ($1, $2)
       ON CONFLICT (name) DO UPDATE SET note = CASE WHEN inkoop_hoofdgroepen.note = '' THEN EXCLUDED.note ELSE inkoop_hoofdgroepen.note END, updated_at = now()`,
      [to, old.rows[0]?.note || ""],
    );
    await client.query("UPDATE inkoop_lot_groups SET hoofdgroep = $2 WHERE hoofdgroep = $1", [from, to]);
    await client.query("UPDATE inkoop_vbn_groups SET hoofdgroep = $2 WHERE hoofdgroep = $1", [from, to]);
    await client.query("COMMIT");
    return terms.rowCount;
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}

// A group without terms can be removed (one with terms: move them first).
export async function deleteInkoopHoofdgroep(name) {
  if (!pool) return 0;
  const used = await pool.query("SELECT count(*)::int AS count FROM inkoop_hoofdgroep_terms WHERE hoofdgroep = $1", [name]);
  if (used.rows[0].count) throw new Error(`${name} still has ${used.rows[0].count} zoekterm(en) -- move them first`);
  const result = await pool.query("DELETE FROM inkoop_hoofdgroepen WHERE name = $1", [name]);
  return result.rowCount;
}

export async function moveInkoopHoofdgroepTerms(terms, to) {
  if (!pool || !terms?.length) return 0;
  const result = await pool.query("UPDATE inkoop_hoofdgroep_terms SET hoofdgroep = $2, updated_at = now() WHERE term = ANY($1::text[])", [terms, to]);
  return result.rowCount;
}

// A zoekterm added or edited (a new spelling replaces the old one).
export async function saveInkoopHoofdgroepTerm({ oldTerm = "", term, product = "", hoofdgroep }) {
  if (!pool) return;
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    if (oldTerm && oldTerm !== term) await client.query("DELETE FROM inkoop_hoofdgroep_terms WHERE term = $1", [oldTerm]);
    await client.query(
      `INSERT INTO inkoop_hoofdgroep_terms (term, product, hoofdgroep) VALUES ($1, $2, $3)
       ON CONFLICT (term) DO UPDATE SET product = EXCLUDED.product, hoofdgroep = EXCLUDED.hoofdgroep, updated_at = now()`,
      [term, product, hoofdgroep],
    );
    await client.query("COMMIT");
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}

export async function deleteInkoopHoofdgroepTerm(term) {
  if (!pool) return 0;
  const result = await pool.query("DELETE FROM inkoop_hoofdgroep_terms WHERE term = $1 RETURNING term, product, hoofdgroep", [term]);
  return result.rows[0] || null;
}

export async function logInkoopHoofdgroepChange(userName, action, detail) {
  if (!pool) return;
  await pool.query("INSERT INTO inkoop_hoofdgroep_log (user_name, action, detail) VALUES ($1, $2, $3)", [userName || "", action, JSON.stringify(detail || {})]);
}

export async function getInkoopHoofdgroepLog(limit = 40) {
  if (!pool) return [];
  const result = await pool.query("SELECT at, user_name, action, detail FROM inkoop_hoofdgroep_log ORDER BY id DESC LIMIT $1", [limit]);
  return result.rows;
}

// The dispatched pieces whose month row has no Hoofdgroep from its lot / VBN
// code, per sales group (the page matches the name route itself).
export async function getInkoopCustomerMonthUnlinked() {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT sales_group, t, level1, sum(pieces)::float8 AS pieces, sum(value)::float8 AS value, count(DISTINCT customer_code)::int AS customers
       FROM inkoop_customer_month
      WHERE hoofdgroep = '' AND upper(t) NOT IN ('P', 'A')
      GROUP BY sales_group, t, level1`,
  );
  return result.rows;
}

// Every sales-list lot with what its Hoofdgroep is worked out from.
export async function getInkoopLotGroupTexts() {
  if (!pool) return [];
  const result = await pool.query("SELECT lot::text AS lot, description, product_group, asrt, hoofdgroep FROM inkoop_lot_groups");
  return result.rows;
}

// The lots whose Hoofdgroep changed (lot, hoofdgroep).
export async function updateInkoopLotHoofdgroepen(changes) {
  if (!pool || !changes?.length) return 0;
  let updated = 0;
  for (let index = 0; index < changes.length; index += 10000) {
    const chunk = changes.slice(index, index + 10000);
    const result = await pool.query(
      `UPDATE inkoop_lot_groups g SET hoofdgroep = c.hoofdgroep
         FROM unnest($1::bigint[], $2::text[]) AS c(lot, hoofdgroep)
        WHERE g.lot = c.lot AND g.hoofdgroep IS DISTINCT FROM c.hoofdgroep`,
      [chunk.map((row) => row.lot), chunk.map((row) => row.hoofdgroep)],
    );
    updated += result.rowCount;
  }
  return updated;
}

// The sales-list lots without a Hoofdgroep yet: per Productgroep, its lots
// and sales lines and a few of its names -- what to add to the mapping.
export async function getInkoopHoofdgroepGaps(limit = 60) {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT product_group, asrt, count(*)::int AS lots, sum(lines)::int AS lines,
            (array_agg(DISTINCT description ORDER BY description))[1:4] AS examples
       FROM inkoop_lot_groups
      WHERE hoofdgroep = '' AND product_group <> ''
      GROUP BY product_group, asrt
      ORDER BY sum(lines) DESC
      LIMIT $1`,
    [limit],
  );
  return result.rows;
}

// Is the month table empty while there are dispatches (a new key emptied
// it)? Then it is worked out again at start.
export async function isInkoopCustomerMonthEmpty() {
  if (!pool) return false;
  const result = await pool.query("SELECT NOT EXISTS (SELECT 1 FROM inkoop_customer_month) AND EXISTS (SELECT 1 FROM inkoop_dispatch_lots) AS empty");
  return Boolean(result.rows[0]?.empty);
}

// One month of inkoop_customer_month worked out again from the dispatches:
// per customer, the lot's group (see INKOOP_LOT_GROUP_SELECT) and its T; the
// value is the lot's total for the pieces dispatched. Lots of the codes in
// excludedCodes (internal moves) are left out.
export async function rebuildInkoopCustomerMonth(month, excludedCodes = []) {
  if (!pool) return 0;
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    await client.query("DELETE FROM inkoop_customer_month WHERE month = $1::date", [month]);
    const result = await client.query(
      `
        INSERT INTO inkoop_customer_month (month, customer_code, sales_group, t, src, level1, hoofdgroep, pieces, value, lots, min_price, max_price)
        SELECT $1::date, x.code, x.sales_group, x.t, x.src, x.level1, x.hoofdgroep, sum(x.pieces), round(sum(x.value), 2), count(DISTINCT x.lot), min(x.price) FILTER (WHERE x.price > 0), max(x.price)
          FROM (
            SELECT l.lot, upper(btrim(d->>'code')) AS code, ${INKOOP_LOT_GROUP_SELECT},
                   ${INKOOP_DISPATCH_PIECES} AS pieces,
                   CASE WHEN l.pieces > 0 THEN COALESCE(l.t_price, 0) * ${INKOOP_DISPATCH_PIECES} / l.pieces ELSE 0 END AS value,
                   l.price
              FROM inkoop_dispatch_lots l
              CROSS JOIN LATERAL jsonb_array_elements(l.dispatches) d
              ${INKOOP_LOT_GROUP_JOINS}
             WHERE l.erp_date >= $1::date AND l.erp_date < ($1::date + interval '1 month')
               AND NOT (upper(btrim(COALESCE(l.suppl, ''))) = ANY($2::text[]))
               AND btrim(COALESCE(d->>'code', '')) <> ''
          ) x
         GROUP BY x.code, x.sales_group, x.t, x.src, x.level1, x.hoofdgroep
      `,
      [month, excludedCodes.map((code) => String(code).toUpperCase())],
    );
    await client.query("COMMIT");
    return result.rowCount;
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}

// The month figures of a period (first days of months), optionally of one
// customer.
export async function getInkoopCustomerMonthRows({ from, to, code = "" } = {}) {
  if (!pool) return [];
  const params = [from, to];
  let where = "month >= $1::date AND month <= $2::date";
  if (code) { params.push(code.toUpperCase()); where += ` AND customer_code = $${params.length}`; }
  const result = await pool.query(
    `SELECT to_char(month, 'YYYY-MM') AS month, customer_code, sales_group, t, src, level1, hoofdgroep, pieces::float8 AS pieces, value::float8 AS value, lots,
            min_price::float8 AS min_price, max_price::float8 AS max_price
       FROM inkoop_customer_month WHERE ${where}`,
    params,
  );
  return result.rows;
}

// One customer's lots of a period (its products and days), newest first.
export async function getInkoopCustomerLots({ code, from, to, limit = 3000 } = {}) {
  if (!pool || !code) return [];
  const result = await pool.query(
    `
      SELECT x.lot::text AS lot, to_char(x.erp_date, 'YYYY-MM-DD') AS date, x.description, x.suppl, x.sales_group, x.src, x.t, x.level1, x.hoofdgroep,
             x.price::float8 AS price, x.lot_pieces::float8 AS lot_pieces, x.lot_value::float8 AS lot_value, sum(x.pieces)::float8 AS pieces
        FROM (
          SELECT l.lot, l.erp_date, btrim(COALESCE(l.description, '')) AS description, btrim(COALESCE(l.suppl, '')) AS suppl, ${INKOOP_LOT_GROUP_SELECT},
                 l.price, l.pieces AS lot_pieces, l.t_price AS lot_value, ${INKOOP_DISPATCH_PIECES} AS pieces
            FROM inkoop_dispatch_lots l
            CROSS JOIN LATERAL jsonb_array_elements(l.dispatches) d
            ${INKOOP_LOT_GROUP_JOINS}
           WHERE l.erp_date >= $2::date AND l.erp_date <= $3::date AND upper(btrim(d->>'code')) = $1
        ) x
       GROUP BY x.lot, x.erp_date, x.description, x.suppl, x.sales_group, x.src, x.t, x.level1, x.hoofdgroep, x.price, x.lot_pieces, x.lot_value
       ORDER BY x.erp_date DESC, x.lot DESC
       LIMIT $4
    `,
    [code.toUpperCase(), from, to, limit],
  );
  return result.rows;
}

// The groups with the pieces dispatched under each (all months), per T and
// where the group came from -- Settings' group table.
export async function getInkoopSalesGroupTotals() {
  if (!pool) return [];
  const result = await pool.query(
    "SELECT sales_group, t, src, sum(pieces)::float8 AS pieces FROM inkoop_customer_month GROUP BY sales_group, t, src",
  );
  return result.rows;
}

export async function getInkoopDispatchLotsByLots(lotNumbers) {
  if (!pool || !Array.isArray(lotNumbers) || !lotNumbers.length) {
    return [];
  }
  const validLots = [...new Set(lotNumbers.map((lot) => numberOrNull(lot)).filter((lot) => lot !== null))];
  if (!validLots.length) {
    return [];
  }
  const result = await pool.query(
    `
      SELECT lot, erp_date, pav, suppl, description, pieces, price, t_price, dispatches
      FROM inkoop_dispatch_lots
      WHERE lot = ANY($1::bigint[])
    `,
    [validLots],
  );
  return result.rows;
}

export async function upsertShelfCountRow(row) {
  if (!pool || !row?.customer_reference || !row?.nightly_run_date) {
    return null;
  }
  const result = await pool.query(
    `
      INSERT INTO shelf_counts (
        customer_reference, nightly_run_date, drive_folder_name, trolley_count, photo_count, shelf_count,
        level_count, confidence, expected_average, deviation, extension_count, extension_expected,
        extension_deviation, status, model_version, job_id, error_text, processed_at, per_trolley, trained_model, expected_trolleys, combined_into
      )
      VALUES ($1, $2::date, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12, $13, $14, $15, $16, $17, $18::timestamptz, $19::jsonb, $20::jsonb, $21, $22)
      ON CONFLICT (customer_reference, nightly_run_date) DO UPDATE SET
        drive_folder_name = COALESCE(NULLIF(EXCLUDED.drive_folder_name, ''), shelf_counts.drive_folder_name),
        trolley_count = COALESCE(NULLIF(EXCLUDED.trolley_count, 0), shelf_counts.trolley_count),
        photo_count = COALESCE(NULLIF(EXCLUDED.photo_count, 0), shelf_counts.photo_count),
        shelf_count = COALESCE(EXCLUDED.shelf_count, shelf_counts.shelf_count),
        level_count = COALESCE(EXCLUDED.level_count, shelf_counts.level_count),
        confidence = COALESCE(EXCLUDED.confidence, shelf_counts.confidence),
        expected_average = COALESCE(EXCLUDED.expected_average, shelf_counts.expected_average),
        deviation = COALESCE(EXCLUDED.deviation, shelf_counts.deviation),
        extension_count = COALESCE(EXCLUDED.extension_count, shelf_counts.extension_count),
        extension_expected = COALESCE(EXCLUDED.extension_expected, shelf_counts.extension_expected),
        extension_deviation = COALESCE(EXCLUDED.extension_deviation, shelf_counts.extension_deviation),
        status = EXCLUDED.status,
        model_version = COALESCE(NULLIF(EXCLUDED.model_version, ''), shelf_counts.model_version),
        job_id = COALESCE(NULLIF(EXCLUDED.job_id, ''), shelf_counts.job_id),
        error_text = EXCLUDED.error_text,
        processed_at = COALESCE(EXCLUDED.processed_at, shelf_counts.processed_at),
        per_trolley = COALESCE(EXCLUDED.per_trolley, shelf_counts.per_trolley),
        trained_model = COALESCE(EXCLUDED.trained_model, shelf_counts.trained_model),
        expected_trolleys = COALESCE(EXCLUDED.expected_trolleys, shelf_counts.expected_trolleys),
        combined_into = COALESCE(NULLIF(EXCLUDED.combined_into, ''), shelf_counts.combined_into),
        updated_at = now()
      RETURNING *
    `,
    [
      row.customer_reference,
      row.nightly_run_date,
      row.drive_folder_name || "",
      numberOrNull(row.trolley_count) || 0,
      numberOrNull(row.photo_count) || 0,
      numberOrNull(row.shelf_count),
      numberOrNull(row.level_count),
      numberOrNull(row.confidence),
      numberOrNull(row.expected_average),
      numberOrNull(row.deviation),
      numberOrNull(row.extension_count),
      numberOrNull(row.extension_expected),
      numberOrNull(row.extension_deviation),
      row.status || "pending",
      row.model_version || "",
      row.job_id || "",
      row.error_text || "",
      row.processed_at || null,
      Array.isArray(row.per_trolley) ? JSON.stringify(row.per_trolley) : null,
      row.trained_model && typeof row.trained_model === "object" ? JSON.stringify(row.trained_model) : null,
      numberOrNull(row.expected_trolleys),
      row.combined_into || "",
    ],
  );
  return result.rows?.[0] || null;
}

// Writes the Fust Planning expectations exactly as given -- a value Fust
// doesn't have (null) is cleared, not kept. upsertShelfCountRow COALESCEs,
// which left an old value standing (confirmed: "Fust shelves" kept showing
// the trolley count from before the DC/DCS fix when DCS was empty).
export async function setShelfCountExpectations(customerReference, date, values) {
  if (!pool || !customerReference || !date) {
    return;
  }
  await pool.query(
    `
      UPDATE shelf_counts
      SET expected_average = $3, deviation = $4, extension_expected = $5, extension_deviation = $6,
          expected_trolleys = $7, updated_at = now()
      WHERE customer_reference = $1 AND nightly_run_date = $2::date
    `,
    [
      customerReference,
      date,
      numberOrNull(values.expected_average),
      numberOrNull(values.deviation),
      numberOrNull(values.extension_expected),
      numberOrNull(values.extension_deviation),
      numberOrNull(values.expected_trolleys),
    ],
  );
}

export async function getShelfCountsForDate(date) {
  if (!pool || !date) {
    return [];
  }
  const result = await pool.query(
    "SELECT * FROM shelf_counts WHERE nightly_run_date = $1::date ORDER BY customer_reference",
    [date],
  );
  return result.rows;
}

// Feeds the training pipeline's dataset-collection script (shelf-training/
// data/collect.py) -- a standalone tool run on the GPU PC, kept as an HTTP
// client of shadow-app rather than a second thing with direct Postgres
// credentials, the same way the pollers never touch the database directly
// either. statusFilter narrows to specific statuses (e.g. ["needs_review"]
// for the "hard cases" priority tier); omitted, it returns every status.
export async function getShelfCountsInRange({ from, to, statusFilter } = {}) {
  if (!pool || !from || !to) {
    return [];
  }
  const statuses = Array.isArray(statusFilter) && statusFilter.length ? statusFilter : null;
  const result = await pool.query(
    `
      SELECT * FROM shelf_counts
      WHERE nightly_run_date >= $1::date AND nightly_run_date <= $2::date
        AND ($3::text[] IS NULL OR status = ANY($3::text[]))
      ORDER BY nightly_run_date, customer_reference
    `,
    [from, to, statuses],
  );
  return result.rows;
}

export async function upsertShelfCountNightlyRun(run) {
  if (!pool || !run?.run_date) {
    return null;
  }
  const result = await pool.query(
    `
      INSERT INTO shelf_count_nightly_runs (run_date, status, totals, issues, started_at, completed_at)
      VALUES ($1::date, $2, $3::jsonb, $4::jsonb, COALESCE($5::timestamptz, now()), $6::timestamptz)
      ON CONFLICT (run_date) DO UPDATE SET
        status = EXCLUDED.status,
        -- Merged, not replaced: the trigger only writes its own keys
        -- (checked/missing_photos/unmatched_folder) while finished jobs
        -- increment ok/needs_review/failed concurrently -- replacing used to
        -- wipe those. reset_totals (a fresh/explicit re-run) starts over.
        totals = CASE WHEN $7 THEN EXCLUDED.totals
                      ELSE COALESCE(shelf_count_nightly_runs.totals, '{}'::jsonb) || EXCLUDED.totals END,
        issues = EXCLUDED.issues,
        started_at = CASE WHEN $7 THEN EXCLUDED.started_at ELSE shelf_count_nightly_runs.started_at END,
        completed_at = COALESCE(EXCLUDED.completed_at, shelf_count_nightly_runs.completed_at),
        updated_at = now()
      RETURNING *
    `,
    [
      run.run_date,
      run.status || "running",
      JSON.stringify(run.totals && typeof run.totals === "object" ? run.totals : {}),
      JSON.stringify(Array.isArray(run.issues) ? run.issues : []),
      run.started_at || null,
      run.completed_at || null,
      run.reset_totals === true,
    ],
  );
  return result.rows?.[0] || null;
}

// Runs still marked "running" -- the watchdog resumes any whose updated_at
// (bumped after every reference the trigger handles) has gone quiet, i.e.
// the server crashed or restarted mid-run.
export async function getRunningShelfCountNightlyRuns() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(
    "SELECT to_char(run_date, 'YYYY-MM-DD') AS run_date, status, started_at, updated_at FROM shelf_count_nightly_runs WHERE status = 'running' ORDER BY run_date DESC",
  );
  return result.rows;
}

export async function getShelfCountNightlyRun(date) {
  if (!pool || !date) {
    return null;
  }
  const result = await pool.query("SELECT * FROM shelf_count_nightly_runs WHERE run_date = $1::date", [date]);
  return result.rows?.[0] || null;
}

// Atomic increment via jsonb_set/a computed expression, not a JS read-
// modify-write -- multiple shelf_count jobs for the same night can complete
// concurrently (once more than one poller exists), and a read-modify-write
// here would silently drop whichever completion's write lost the race.
export async function incrementShelfCountNightlyRunTotal(runDate, statusKey) {
  if (!pool || !runDate || !statusKey) {
    return null;
  }
  const result = await pool.query(
    `
      UPDATE shelf_count_nightly_runs
      SET totals = jsonb_set(
            COALESCE(totals, '{}'::jsonb),
            ARRAY[$2],
            to_jsonb(COALESCE((totals->>$2)::int, 0) + 1)
          ),
          updated_at = now()
      WHERE run_date = $1::date
      RETURNING *
    `,
    [runDate, statusKey],
  );
  return result.rows?.[0] || null;
}

// fields: only those keys of each lot (a period's raw rows are big -- the
// grower totals read 93 days of them and need a dozen fields).
export async function getInkoopErpLines({ from, to, fields = null } = {}) {
  if (!pool) {
    return [];
  }
  const merged = `${ERP_LINE_RAW_SQL} - ARRAY['cr','deb_no','inv_no','ite_date','ite_no','ite_t','keur','po_no','verd','fust']::text[]`;
  const result = await pool.query(
    `
      SELECT ${Array.isArray(fields) ? `(SELECT COALESCE(jsonb_object_agg(k.key, k.value), '{}'::jsonb) FROM jsonb_each(${merged}) k WHERE k.key = ANY($3::text[]))` : merged} AS raw
      FROM inkoop_erp_lines
      WHERE erp_date IS NULL OR (erp_date >= $1 AND erp_date <= $2)
      ORDER BY lot
    `,
    Array.isArray(fields) ? [from, to, fields] : [from, to],
  );
  return result.rows.map((row) => row.raw);
}

// Track & Trace "Find": a Connect lot number, or a partij / brief number
// (FALMJBB finds FALMJBa / b / c -- Uniware shows it in capitals), over
// every day and grower. At most 80 of each.
export async function findInkoopByReference(query) {
  const text = String(query || "").trim();
  if (!pool || text.length < 4) return { lots: [], lines: [] };
  const upper = text.toUpperCase();
  // The brief number without its split letter: FALMJBB / FALMJBb -> FALMJB.
  const base = /^[A-Z0-9]{6,}$/i.test(text) && /[A-Za-z]$/.test(text) && text.length >= 7 ? upper.slice(0, -1) : upper;
  const lots = await pool.query(
    `SELECT ${ERP_LINE_RAW_SQL} || jsonb_build_object('lot', lot::text) AS raw FROM inkoop_erp_lines
     WHERE lot::text = $1 OR upper(trim(pav)) = $2 OR upper(trim(pav)) = $4 OR upper(trim(pav)) LIKE $3
     ORDER BY erp_date DESC NULLS LAST, lot LIMIT 80`,
    [text, upper, `${base}_`, base],
  );
  const lines = await pool.query(
    `SELECT ${INVOICE_LINE_RAW_SQL} || jsonb_build_object('id', id) AS raw FROM inkoop_invoice_lines
     WHERE upper(trim(reference_bt)) = $1 OR upper(trim(reference_bt)) = $2 OR upper(trim(reference_bt)) LIKE $3 OR invoice_number = $4
     ORDER BY invoice_date DESC NULLS LAST, invoice_number LIMIT 80`,
    [upper, base, `${base}_`, text],
  );
  return { lots: lots.rows.map((row) => row.raw), lines: lines.rows.map((row) => row.raw) };
}

// A hand link's invoice lines (by id) and lots (by lot number), whatever
// their date -- in exactly the shape getInkoopInvoiceLines / getInkoopErpLines
// give them (a link over a month has members outside a day's window).
export async function getInkoopPairMembers({ lineIds = [], lots = [] } = {}) {
  const ids = [...new Set(lineIds.map((id) => String(id || "").trim()).filter(Boolean))];
  const lotList = [...new Set(lots.map((lot) => String(lot || "").trim()).filter(Boolean))];
  if (!pool || (!ids.length && !lotList.length)) return { invoiceLines: [], erpRows: [] };
  const invoiceRaw = `${INVOICE_LINE_RAW_SQL} - ARRAY['source_file_name','account_id','line_id','market_form_code','marketplace_id','marketplace_name','summary_ref','trigger_code','vat_category']::text[]`;
  const erpRaw = `${ERP_LINE_RAW_SQL} - ARRAY['cr','deb_no','inv_no','ite_date','ite_no','ite_t','keur','po_no','verd','fust']::text[]`;
  const [invoiceLines, erpRows] = await Promise.all([
    ids.length ? pool.query(`SELECT ${invoiceRaw} AS raw FROM inkoop_invoice_lines WHERE id = ANY($1::text[]) ORDER BY invoice_number`, [ids]) : { rows: [] },
    lotList.length ? pool.query(`SELECT ${erpRaw} AS raw FROM inkoop_erp_lines WHERE lot::text = ANY($1::text[]) ORDER BY lot`, [lotList]) : { rows: [] },
  ]);
  return { invoiceLines: invoiceLines.rows.map((row) => row.raw), erpRows: erpRows.rows.map((row) => row.raw) };
}

// Runs once ever per key (true the first time): one-time catch-ups after a
// deploy (e.g. re-comparing days a fixed rule had skipped).
export async function claimOneTimeStep(key) {
  if (!pool || !key) return false;
  await pool.query("CREATE TABLE IF NOT EXISTS app_one_time_steps (key text PRIMARY KEY, done_at timestamptz NOT NULL DEFAULT now())");
  const result = await pool.query("INSERT INTO app_one_time_steps (key) VALUES ($1) ON CONFLICT (key) DO NOTHING RETURNING key", [key]);
  return result.rowCount > 0;
}

export async function getInkoopInvoiceLines({ from, to, fields = null } = {}) {
  if (!pool) {
    return [];
  }
  const merged = `${INVOICE_LINE_RAW_SQL} - ARRAY['source_file_name','account_id','line_id','market_form_code','marketplace_id','marketplace_name','summary_ref','trigger_code','vat_category']::text[]`;
  const result = await pool.query(
    `
      SELECT ${Array.isArray(fields) ? `(SELECT COALESCE(jsonb_object_agg(k.key, k.value), '{}'::jsonb) FROM jsonb_each(${merged}) k WHERE k.key = ANY($3::text[]))` : merged} AS raw
      FROM inkoop_invoice_lines
      WHERE invoice_date IS NULL OR (invoice_date >= $1 AND invoice_date <= $2)
      ORDER BY invoice_number
    `,
    Array.isArray(fields) ? [from, to, fields] : [from, to],
  );
  return result.rows.map((row) => row.raw);
}

// "Start fresh": every uploaded Inkoop Controle record -- ERP ledger,
// invoice ledger, dispatch dump, Follow-up statuses/notes. Master data and
// manual links live in inkoop-state.json and are deliberately not touched.
export async function clearInkoopUploads() {
  if (!pool) {
    return { cleared: false };
  }
  const counts = {};
  for (const table of ["inkoop_erp_lines", "inkoop_invoice_lines", "inkoop_invoice_headers", "inkoop_dispatch_lots", "inkoop_issue_status", "inkoop_match_rows"]) {
    const result = await pool.query(`SELECT COUNT(*)::int AS count FROM ${table}`);
    counts[table] = result.rows[0]?.count || 0;
  }
  await pool.query("TRUNCATE inkoop_erp_lines, inkoop_invoice_lines, inkoop_invoice_headers, inkoop_dispatch_lots, inkoop_issue_status, inkoop_day_summaries, inkoop_match_days, inkoop_match_rows, inkoop_match_lots, inkoop_invoice_totals");
  return { cleared: true, counts };
}

export async function saveInkoopInvoiceHeaders(headers) {
  if (!pool || !Array.isArray(headers) || !headers.length) {
    return;
  }
  for (const header of headers.filter((item) => item?.invoice_number)) {
    await pool.query(
      `
        INSERT INTO inkoop_invoice_headers (
          invoice_number, invoice_type, company_number, company_name, invoice_date, grand_total, currency,
          vat_subtotals, klok_location, klok_locations, source_file_name, king_summary
        )
        VALUES ($1, $2, $3, $4, $5::date, $6, $7, $8::jsonb, $9, $10::jsonb, $11, $12::jsonb)
        ON CONFLICT (invoice_number) DO UPDATE SET
          invoice_type = EXCLUDED.invoice_type,
          company_number = EXCLUDED.company_number,
          company_name = EXCLUDED.company_name,
          invoice_date = EXCLUDED.invoice_date,
          grand_total = EXCLUDED.grand_total,
          currency = EXCLUDED.currency,
          vat_subtotals = EXCLUDED.vat_subtotals,
          klok_location = EXCLUDED.klok_location,
          klok_locations = EXCLUDED.klok_locations,
          source_file_name = EXCLUDED.source_file_name,
          king_summary = EXCLUDED.king_summary,
          updated_at = now()
      `,
      [
        header.invoice_number,
        header.invoice_type || "",
        header.company_number || "",
        header.company_name || "",
        header.invoice_date || null,
        numberOrNull(header.grand_total),
        header.currency || "EUR",
        JSON.stringify(Array.isArray(header.vat_subtotals) ? header.vat_subtotals : []),
        header.klok_location || "",
        JSON.stringify(Array.isArray(header.klok_locations) ? header.klok_locations : []),
        header.source_file_name || "",
        JSON.stringify(Array.isArray(header.king_summary) ? header.king_summary : []),
      ],
    );
  }
}

export async function getInkoopInvoiceHeaders({ from, to } = {}) {
  if (!pool || !from || !to) {
    return [];
  }
  const result = await pool.query(
    `
      SELECT invoice_number, invoice_type, company_number, company_name,
        to_char(invoice_date, 'YYYY-MM-DD') AS invoice_date, grand_total::float AS grand_total, currency,
        vat_subtotals, klok_location, klok_locations, source_file_name, king_summary
      FROM inkoop_invoice_headers
      WHERE invoice_date >= $1::date AND invoice_date <= $2::date
      ORDER BY company_number, invoice_number
    `,
    [from, to],
  );
  return result.rows;
}

// Every stored line of the given invoices (the raw jsonb carries the King
// fields: prd_id, vat_category, trigger_code, ...).
export async function getInkoopInvoiceLinesByInvoiceNumbers(invoiceNumbers) {
  if (!pool || !Array.isArray(invoiceNumbers) || !invoiceNumbers.length) {
    return [];
  }
  const result = await pool.query(
    `SELECT ${INVOICE_LINE_RAW_SQL} AS raw FROM inkoop_invoice_lines WHERE invoice_number = ANY($1::text[]) ORDER BY invoice_number, id`,
    [invoiceNumbers],
  );
  return result.rows.map((row) => row.raw);
}

export async function getKingExports(invoiceNumbers = null) {
  if (!pool) {
    return [];
  }
  const result = Array.isArray(invoiceNumbers)
    ? await pool.query(
      `SELECT invoice_number, batch_id, stuknummer, extern_id, status, job_id, error_text, exported_by,
         exported_at, delivered_at FROM king_exports WHERE invoice_number = ANY($1::text[])`,
      [invoiceNumbers],
    )
    : await pool.query(
      `SELECT invoice_number, batch_id, stuknummer, extern_id, status, job_id, error_text, exported_by,
         exported_at, delivered_at FROM king_exports ORDER BY exported_at DESC LIMIT 500`,
    );
  return result.rows;
}

export async function saveKingExports(rows) {
  if (!pool || !Array.isArray(rows) || !rows.length) {
    return;
  }
  for (const row of rows) {
    await pool.query(
      `
        INSERT INTO king_exports (invoice_number, batch_id, stuknummer, extern_id, status, job_id, error_text, exported_by, exported_at, delivered_at, journal_json)
        VALUES ($1, $2, $3, $4, $5, $6, $7, $8, now(), NULL, $9::jsonb)
        ON CONFLICT (invoice_number) DO UPDATE SET
          batch_id = EXCLUDED.batch_id,
          stuknummer = EXCLUDED.stuknummer,
          extern_id = EXCLUDED.extern_id,
          status = EXCLUDED.status,
          job_id = EXCLUDED.job_id,
          error_text = EXCLUDED.error_text,
          exported_by = EXCLUDED.exported_by,
          exported_at = now(),
          delivered_at = NULL,
          journal_json = EXCLUDED.journal_json
      `,
      [
        row.invoice_number,
        row.batch_id,
        Number.isFinite(Number(row.stuknummer)) ? Number(row.stuknummer) : null,
        row.extern_id || "",
        row.status || "queued",
        row.job_id || "",
        row.error_text || "",
        row.exported_by || "",
        JSON.stringify(row.journal_json || null),
      ],
    );
  }
}

export async function updateKingExportBatchStatus(batchId, status, errorText = "") {
  if (!pool || !batchId) {
    return;
  }
  await pool.query(
    `UPDATE king_exports SET status = $2, error_text = $3,
       delivered_at = CASE WHEN $2 = 'delivered' THEN now() ELSE delivered_at END
     WHERE batch_id = $1`,
    [batchId, status, errorText],
  );
}

// Just the columns the per-company invoice summary needs (not the full raw
// line), for every line in the date range.
// Financial Dashboard month / year report: the stored day figures (the
// same ones the Calendar and the week report show) added up per month or
// year, over everything stored -- one query, nothing compared again.
export async function getInkoopPeriodReport({ unit = "month", company = "" } = {}) {
  if (!pool) {
    return [];
  }
  const format = unit === "year" ? "YYYY" : "YYYY-MM";
  const sum = (field) => `COALESCE(SUM(NULLIF(bucket->>'${field}', '')::numeric), 0)::float8 AS ${field}`;
  const result = await pool.query(
    `SELECT to_char(summary_date, '${format}') AS period,
       COUNT(DISTINCT summary_date)::int AS days,
       ${["purchase_value", "invoice_value", "erp_value", "mismatch_count", "mismatch_value", "gap_count", "gap_value", "gap_erp_count", "gap_erp_value", "gap_invoice_count", "gap_invoice_value", "embalage_value", "product_count"].map(sum).join(",\n       ")}
     FROM inkoop_day_summaries
     WHERE company = $1
     GROUP BY 1
     ORDER BY 1 DESC`,
    [company || ""],
  );
  // The Connect value per betaalwijze (BW), per period.
  const byBw = await pool.query(
    `SELECT to_char(s.summary_date, '${format}') AS period, kv.key AS bw, SUM(kv.value::numeric)::float8 AS value
       FROM inkoop_day_summaries s, jsonb_each_text(COALESCE(s.bucket->'erp_by_bw', '{}'::jsonb)) kv
      WHERE s.company = $1
      GROUP BY 1, 2`,
    [company || ""],
  );
  const bwByPeriod = new Map();
  for (const row of byBw.rows) {
    if (!bwByPeriod.has(row.period)) bwByPeriod.set(row.period, {});
    bwByPeriod.get(row.period)[row.bw] = Math.round(row.value * 100) / 100;
  }
  return result.rows.map((row) => ({ ...row, erp_by_bw: bwByPeriod.get(row.period) || {} }));
}

// The invoiced value that found no Connect lot -- every such line (only in
// invoice, grower not linked, several equally fitting lots), per day /
// month / year from the stored match lines. Unlike gap_invoice_value, lines
// whose grower's day total happens to balance are counted too: this is what
// "matched %" means.
export async function getInkoopUnmatchedInvoiceTotals({ unit = "day", company = "", from = "", to = "" } = {}) {
  if (!pool) return new Map();
  const format = unit === "year" ? "YYYY" : unit === "month" ? "YYYY-MM" : "YYYY-MM-DD";
  const params = [];
  const where = ["list IN ('only_in_invoice', 'supplier_not_linked', 'ambiguous_matches')"];
  if (company) { params.push(company); where.push(`company_number = $${params.length}`); }
  if (from) { params.push(from); where.push(`match_date >= $${params.length}::date`); }
  if (to) { params.push(to); where.push(`match_date <= $${params.length}::date`); }
  const result = await pool.query(
    `SELECT to_char(match_date, '${format}') AS period, COALESCE(SUM(invoice_total), 0)::float8 AS value, COUNT(*)::int AS lines
       FROM inkoop_match_rows WHERE ${where.join(" AND ")} GROUP BY 1`,
    params,
  );
  return new Map(result.rows.map((row) => [row.period, { value: Math.round(row.value * 100) / 100, lines: row.lines }]));
}

// The "only in Connect" value per period and lot code (a lot has no company)
// -- the other side of the matched %.
export async function getInkoopOnlyInConnectTotals({ unit = "day", from = "", to = "" } = {}) {
  if (!pool) return [];
  const format = unit === "year" ? "YYYY" : unit === "month" ? "YYYY-MM" : "YYYY-MM-DD";
  const params = [];
  const where = ["list = 'only_in_erp'"];
  if (from) { params.push(from); where.push(`match_date >= $${params.length}::date`); }
  if (to) { params.push(to); where.push(`match_date <= $${params.length}::date`); }
  const result = await pool.query(
    `SELECT to_char(match_date, '${format}') AS period, supplier_code, COALESCE(SUM(erp_total), 0)::float8 AS value
       FROM inkoop_match_rows WHERE ${where.join(" AND ")} GROUP BY 1, 2`,
    params,
  );
  return result.rows;
}

// The overview table (day -> grower -> status): lines and value per day,
// list, grower code / name and invoice type, from the stored match lines.
export async function getInkoopOverviewTotals({ company = "", from = "", to = "" } = {}) {
  if (!pool || !from || !to) return [];
  const params = [from, to];
  // Emballage (and fee lines) are no purchase: not in the money trace.
  const where = ["match_date >= $1::date", "match_date <= $2::date", "list NOT IN ('fee_lines', 'embalage_lines')"];
  // A Connect lot has no company: with one chosen, the invoice side only.
  if (company) { params.push(company); where.push(`company_number = $${params.length}`, "list <> 'only_in_erp'"); }
  const result = await pool.query(
    `SELECT to_char(match_date, 'YYYY-MM-DD') AS date, list, supplier_code, supplier_name, invoice_type, COUNT(*)::int AS lines,
            COALESCE(SUM(invoice_total), 0)::float8 AS invoice_value, COALESCE(SUM(erp_total), 0)::float8 AS erp_value
       FROM inkoop_match_rows WHERE ${where.join(" AND ")} GROUP BY 1, 2, 3, 4, 5`,
    params,
  );
  return result.rows;
}

// The stored match lines of a period that are resolved as Geverifieerd in
// the follow-up: an open invoice line (by its line id) or a lot only in
// Connect (by its lot). The money trace counts them as verified, not open.
export async function getInkoopVerifiedMatchRows({ company = "", from = "", to = "", lineIds = [], lots = [] } = {}) {
  if (!pool || !from || !to || (!lineIds.length && !lots.length)) return [];
  const params = [from, to, lineIds, lots];
  const where = ["m.match_date >= $1::date", "m.match_date <= $2::date"];
  if (company) { params.push(company); where.push(`m.company_number = $${params.length}`, "m.list <> 'only_in_erp'"); }
  const result = await pool.query(
    `SELECT m.id::text AS row_id, to_char(m.match_date, 'YYYY-MM-DD') AS date, m.list, m.supplier_code, m.supplier_name, m.invoice_type,
            COALESCE(m.invoice_total, 0)::float8 AS invoice_value, COALESCE(m.erp_total, 0)::float8 AS erp_value, m.lot,
            -- which of the asked invoice lines it is (its Geverifieerd status is by line id)
            (SELECT l.id FROM inkoop_invoice_lines l
              WHERE m.list <> 'only_in_erp' AND l.id = ANY($3::text[]) AND l.invoice_number = m.invoice_number
                AND regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g') = m.description
                AND l.quantity = m.invoice_quantity AND l.total = m.invoice_total
              LIMIT 1) AS line_id
       FROM inkoop_match_rows m
      WHERE ${where.join(" AND ")}
        AND ((m.list IN ('only_in_invoice', 'supplier_not_linked', 'ambiguous_matches') AND EXISTS (
               SELECT 1 FROM inkoop_invoice_lines l
                WHERE l.id = ANY($3::text[]) AND l.invoice_number = m.invoice_number
                  AND regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g') = m.description
                  AND l.quantity = m.invoice_quantity AND l.total = m.invoice_total))
          OR (m.list = 'only_in_erp' AND m.lot = ANY($4::text[])))`,
    params,
  );
  return result.rows;
}

// The stored match lines of a period for some (grower code, grower name)
// pairs -- the overview table's deepest level.
// lists (no pairs): those result lists of every grower.
export async function getInkoopOverviewLines({ company = "", from = "", to = "", pairs = [], lists = [], limit = 3000 } = {}) {
  if (!pool || !from || !to || (!pairs.length && !lists.length)) return [];
  const params = [from, to];
  const where = ["m.match_date >= $1::date", "m.match_date <= $2::date", "m.list NOT IN ('fee_lines', 'embalage_lines')"];
  if (pairs.length) {
    params.push(pairs.map((pair) => pair[0]), pairs.map((pair) => pair[1]));
    where.push(`(m.supplier_code, m.supplier_name) IN (SELECT * FROM unnest($${params.length - 1}::text[], $${params.length}::text[]))`);
  } else {
    params.push(lists);
    where.push(`m.list = ANY($${params.length}::text[])`);
  }
  if (company) { params.push(company); where.push(`m.company_number = $${params.length}`, "m.list <> 'only_in_erp'"); }
  // The boxes (count × per box) from the invoice line itself (same invoice,
  // pieces, total and product) and from the lot (a single lot only).
  const result = await pool.query(
    `SELECT m.id::text AS row_id, to_char(m.match_date, 'YYYY-MM-DD') AS date, m.list, m.invoice_number, m.invoice_type, m.pav, m.lot, m.supplier_code, m.supplier_name, m.description,
            m.invoice_quantity::float8, m.invoice_price::float8, m.invoice_total::float8, m.erp_quantity::float8, m.erp_price::float8, m.erp_total::float8, m.difference_total::float8, m.note,
            il.raw->>'packages' AS packages, il.raw->>'per_package' AS per_package, il.raw->>'your_reference' AS your_reference,
            el.raw->>'items' AS lot_items, el.raw->>'cont' AS lot_cont, el.description AS lot_description, el.raw->>'t' AS lot_t,
            to_char(el.erp_date, 'YYYY-MM-DD') AS lot_date, il.invoice_day AS invoice_date
       FROM inkoop_match_rows m
       LEFT JOIN LATERAL (
         SELECT i.raw, to_char(i.invoice_date, 'YYYY-MM-DD') AS invoice_day FROM inkoop_invoice_lines i
          WHERE m.invoice_number <> '' AND i.invoice_number = m.invoice_number AND i.quantity = m.invoice_quantity
            AND i.total = m.invoice_total AND regexp_replace(btrim(COALESCE(i.description, '')), '\\s+', ' ', 'g') = m.description
          LIMIT 1
       ) il ON true
       -- The lot (a pool: its first lot -- its name; its boxes only count
       -- when they add up to the pieces).
       LEFT JOIN inkoop_erp_lines el ON el.lot = (CASE WHEN split_part(m.lot, '+', 1) ~ '^[0-9]{1,18}$' THEN split_part(m.lot, '+', 1)::bigint END)
      WHERE ${where.join(" AND ")}
      ORDER BY ${pairs.length ? "m.match_date, m.list, m.description" : "abs(COALESCE(m.difference_total, m.invoice_total, m.erp_total, 0)) DESC, m.match_date"} LIMIT ${Math.min(50000, Math.max(1, Math.floor(Number(limit) || 3000)))}`,
    params,
  );
  return result.rows;
}

// A grower's export: its invoice lines with everything the upload kept
// (the PDF's line) and its Connect lots with everything Connect, the night
// action / EPP and the dispatches hold -- for some (grower code, grower
// name) pairs of the stored match lines. Read only.
// Where the stored comparison has these lots (Find): per lot its row(s) --
// day, list, the supplier code + name it is counted under. Looked up around
// each lot's own day (the date index), not through the whole table.
export async function getInkoopMatchRowsForLots(lots) {
  const wanted = (lots || []).filter((lot) => lot?.lot && /^\d{4}-\d{2}-\d{2}$/.test(String(lot.date || ""))).slice(0, 20);
  if (!pool || !wanted.length) return [];
  const rows = [];
  for (const lot of wanted) {
    const result = await pool.query(
      `SELECT $1::text AS lot, to_char(m.match_date, 'YYYY-MM-DD') AS date, m.list, m.supplier_code, m.supplier_name, m.invoice_number, m.company_number
         FROM inkoop_match_rows m
        WHERE m.match_date BETWEEN $2::date - 10 AND $2::date + 10 AND m.lot <> ''
          AND $1::text = ANY(string_to_array(regexp_replace(m.lot, '\\s', '', 'g'), '+'))
        LIMIT 10`,
      [String(lot.lot), lot.date],
    );
    rows.push(...result.rows);
  }
  return rows;
}

// Which of these (lot, day) pairs a stored day holds in one of `lists`
// ("lot|day" strings) -- by the day's own rows (the date + list index).
// Which of these lots a stored day between from and to has matched (to an
// invoice line, also "figures differ") -- such a lot is never also a lot
// without an invoice on its own day.
export async function getInkoopMatchedLots(lots, from, to) {
  const wanted = [...new Set((lots || []).map((lot) => String(lot ?? "").trim()).filter((lot) => lot && !lot.includes("+")))];
  if (!pool || !wanted.length || !from || !to) return new Set();
  const result = await pool.query(
    `SELECT DISTINCT x.lot
       FROM inkoop_match_rows m
       CROSS JOIN LATERAL unnest(string_to_array(regexp_replace(m.lot, '\\s', '', 'g'), '+')) AS x(lot)
      WHERE m.match_date BETWEEN $2::date AND $3::date AND m.list IN ('matched_ok', 'matched_mismatch') AND m.lot <> ''
        AND x.lot = ANY($1::text[])`,
    [wanted, from, to],
  );
  return new Set(result.rows.map((row) => row.lot));
}

export async function getInkoopStoredLotDays(items, lists) {
  const wanted = (items || []).filter((item) => item?.lot && /^\d{4}-\d{2}-\d{2}$/.test(String(item.date || "")));
  if (!pool || !wanted.length) return new Set();
  const result = await pool.query(
    `SELECT x.lot, to_char(x.day, 'YYYY-MM-DD') AS day
       FROM unnest($1::text[], $2::date[]) AS x(lot, day)
      WHERE EXISTS (
        SELECT 1 FROM inkoop_match_rows m
         WHERE m.match_date = x.day AND m.list = ANY($3::text[]) AND m.lot <> ''
           AND x.lot = ANY(string_to_array(regexp_replace(m.lot, '\\s', '', 'g'), '+')))`,
    [wanted.map((item) => String(item.lot)), wanted.map((item) => item.date), lists],
  );
  return new Set(result.rows.map((row) => `${row.lot}|${row.day}`));
}

export async function getInkoopGrowerExport({ company = "", from = "", to = "", pairs = [] } = {}) {
  if (!pool || !from || !to || !pairs.length) return { invoice_lines: [], lots: [] };
  const params = [from, to, pairs.map((pair) => pair[0]), pairs.map((pair) => pair[1])];
  const where = ["m.match_date >= $1::date", "m.match_date <= $2::date", "m.list <> 'fee_lines'",
    "(m.supplier_code, m.supplier_name) IN (SELECT * FROM unnest($3::text[], $4::text[]))"];
  if (company) { params.push(company); where.push(`m.company_number = $${params.length}`); }
  const [invoiceResult, lotResult] = await Promise.all([
    pool.query(
      `SELECT DISTINCT ON (i.id) i.id, to_char(i.invoice_date, 'YYYY-MM-DD') AS invoice_date, i.invoice_number, i.invoice_type, i.company_number, i.company_name,
              i.reference_bt, i.supplier_gln, i.supplier_fh_number, i.supplier_name, i.description, i.quantity::float8, i.unit_price::float8, i.total::float8,
              i.source_file_name, i.raw, m.list, m.lot AS matched_lot, m.difference_total::float8 AS difference, m.note
         FROM inkoop_match_rows m
         JOIN inkoop_invoice_lines i ON m.invoice_number <> '' AND i.invoice_number = m.invoice_number AND i.quantity = m.invoice_quantity
          AND i.total = m.invoice_total AND regexp_replace(btrim(COALESCE(i.description, '')), '\\s+', ' ', 'g') = m.description
        WHERE ${where.join(" AND ")}
        ORDER BY i.id LIMIT 50000`,
      params,
    ),
    pool.query(
      `SELECT DISTINCT ON (e.lot) e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date, e.pav, e.suppl, e.transp, e.avc, e.description,
              e.pieces::float8, e.price::float8, e.t_price::float8, e.deb_no, e.inv_no, e.raw,
              to_jsonb(ep) - 'lot' - 'imported_at' AS epp, d.dispatches
         FROM inkoop_match_rows m
         CROSS JOIN LATERAL unnest(string_to_array(m.lot, '+')) AS l(lot)
         JOIN inkoop_erp_lines e ON e.lot = (CASE WHEN btrim(l.lot) ~ '^[0-9]{1,18}$' THEN btrim(l.lot)::bigint END)
         LEFT JOIN inkoop_lot_epp ep ON ep.lot = e.lot
         LEFT JOIN inkoop_dispatch_lots d ON d.lot = e.lot
        WHERE ${where.filter((clause) => !clause.startsWith("m.company_number")).join(" AND ")} AND m.lot <> ''
        ORDER BY e.lot LIMIT 50000`,
      params.slice(0, 4),
    ),
  ]);
  return { invoice_lines: invoiceResult.rows, lots: lotResult.rows };
}

// Per day, grower code and invoice type: the invoiced value, and the part
// of it without its Connect lot -- the calendar's matched % per betaalwijze.
export async function getInkoopInvoiceTotalsByCode({ company = "", from = "", to = "" } = {}) {
  if (!pool) return [];
  const params = [];
  const where = ["list IN ('matched_ok', 'matched_mismatch', 'only_in_invoice', 'supplier_not_linked', 'ambiguous_matches')"];
  if (company) { params.push(company); where.push(`company_number = $${params.length}`); }
  if (from) { params.push(from); where.push(`match_date >= $${params.length}::date`); }
  if (to) { params.push(to); where.push(`match_date <= $${params.length}::date`); }
  const result = await pool.query(
    `SELECT to_char(match_date, 'YYYY-MM-DD') AS date, supplier_code, invoice_type,
            COALESCE(SUM(invoice_total), 0)::float8 AS value,
            COALESCE(SUM(invoice_total) FILTER (WHERE list IN ('only_in_invoice', 'supplier_not_linked', 'ambiguous_matches')), 0)::float8 AS unmatched
       FROM inkoop_match_rows WHERE ${where.join(" AND ")} GROUP BY 1, 2, 3`,
    params,
  );
  return result.rows;
}

export async function getInkoopDaySummaries({ from, to } = {}) {
  if (!pool || !from || !to) {
    return [];
  }
  const result = await pool.query(
    `SELECT to_char(summary_date, 'YYYY-MM-DD') AS date, company, bucket, state_fingerprint
     FROM inkoop_day_summaries WHERE summary_date >= $1::date AND summary_date <= $2::date`,
    [from, to],
  );
  return result.rows;
}

// All companies' buckets of one day in one go (replaces that day's rows).
export async function saveInkoopDaySummaries(date, bucketsByCompany, stateFingerprint) {
  if (!pool || !date) {
    return;
  }
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    await client.query("DELETE FROM inkoop_day_summaries WHERE summary_date = $1::date", [date]);
    for (const [company, bucket] of Object.entries(bucketsByCompany || {})) {
      await client.query(
        "INSERT INTO inkoop_day_summaries (summary_date, company, bucket, state_fingerprint) VALUES ($1::date, $2, $3::jsonb, $4)",
        [date, company, JSON.stringify(bucket), stateFingerprint || ""],
      );
    }
    await client.query("COMMIT");
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
}

export async function deleteInkoopDaySummaries({ from, to } = {}) {
  if (!pool) {
    return;
  }
  if (from && to) {
    await pool.query("DELETE FROM inkoop_day_summaries WHERE summary_date >= $1::date AND summary_date <= $2::date", [from, to]);
  } else {
    await pool.query("DELETE FROM inkoop_day_summaries");
  }
}

// One row per invoice with its totals already added up in the database --
// a month holds hundreds of thousands of detail lines, which used to be
// sent to Node one by one just to be summed.
export async function getInkoopInvoiceSummaryInvoices({ from, to } = {}) {
  if (!pool || !from || !to) {
    return [];
  }
  if (await inkoopInvoiceTotalsFilled()) {
    const totals = await pool.query(
      `
        WITH invoice_dates AS (
          SELECT invoice_number, invoice_date AS factuur_date
          FROM inkoop_invoice_headers
          WHERE invoice_date >= $1::date AND invoice_date <= $2::date
          UNION ALL
          SELECT t.invoice_number, MIN(t.first_line_date)
          FROM inkoop_invoice_totals t
          WHERE t.first_line_date >= $1::date AND t.first_line_date <= $2::date
            AND NOT EXISTS (SELECT 1 FROM inkoop_invoice_headers h WHERE h.invoice_number = t.invoice_number)
          GROUP BY t.invoice_number
        )
        SELECT t.invoice_number, t.invoice_type, t.company_number, t.company_name,
          to_char(d.factuur_date, 'YYYY-MM-DD') AS invoice_date, t.line_count, t.summary_line_count,
          t.products::float8 AS products, t.emballage::float8 AS emballage, t.fees::float8 AS fees, t.detail_total::float8 AS detail_total
        FROM inkoop_invoice_totals t
        JOIN invoice_dates d ON d.invoice_number = t.invoice_number
      `,
      [from, to],
    );
    return totals.rows;
  }
  const result = await pool.query(
    `
      -- By factuurdatum (the invoice's own date, from its XML header) so a
      -- month here matches the month of invoices finance receives -- not
      -- the sale/service date of each line (a Diensten factuur of 08-10
      -- carries lines from 01-10 on). Invoices without a stored header fall
      -- back to their earliest line date: only invoices with a line in the
      -- range and none before it.
      WITH invoice_dates AS (
        SELECT invoice_number, invoice_date AS factuur_date
        FROM inkoop_invoice_headers
        WHERE invoice_date >= $1::date AND invoice_date <= $2::date
        UNION ALL
        SELECT l.invoice_number, MIN(l.invoice_date) AS factuur_date
        FROM inkoop_invoice_lines l
        WHERE l.invoice_date >= $1::date AND l.invoice_date <= $2::date
          AND NOT EXISTS (SELECT 1 FROM inkoop_invoice_headers h WHERE h.invoice_number = l.invoice_number)
        GROUP BY l.invoice_number
        HAVING NOT EXISTS (
          SELECT 1 FROM inkoop_invoice_lines earlier
          WHERE earlier.invoice_number = l.invoice_number AND earlier.invoice_date < $1::date
        )
      )
      SELECT l.invoice_number, l.invoice_type,
        MAX(l.company_number) AS company_number, MAX(l.company_name) AS company_name,
        to_char(MIN(d.factuur_date), 'YYYY-MM-DD') AS invoice_date,
        COUNT(*)::int AS line_count,
        COUNT(*) FILTER (WHERE l.quantity IS NULL)::int AS summary_line_count,
        COALESCE(SUM(l.total) FILTER (WHERE l.quantity IS NULL AND btrim(l.description) ~* '^product aankopen'), 0)::float8 AS products,
        COALESCE(SUM(l.total) FILTER (WHERE l.quantity IS NULL AND btrim(l.description) ~* '^emballage'), 0)::float8 AS emballage,
        COALESCE(SUM(l.total) FILTER (WHERE l.quantity IS NULL AND NOT btrim(COALESCE(l.description, '')) ~* '^(product aankopen|emballage)'), 0)::float8 AS fees,
        COALESCE(SUM(l.total) FILTER (WHERE l.quantity IS NOT NULL), 0)::float8 AS detail_total
      FROM inkoop_invoice_lines l
      JOIN invoice_dates d ON d.invoice_number = l.invoice_number
      GROUP BY l.invoice_number, l.invoice_type
    `,
    [from, to],
  );
  return result.rows;
}

// What kind of line an invoice line is -- the same split the controle uses
// (index.js inkoopInvoiceLineIsNotAPurchase): FloraHolland's VBN type 57 is
// a real product, 67 packaging / fust, 128 an administrative line; older
// rows without the code are recognised by their description.
const INKOOP_LINE_KIND_SQL = `
  CASE
    WHEN l.invoice_type IN ('dienst', 'handel_verkoop') THEN 'service'
    WHEN btrim(COALESCE(l.description, '')) ~* '^emballage' THEN 'emballage'
    WHEN btrim(COALESCE(l.description, '')) ~* '^(transactieheffing|serviceheffing)' THEN 'fee'
    WHEN COALESCE(l.raw->>'product_type_code', '') = '128' OR btrim(COALESCE(l.description, '')) ~* '^verrekencode' THEN 'admin'
    WHEN COALESCE(l.raw->>'product_type_code', '') = '67'
      OR btrim(COALESCE(l.description, '')) ~* '^fc\\s?[0-9]{3}'
      OR (COALESCE(l.raw->>'product_type_code', '') = ''
        AND btrim(COALESCE(l.description, '')) ~* '^(fc\\s?[0-9]{3}|stapelwagen|deense kar|(kleine |medium |grote |kleine hoge |export)?container|exportcontainer|bloemendoos|paraat doos|normpack|normtray)')
      THEN 'fust'
    WHEN COALESCE(l.unit_price, 0) = 0 AND COALESCE(l.total, 0) = 0 THEN 'no_value'
    ELSE 'product'
  END`;

// Inkoop Controle "Search" -- invoice side: the invoices' own lines (not
// the ERP), filtered by line date and any of product, grower/supplier,
// invoice / PAV and company (the invoices carry no customer or dispatch codes
// -- those are only in the ERP). Product and grower match every word, in any
// order. Only products unless `utilities` (fust, fees, emballage, ...);
// `kinds` counts every kind either way. Capped at `limit` rows.
export async function searchInkoopInvoiceLines({ from, to, product, supplier, supplierNames = null, invoice, company, utilities = false, limit = 500 } = {}) {
  if (!pool || !from || !to) {
    return { rows: [], truncated: false, kinds: {} };
  }
  const conditions = ["l.invoice_date >= $1::date", "l.invoice_date <= $2::date", "l.quantity IS NOT NULL"];
  const values = [from, to];
  const like = (value) => `%${String(value).replace(/[\\%_]/g, (match) => `\\${match}`)}%`;
  const words = (value) => String(value || "").split(/\s+/).filter(Boolean).slice(0, 8);
  for (const word of words(product)) {
    values.push(like(word));
    conditions.push(`l.description ILIKE $${values.length}`);
  }
  for (const word of words(supplier)) {
    values.push(like(word));
    conditions.push(`(l.supplier_name ILIKE $${values.length} OR l.supplier_fh_number ILIKE $${values.length} OR l.supplier_gln ILIKE $${values.length})`);
  }
  // The grower of the filter bar (its name as the overview shows it): the
  // invoice names it goes by.
  if (Array.isArray(supplierNames)) {
    values.push(supplierNames);
    conditions.push(`l.supplier_name = ANY($${values.length}::text[])`);
  }
  if (invoice) {
    values.push(like(invoice));
    conditions.push(`(l.invoice_number ILIKE $${values.length} OR l.reference_bt ILIKE $${values.length})`);
  }
  if (company) {
    values.push(company);
    conditions.push(`l.company_number = $${values.length}`);
  }
  const where = conditions.join(" AND ");
  const counts = await pool.query(
    `SELECT kind, COUNT(*)::int AS count, COALESCE(SUM(total), 0)::float8 AS total
     FROM (SELECT ${INKOOP_LINE_KIND_SQL} AS kind, l.total FROM inkoop_invoice_lines l WHERE ${where}) lines
     GROUP BY kind`,
    values,
  );
  const kinds = Object.fromEntries(counts.rows.map((row) => [row.kind, { count: row.count, total: Math.round(row.total * 100) / 100 }]));
  const rowValues = [...values, Math.max(1, Math.min(3000, Number(limit) || 500)) + 1];
  const result = await pool.query(
    `
      SELECT * FROM (
        SELECT l.invoice_number, l.invoice_type, l.company_number, l.company_name,
          to_char(l.invoice_date, 'YYYY-MM-DD') AS line_date,
          l.reference_bt AS pav, l.description, l.supplier_name, l.supplier_fh_number,
          l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total,
          ${INKOOP_LINE_KIND_SQL} AS kind, l.invoice_date AS sort_date, l.id AS sort_id
        FROM inkoop_invoice_lines l
        WHERE ${where}
      ) lines
      ${utilities ? "" : "WHERE kind = 'product'"}
      ORDER BY (kind <> 'product'), kind, sort_date DESC, invoice_number, sort_id
      LIMIT $${rowValues.length}
    `,
    rowValues,
  );
  const max = rowValues[rowValues.length - 1] - 1;
  const rows = result.rows.slice(0, max).map(({ sort_date: _date, sort_id: _id, ...row }) => row);
  return { rows, truncated: result.rows.length > max, kinds };
}

// Campagnes "Add from invoices": the distinct articles we bought (VBN code +
// invoice name + grower) in the last months, with what the invoices say
// about them -- pieces, price range, last price, the usual packages x per
// package and the latest VBN features (S20 length...). Read only.
export async function searchInkoopArticles({ product, grower, vbn, months = 18, limit = 80 } = {}) {
  if (!pool) return [];
  const conditions = ["l.invoice_date >= (current_date - ($1::int * interval '1 month'))", "l.quantity IS NOT NULL", "l.quantity > 0"];
  const values = [Math.max(1, Math.min(36, Number(months) || 18))];
  const like = (value) => `%${String(value).replace(/[\\%_]/g, (match) => `\\${match}`)}%`;
  const words = (value) => String(value || "").split(/\s+/).filter(Boolean).slice(0, 8);
  for (const word of words(product)) {
    values.push(like(word));
    conditions.push(`l.description ILIKE $${values.length}`);
  }
  for (const word of words(grower)) {
    values.push(like(word));
    conditions.push(`(l.supplier_name ILIKE $${values.length} OR l.supplier_fh_number ILIKE $${values.length} OR l.supplier_gln ILIKE $${values.length})`);
  }
  if (String(vbn || "").trim()) {
    values.push(String(vbn).trim());
    conditions.push(`l.raw->>'vbn_code' = $${values.length}`);
  }
  if (values.length === 1) return [];
  values.push(Math.max(1, Math.min(300, Number(limit) || 80)));
  const result = await pool.query(
    `
      SELECT vbn_code, description, supplier_name,
        max(supplier_gln) AS supplier_gln, max(supplier_fh_number) AS supplier_fh_number,
        count(*)::int AS lines, sum(quantity)::float8 AS pieces,
        min(unit_price)::float8 AS min_price, max(unit_price)::float8 AS max_price,
        (array_agg(unit_price::float8 ORDER BY invoice_date DESC))[1] AS last_price,
        to_char(max(invoice_date), 'YYYY-MM-DD') AS last_date,
        to_char(min(invoice_date), 'YYYY-MM-DD') AS first_date,
        mode() WITHIN GROUP (ORDER BY packages) AS packages,
        mode() WITHIN GROUP (ORDER BY per_package) AS per_package,
        (array_agg(features ORDER BY invoice_date DESC) FILTER (WHERE features IS NOT NULL))[1] AS features,
        array_agg(DISTINCT invoice_type) AS invoice_types,
        (array_agg(marketplace ORDER BY invoice_date DESC))[1] AS marketplace
      FROM (
        SELECT COALESCE(l.raw->>'vbn_code', '') AS vbn_code, l.description, l.supplier_name, l.supplier_gln, l.supplier_fh_number,
          l.quantity, l.unit_price, l.invoice_date, l.invoice_type,
          NULLIF(l.raw->>'packages', '')::float8 AS packages, NULLIF(l.raw->>'per_package', '')::float8 AS per_package,
          l.raw->'characteristics' AS features, COALESCE(l.raw->>'marketplace_name', '') AS marketplace,
          ${INKOOP_LINE_KIND_SQL} AS kind
        FROM inkoop_invoice_lines l
        WHERE ${conditions.join(" AND ")}
      ) lines
      WHERE kind = 'product'
      GROUP BY vbn_code, description, supplier_name
      ORDER BY sum(quantity) DESC
      LIMIT $${values.length}
    `,
    values,
  );
  return result.rows;
}

// Klant inzicht's Grower check: the growers of a period with VBN-coded
// product lines, per FH account level and VBN group / Asrt (the server sorts
// them into plants / flowers / deco and sums). Read only.
export async function getInkoopGrowerKindRows({ from, to }) {
  if (!pool) return [];
  const result = await pool.query(
    `
      SELECT x.grower_key AS key, max(btrim(x.supplier_name)) AS name, max(btrim(x.supplier_fh_number)) AS fh_number,
        x.level1, g.product_group, g.asrt,
        count(*)::int AS lines, sum(x.total)::float8 AS value
      FROM (
        SELECT l.*, COALESCE(NULLIF(btrim(l.supplier_fh_number), ''), btrim(l.supplier_name)) AS grower_key,
          NULLIF(btrim(l.raw->>'vbn_code'), '') AS vbn, ${INKOOP_LINE_KIND_SQL} AS kind,
          CASE COALESCE(btrim(l.raw->>'account_id'), '') WHEN '001' THEN '1' WHEN '002' THEN '2' WHEN '003' THEN '3' ELSE '' END AS level1
        FROM inkoop_invoice_lines l
        WHERE l.invoice_date BETWEEN $1::date AND $2::date AND NULLIF(btrim(l.raw->>'vbn_code'), '') IS NOT NULL
      ) x
      LEFT JOIN inkoop_vbn_groups g ON g.vbn = x.vbn
      WHERE x.kind = 'product' AND x.quantity > 0 AND COALESCE(btrim(x.supplier_name), '') <> ''
      GROUP BY x.grower_key, x.level1, g.product_group, g.asrt
    `,
    [from, to],
  );
  return result.rows;
}

// Every invoice line (per week, before / after a day) of the VBN codes one
// grower invoiced in the period -- that grower's and every other grower's.
// A grower is its FH number, else its name. Read only.
export async function getInkoopGrowerVbnLines({ from, to, grower, cut }) {
  if (!pool || !grower) return [];
  const result = await pool.query(
    `
      WITH lines AS (
        SELECT l.*, COALESCE(NULLIF(btrim(l.supplier_fh_number), ''), btrim(l.supplier_name)) AS grower_key,
          NULLIF(btrim(l.raw->>'vbn_code'), '') AS vbn, ${INKOOP_LINE_KIND_SQL} AS kind,
          CASE COALESCE(btrim(l.raw->>'account_id'), '') WHEN '001' THEN '1' WHEN '002' THEN '2' WHEN '003' THEN '3' ELSE '' END AS level1
        FROM inkoop_invoice_lines l
        WHERE l.invoice_date BETWEEN $1::date AND $2::date AND NULLIF(btrim(l.raw->>'vbn_code'), '') IS NOT NULL
      ),
      own AS (SELECT DISTINCT vbn FROM lines WHERE grower_key = $3 AND kind = 'product' AND quantity > 0),
      -- The pot size of the line's lot in the sales list (Potmaat), through
      -- the comparison's pair (invoice, pieces, total) -- for lines without
      -- the VBN feature S01 (Handel lines have none).
      lot_pots AS (
        SELECT DISTINCT ON (m.invoice_number, m.invoice_quantity, m.invoice_total)
          m.invoice_number, m.invoice_quantity, m.invoice_total, NULLIF(btrim(s.potmaat), '') AS potmaat
        FROM inkoop_match_rows m
        JOIN inkoop_lot_sales s ON s.lot = (CASE WHEN btrim(split_part(m.lot, '+', 1)) ~ '^[0-9]{1,18}$' THEN btrim(split_part(m.lot, '+', 1))::bigint END)
        WHERE m.match_date BETWEEN $1::date - 10 AND $2::date + 10 AND m.list IN ('matched_ok', 'matched_mismatch')
          AND NULLIF(btrim(s.potmaat), '') IS NOT NULL
        ORDER BY m.invoice_number, m.invoice_quantity, m.invoice_total, m.match_date DESC
      ),
      picked AS (
        SELECT x.*, COALESCE(NULLIF(btrim(x.raw->'characteristics'->>'S01'), ''), p.potmaat) AS pot_raw,
          (NULLIF(btrim(x.raw->'characteristics'->>'S01'), '') IS NOT NULL) AS pot_from_vbn
        FROM lines x JOIN own USING (vbn)
        LEFT JOIN lot_pots p ON p.invoice_number = x.invoice_number AND p.invoice_quantity = x.quantity AND p.invoice_total = x.total
        WHERE x.kind = 'product' AND x.quantity > 0
      )
      SELECT x.vbn, x.grower_key, max(btrim(x.supplier_name)) AS supplier_name,
        to_char(x.invoice_date, 'YYYY-MM-DD') AS day, (x.invoice_date >= $4::date) AS after,
        x.pot_raw AS pot, bool_or(x.pot_from_vbn) AS pot_from_vbn,
        mode() WITHIN GROUP (ORDER BY btrim(x.description)) AS description,
        max(g.product_group) AS product_group, max(g.asrt) AS asrt, x.level1,
        count(*)::int AS lines, sum(x.quantity)::float8 AS pieces, sum(x.total)::float8 AS value,
        min(x.unit_price)::float8 AS min_price, max(x.unit_price)::float8 AS max_price,
        max(x.invoice_type) AS invoice_type
      FROM picked x
      LEFT JOIN inkoop_vbn_groups g ON g.vbn = x.vbn
      GROUP BY x.vbn, x.grower_key, 4, 5, x.pot_raw, x.level1
    `,
    [from, to, grower, cut],
  );
  return result.rows;
}

// Our own product export cards (height, pot size, sales group, last sale)
// for the Campagnes article picker. Read only.
export async function searchInkoopProductCards({ q, limit = 40 } = {}) {
  if (!pool) return [];
  const words = String(q || "").split(/\s+/).filter(Boolean).slice(0, 8);
  if (!words.length) return [];
  const values = words.map((word) => `%${word.replace(/[\\%_]/g, (match) => `\\${match}`)}%`);
  const conditions = values.map((_, index) => `(description ILIKE $${index + 1} OR sales_group ILIKE $${index + 1} OR product_id ILIKE $${index + 1})`);
  values.push(Math.max(1, Math.min(200, Number(limit) || 40)));
  const result = await pool.query(
    `SELECT product_id, sales_group_id, sales_group, description, height::float8 AS height, pot_size::float8 AS pot_size,
       ready_for_sales, on_list, to_char(last_sale_date, 'YYYY-MM-DD') AS last_sale_date, last_client, last_price::float8 AS last_price
     FROM inkoop_products WHERE ${conditions.join(" AND ")}
     ORDER BY last_sale_date DESC NULLS LAST LIMIT $${values.length}`,
    values,
  );
  return result.rows;
}

// ---- Stored comparison (inkoop_match_days / inkoop_match_rows) ----------

// viewCompany (a string, "" = all): also the day's stored Dashboard part of
// that company (view_part; the "~other" part when the company isn't on the
// day) -- only that part, not every company's.
export async function getInkoopMatchDays({ from, to, withData = true, viewCompany = null } = {}) {
  if (!pool || !from || !to) {
    return [];
  }
  const withView = typeof viewCompany === "string";
  const result = await pool.query(
    `SELECT to_char(match_date, 'YYYY-MM-DD') AS date, status, generation, fingerprint,
       ${withData ? "result, aggregate," : ""} counts, error_text, computed_at, issues_version, views_version, (result IS NOT NULL) AS has_result
       ${withView ? ", CASE WHEN views ? $3 THEN views -> $3 ELSE views -> '~other' END AS view_part" : ""}
     FROM inkoop_match_days WHERE match_date >= $1::date AND match_date <= $2::date
     ORDER BY match_date`,
    withView ? [from, to, viewCompany] : [from, to],
  );
  return result.rows;
}

// A day's Dashboard parts, for a day already compared (first read of a day
// from before they were stored, or the background fill): only while the day
// is still the same comparison (generation).
export async function saveInkoopDayViews({ date, generation, views, version }) {
  if (!pool || !date) return false;
  const result = await pool.query(
    "UPDATE inkoop_match_days SET views = $3::jsonb, views_version = $4 WHERE match_date = $1::date AND generation = $2",
    [date, generation ?? 0, JSON.stringify(views || {}), version],
  );
  return result.rowCount > 0;
}

// The matched lines of the stored days of a range, only what the grower
// totals need of them (the line's supplier, its lot(s), its company) --
// in the order of the days and of their lists, never the whole results
// (a month of them doesn't fit in memory next to the comparison).
export async function getInkoopMatchedLotRows({ from, to } = {}) {
  if (!pool || !from || !to) {
    return [];
  }
  const result = await pool.query(
    `SELECT x.r->>'supplier_gln' AS supplier_gln, x.r->>'supplier_fh_number' AS supplier_fh_number,
       x.r->>'supplier_name' AS supplier_name, x.r->>'supplier_code' AS supplier_code,
       x.r->>'company_number' AS company_number, x.r->'split_lots' AS split_lots, x.r->'erp_row'->>'lot' AS lot
     FROM inkoop_match_days d
     CROSS JOIN LATERAL (
       SELECT 0 AS list_index, e.r, e.n FROM jsonb_array_elements(CASE WHEN jsonb_typeof(d.result->'matched_ok') = 'array' THEN d.result->'matched_ok' ELSE '[]'::jsonb END) WITH ORDINALITY AS e(r, n)
       UNION ALL
       SELECT 1 AS list_index, e.r, e.n FROM jsonb_array_elements(CASE WHEN jsonb_typeof(d.result->'matched_mismatch') = 'array' THEN d.result->'matched_mismatch' ELSE '[]'::jsonb END) WITH ORDINALITY AS e(r, n)
     ) x
     WHERE d.match_date >= $1::date AND d.match_date <= $2::date AND d.result IS NOT NULL
       AND jsonb_typeof(x.r->'erp_row') = 'object'
     ORDER BY d.match_date, x.list_index, x.n`,
    [from, to],
  );
  return result.rows;
}

// Days to (re)compare: inserted as pending, or bumped to pending with a new
// generation (a running computation of the old data then won't mark it
// ready). priority > 0 moves them to the front of the queue.
export async function markInkoopMatchDaysPending(dates, { priority = 0 } = {}) {
  const days = [...new Set((dates || []).filter(Boolean))];
  if (!pool || !days.length) {
    return 0;
  }
  const result = await pool.query(
    `INSERT INTO inkoop_match_days (match_date, status, priority, queued_at)
     SELECT day::date, 'pending', $2, now() FROM unnest($1::text[]) AS day
     ON CONFLICT (match_date) DO UPDATE SET
       status = 'pending',
       generation = inkoop_match_days.generation + 1,
       priority = GREATEST(inkoop_match_days.priority, EXCLUDED.priority),
       attempts = CASE WHEN inkoop_match_days.status = 'failed' THEN 0 ELSE inkoop_match_days.attempts END,
       queued_at = now()`,
    [days, priority],
  );
  return result.rowCount;
}

// Someone is looking at these days: do them first (no new generation --
// nothing changed, just the order).
export async function prioritizeInkoopMatchDays(dates) {
  const days = [...new Set((dates || []).filter(Boolean))];
  if (!pool || !days.length) {
    return;
  }
  await pool.query(
    "UPDATE inkoop_match_days SET priority = 1 WHERE match_date = ANY($1::date[]) AND status IN ('pending', 'failed')",
    [days],
  );
}

// Master data changed: every day compared with other master data is to do.
// The days a grower link can change: where its GLN / FH number / name is on
// an invoice line, where one of its codes is a lot's Lev / AVC / transp, or
// a stored comparison row carries one of its codes.
export async function getInkoopDatesForSuppliers({ glns = [], fhs = [], names = [], codes = [] } = {}) {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT DISTINCT to_char(d, 'YYYY-MM-DD') AS date FROM (
       SELECT invoice_date AS d FROM inkoop_invoice_lines
        WHERE invoice_date IS NOT NULL AND (supplier_gln = ANY($1::text[]) OR supplier_fh_number = ANY($2::text[]) OR lower(trim(supplier_name)) = ANY($3::text[]))
       UNION
       SELECT erp_date FROM inkoop_erp_lines
        WHERE erp_date IS NOT NULL AND (upper(trim(suppl)) = ANY($4::text[]) OR upper(trim(avc)) = ANY($4::text[]) OR upper(trim(transp)) = ANY($4::text[]))
       UNION
       SELECT match_date FROM inkoop_match_rows
        WHERE cardinality($4::text[]) > 0 AND supplier_code <> ''
          AND regexp_split_to_array(upper(supplier_code), '[[:space:]/+]+') && $4::text[]
     ) days`,
    [glns, fhs, names, codes],
  );
  return result.rows.map((row) => row.date);
}

// Days compared with the master data before a change that can't touch them:
// they hold for the new master data too -- stamped with its fingerprint, so
// they stay ready (only "ready" days of exactly the old fingerprint).
export async function restampInkoopMatchDays(oldFingerprint, newFingerprint, exceptDates = []) {
  if (!pool || !oldFingerprint || !newFingerprint || oldFingerprint === newFingerprint) return 0;
  const result = await pool.query(
    `UPDATE inkoop_match_days SET fingerprint = $2
     WHERE status = 'ready' AND fingerprint = $1 AND NOT (match_date = ANY($3::date[]))`,
    [oldFingerprint, newFingerprint, exceptDates],
  );
  return result.rowCount;
}

// The dates of a list that have a comparison day (a grower link's days +- 4
// never adds days without data).
export async function existingInkoopMatchDates(dates = []) {
  if (!pool || !dates.length) return [];
  const result = await pool.query(
    "SELECT to_char(match_date, 'YYYY-MM-DD') AS date FROM inkoop_match_days WHERE match_date = ANY($1::date[])",
    [dates],
  );
  return result.rows.map((row) => row.date);
}

export async function markStaleInkoopMatchDays(fingerprint) {
  if (!pool) {
    return 0;
  }
  const result = await pool.query(
    `UPDATE inkoop_match_days SET status = 'pending', generation = generation + 1, queued_at = now()
     WHERE status IN ('ready', 'failed') AND fingerprint <> $1`,
    [fingerprint],
  );
  return result.rowCount;
}

// Every day that has invoice or ERP lines gets a row (pending) -- the first
// time, and for data from before this table existed.
export async function ensureInkoopMatchDaysForData() {
  if (!pool) {
    return 0;
  }
  const result = await pool.query(
    `INSERT INTO inkoop_match_days (match_date, status)
     SELECT day, 'pending' FROM (
       SELECT DISTINCT invoice_date AS day FROM inkoop_invoice_lines WHERE invoice_date IS NOT NULL
       UNION
       SELECT DISTINCT erp_date FROM inkoop_erp_lines WHERE erp_date IS NOT NULL
     ) days
     WHERE day <= CURRENT_DATE
     ON CONFLICT (match_date) DO NOTHING`,
  );
  return result.rowCount;
}

// After a restart nothing is running any more.
export async function resetRunningInkoopMatchDays() {
  if (!pool) {
    return;
  }
  await pool.query("UPDATE inkoop_match_days SET status = 'pending' WHERE status = 'running'");
}

export async function claimNextInkoopMatchDay() {
  if (!pool) {
    return null;
  }
  const result = await pool.query(
    `UPDATE inkoop_match_days SET status = 'running', attempts = attempts + 1
     WHERE match_date = (
       SELECT match_date FROM inkoop_match_days WHERE status = 'pending'
       ORDER BY priority DESC, match_date DESC LIMIT 1 FOR UPDATE SKIP LOCKED
     )
     RETURNING to_char(match_date, 'YYYY-MM-DD') AS date, generation`,
  );
  return result.rows[0] || null;
}

// Store one day's comparison (and its rows for the Data tab) -- ready, unless
// it was queued again while running (then it stays pending, with this
// result to show meanwhile).
// A gap_erp line's detail is its lot itself: stored once, put back on read.
function inkoopIssueForStore(issue) {
  if (issue?.issue_type === "gap_erp" && issue.detail === issue.erp_row) {
    const { detail, ...rest } = issue;
    return { ...rest, detail_is_lot: true };
  }
  return issue;
}

async function writeInkoopDayIssues(client, date, issues, totals, version) {
  await client.query("DELETE FROM inkoop_day_issues WHERE match_date = $1::date", [date]);
  let ord = 0;
  for (const chunk of chunkArray(issues || [], 200)) {
    const values = [];
    const placeholders = chunk.map((issue) => {
      const base = values.length;
      values.push(date, ord, String(issue?.issue_type || ""), Boolean(issue?.explained), JSON.stringify(inkoopIssueForStore(issue)));
      ord += 1;
      return `($${base + 1}::date, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}::jsonb)`;
    });
    await client.query(`INSERT INTO inkoop_day_issues (match_date, ord, issue_type, explained, payload) VALUES ${placeholders.join(", ")}`, values);
  }
  await client.query(
    "UPDATE inkoop_match_days SET issues_version = $2, issue_totals = $3::jsonb WHERE match_date = $1::date",
    [date, version, JSON.stringify(totals || [])],
  );
}

// The issues of a day already compared (first read of a day from before
// they were stored, or the background fill): only while the day is still
// the same comparison (generation), never over a newer one.
export async function saveInkoopDayIssues({ date, generation, issues, totals, version }) {
  if (!pool || !date) return false;
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    const current = await client.query("SELECT generation FROM inkoop_match_days WHERE match_date = $1::date FOR UPDATE", [date]);
    if (!current.rows[0] || Number(current.rows[0].generation) !== Number(generation)) {
      await client.query("ROLLBACK");
      return false;
    }
    await writeInkoopDayIssues(client, date, issues, totals, version);
    await client.query("COMMIT");
    return true;
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
}

// A day's stored issues, in their order (gap_erp's detail put back).
export async function getInkoopDayIssues(date) {
  if (!pool || !date) return { issues: [], totals: [] };
  const [rows, day] = await Promise.all([
    pool.query("SELECT payload FROM inkoop_day_issues WHERE match_date = $1::date ORDER BY ord", [date]),
    pool.query("SELECT issue_totals FROM inkoop_match_days WHERE match_date = $1::date", [date]),
  ]);
  return {
    issues: rows.rows.map((row) => {
      const { detail_is_lot: detailIsLot, ...issue } = row.payload || {};
      return detailIsLot ? { ...issue, detail: issue.erp_row } : issue;
    }),
    totals: Array.isArray(day.rows[0]?.issue_totals) ? day.rows[0].issue_totals : [],
  };
}

// Days compared and ready whose issues aren't stored (in this version) yet.
// (and, with viewsVersion, the days whose Dashboard parts aren't stored in
// that version yet -- issues_version / views_version say which is missing).
export async function getInkoopDaysWithoutIssues(version, limit = 20, viewsVersion = null) {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT to_char(match_date, 'YYYY-MM-DD') AS date, generation, issues_version, views_version FROM inkoop_match_days
     WHERE status = 'ready' AND result IS NOT NULL AND (issues_version <> $1 OR ($3::integer IS NOT NULL AND views_version <> $3::integer))
     ORDER BY match_date DESC LIMIT $2`,
    [version, limit, viewsVersion],
  );
  return result.rows;
}

export async function saveInkoopMatchDay({ date, generation, fingerprint, result, aggregate, counts, rows, durationMs, issues = null, issueTotals = null, issuesVersion = 0, views = null, viewsVersion = 0 }) {
  if (!pool || !date) {
    return;
  }
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    await client.query(
      `INSERT INTO inkoop_match_days (match_date, status, generation, fingerprint, result, aggregate, counts, error_text, duration_ms, computed_at, priority)
       VALUES ($1::date, 'ready', $2, $3, $4::jsonb, $5::jsonb, $6::jsonb, '', $7, now(), 0)
       ON CONFLICT (match_date) DO UPDATE SET
         status = CASE WHEN inkoop_match_days.generation = EXCLUDED.generation THEN 'ready' ELSE 'pending' END,
         fingerprint = EXCLUDED.fingerprint, result = EXCLUDED.result, aggregate = EXCLUDED.aggregate,
         counts = EXCLUDED.counts, error_text = '', duration_ms = EXCLUDED.duration_ms, computed_at = now(),
         priority = CASE WHEN inkoop_match_days.generation = EXCLUDED.generation THEN 0 ELSE inkoop_match_days.priority END,
         attempts = CASE WHEN inkoop_match_days.generation = EXCLUDED.generation THEN 0 ELSE inkoop_match_days.attempts END`,
      [date, generation ?? 0, fingerprint || "", JSON.stringify(result || {}), JSON.stringify(aggregate || {}), JSON.stringify(counts || {}), durationMs ?? null],
    );
    await client.query("DELETE FROM inkoop_match_rows WHERE match_date = $1::date", [date]);
    const columns = ["match_date", "list", "company_number", "invoice_number", "invoice_type", "pav", "lot", "supplier_code", "supplier_name", "description",
      "invoice_quantity", "invoice_price", "invoice_total", "erp_quantity", "erp_price", "erp_total", "difference_total", "note"];
    for (const chunk of chunkArray(rows || [], 400)) {
      const values = [];
      const placeholders = chunk.map((row) => {
        const base = values.length;
        values.push(date, ...columns.slice(1).map((column) => row[column] ?? (column.endsWith("quantity") || column.endsWith("price") || column.endsWith("total") ? null : "")));
        return `(${columns.map((_, index) => `$${base + index + 1}`).join(", ")})`;
      });
      await client.query(`INSERT INTO inkoop_match_rows (${columns.join(", ")}) VALUES ${placeholders.join(", ")}`, values);
    }
    // Per lot, from the rows just written (same transaction).
    await client.query("DELETE FROM inkoop_match_lots WHERE match_date = $1::date", [date]);
    await client.query(`INSERT INTO inkoop_match_lots (match_date, lot, list, invoice_number, supplier_name, description, invoice_quantity, invoice_total, note)
       SELECT m.match_date, btrim(one), m.list, m.invoice_number, m.supplier_name, m.description, m.invoice_quantity, m.invoice_total, m.note
       FROM inkoop_match_rows m CROSS JOIN LATERAL unnest(string_to_array(m.lot, '+')) AS one
       WHERE m.match_date = $1::date AND m.lot <> '' AND btrim(one) <> ''`, [date]);
    // The day's issues with it (or none: built on first read).
    if (Array.isArray(issues)) {
      await writeInkoopDayIssues(client, date, issues, issueTotals, issuesVersion);
    } else {
      await client.query("DELETE FROM inkoop_day_issues WHERE match_date = $1::date", [date]);
      await client.query("UPDATE inkoop_match_days SET issues_version = 0, issue_totals = NULL WHERE match_date = $1::date", [date]);
    }
    // The day's Dashboard parts with it (or none: built on first read).
    await client.query(
      "UPDATE inkoop_match_days SET views = $2::jsonb, views_version = $3 WHERE match_date = $1::date",
      [date, views ? JSON.stringify(views) : null, views ? viewsVersion : 0],
    );
    await client.query("COMMIT");
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
}

export async function failInkoopMatchDay(date, generation, errorText) {
  if (!pool || !date) {
    return;
  }
  // Three tries, then failed (shown in the Pipeline Monitor with a retry).
  await pool.query(
    `UPDATE inkoop_match_days SET
       status = CASE WHEN generation <> $2 THEN 'pending' WHEN attempts >= 3 THEN 'failed' ELSE 'pending' END,
       error_text = $3, priority = 0
     WHERE match_date = $1::date`,
    [date, generation ?? 0, String(errorText || "").slice(0, 500)],
  );
}

export async function retryFailedInkoopMatchDays() {
  if (!pool) {
    return 0;
  }
  const result = await pool.query("UPDATE inkoop_match_days SET status = 'pending', attempts = 0, priority = 1 WHERE status = 'failed'");
  return result.rowCount;
}

// ---- Comparison log book -------------------------------------------------

export async function addInkoopComparisonLog({ kind = "", who = "", what = "", why = "", days = 0, from = null, to = null, durationMs = null, detail = null } = {}) {
  if (!pool) return;
  await pool.query(
    `INSERT INTO inkoop_comparison_log (kind, who, what, why, days, date_from, date_to, duration_ms, detail)
     VALUES ($1, $2, $3, $4, $5, $6::date, $7::date, $8, $9::jsonb)`,
    [String(kind).slice(0, 40), String(who).slice(0, 120), String(what).slice(0, 300), String(why).slice(0, 500),
      Math.max(0, Math.round(Number(days) || 0)), from || null, to || null,
      durationMs == null ? null : Math.round(Number(durationMs) || 0), detail == null ? null : JSON.stringify(detail)],
  );
}

export async function getInkoopComparisonLog({ limit = 300, kind = "" } = {}) {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT id, at, kind, who, what, why, days, to_char(date_from, 'YYYY-MM-DD') AS date_from,
       to_char(date_to, 'YYYY-MM-DD') AS date_to, duration_ms, detail
     FROM inkoop_comparison_log WHERE ($2 = '' OR kind = $2) ORDER BY at DESC, id DESC LIMIT $1`,
    [Math.max(1, Math.min(2000, Number(limit) || 300)), String(kind || "")],
  );
  return result.rows;
}

export async function pruneInkoopComparisonLog(days = 90) {
  if (!pool) return 0;
  const result = await pool.query("DELETE FROM inkoop_comparison_log WHERE at < now() - ($1::int * interval '1 day')", [days]);
  return result.rowCount;
}

// The queue right now, for the log book: what's waiting since when, what
// runs, the last day finished.
export async function getInkoopComparisonQueue() {
  if (!pool) return null;
  const [pending, running, last] = await Promise.all([
    pool.query(`SELECT COUNT(*)::int AS count, min(queued_at) AS oldest_queued_at,
        to_char(min(match_date), 'YYYY-MM-DD') AS first_date, to_char(max(match_date), 'YYYY-MM-DD') AS last_date
      FROM inkoop_match_days WHERE status = 'pending'`),
    pool.query("SELECT to_char(match_date, 'YYYY-MM-DD') AS date, queued_at, attempts FROM inkoop_match_days WHERE status = 'running' ORDER BY match_date DESC"),
    pool.query(`SELECT to_char(match_date, 'YYYY-MM-DD') AS date, computed_at, duration_ms FROM inkoop_match_days
      WHERE computed_at IS NOT NULL ORDER BY computed_at DESC LIMIT 1`),
  ]);
  return { pending: pending.rows[0], running: running.rows, last_done: last.rows[0] || null };
}

export async function getInkoopMatchStatus() {
  if (!pool) {
    return { counts: {}, running: [], failed: [], last_computed_at: null };
  }
  const [counts, running, failed, last] = await Promise.all([
    pool.query("SELECT status, COUNT(*)::int AS count FROM inkoop_match_days GROUP BY status"),
    pool.query("SELECT to_char(match_date, 'YYYY-MM-DD') AS date FROM inkoop_match_days WHERE status = 'running' ORDER BY match_date DESC"),
    pool.query("SELECT to_char(match_date, 'YYYY-MM-DD') AS date, error_text, attempts FROM inkoop_match_days WHERE status = 'failed' ORDER BY match_date DESC LIMIT 20"),
    pool.query("SELECT max(computed_at) AS last_computed_at, avg(duration_ms)::int AS avg_ms FROM inkoop_match_days WHERE status = 'ready'"),
  ]);
  return {
    counts: Object.fromEntries(counts.rows.map((row) => [row.status, row.count])),
    running: running.rows.map((row) => row.date),
    failed: failed.rows,
    last_computed_at: last.rows[0]?.last_computed_at || null,
    average_ms: last.rows[0]?.avg_ms || null,
  };
}

// ---- Invoice totals (Overview) ------------------------------------------

const INVOICE_TOTALS_SELECT = `
  SELECT l.invoice_number, l.invoice_type,
    COALESCE(MAX(l.company_number), '') AS company_number, COALESCE(MAX(l.company_name), '') AS company_name,
    MIN(l.invoice_date) AS first_line_date,
    COUNT(*)::int AS line_count,
    COUNT(*) FILTER (WHERE l.quantity IS NULL)::int AS summary_line_count,
    COALESCE(SUM(l.total) FILTER (WHERE l.quantity IS NULL AND btrim(l.description) ~* '^product aankopen'), 0) AS products,
    COALESCE(SUM(l.total) FILTER (WHERE l.quantity IS NULL AND btrim(l.description) ~* '^emballage'), 0) AS emballage,
    COALESCE(SUM(l.total) FILTER (WHERE l.quantity IS NULL AND NOT btrim(COALESCE(l.description, '')) ~* '^(product aankopen|emballage)'), 0) AS fees,
    COALESCE(SUM(l.total) FILTER (WHERE l.quantity IS NOT NULL), 0) AS detail_total,
    now() AS updated_at
  FROM inkoop_invoice_lines l`;

// Recompute the totals of these invoices (after an upload) -- or, without a
// list, of every invoice (the first time).
export async function refreshInkoopInvoiceTotals(invoiceNumbers = null) {
  if (!pool) {
    return 0;
  }
  const numbers = Array.isArray(invoiceNumbers) ? [...new Set(invoiceNumbers.filter(Boolean))] : null;
  if (numbers && !numbers.length) {
    return 0;
  }
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    if (numbers) {
      await client.query("DELETE FROM inkoop_invoice_totals WHERE invoice_number = ANY($1::text[])", [numbers]);
    } else {
      await client.query("DELETE FROM inkoop_invoice_totals");
    }
    const result = await client.query(
      `INSERT INTO inkoop_invoice_totals (invoice_number, invoice_type, company_number, company_name, first_line_date, line_count,
         summary_line_count, products, emballage, fees, detail_total, updated_at)
       ${INVOICE_TOTALS_SELECT}
       ${numbers ? "WHERE l.invoice_number = ANY($1::text[])" : ""}
       GROUP BY l.invoice_number, l.invoice_type`,
      numbers ? [numbers] : [],
    );
    await client.query("COMMIT");
    return result.rowCount;
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
}

let invoiceTotalsKnownFilled = false;

async function inkoopInvoiceTotalsFilled() {
  if (!invoiceTotalsKnownFilled) {
    try {
      invoiceTotalsKnownFilled = (await countInkoopInvoiceTotals()) > 0;
    } catch {
      // Table not there (yet): the Overview adds up the lines instead.
      invoiceTotalsKnownFilled = false;
    }
  }
  return invoiceTotalsKnownFilled;
}

export function markInkoopInvoiceTotalsFilled(filled) {
  invoiceTotalsKnownFilled = Boolean(filled);
}

export async function countInkoopInvoiceTotals() {
  if (!pool) {
    return 0;
  }
  const result = await pool.query("SELECT COUNT(*)::int AS count FROM inkoop_invoice_totals");
  return result.rows[0]?.count || 0;
}

// ---- Inkoop Controle "Data" tab: Excel-like tables ------------------------
// Filtering, sorting, counting and paging all happen in the database, so a
// table of millions of rows still answers with one page at a time. Only the
// columns listed here can be shown, filtered or sorted (each with its own
// SQL expression -- nothing from the request ends up in SQL text).
const INKOOP_LINE_LISTS = [
  ["matched_ok", "OK"], ["matched_mismatch", "Difference"], ["only_in_invoice", "Only on invoice"], ["only_in_erp", "Only in Connect"],
  ["supplier_not_linked", "Supplier not linked"], ["ambiguous_matches", "Ambiguous"], ["fee_lines", "Fee / other line"], ["embalage_lines", "Emballage"],
];
const INKOOP_LINE_KINDS = [["product", "Product"], ["fust", "Fust & packaging"], ["fee", "Heffing"], ["emballage", "Emballage"], ["admin", "Administrative"], ["service", "Service (FD / HV)"], ["no_value", "No value"]];
const INKOOP_INVOICE_TYPES = [["klokfactuur", "Klokfactuur"], ["connect", "Connect"], ["handel", "Handel"], ["handel_verkoop", "Handel verkoop"], ["dienst", "Dienst"], ["ai2", "AI2"]];

const INKOOP_DATA_TABLES = {
  invoices: {
    label: "Invoices",
    from: `inkoop_invoice_totals t LEFT JOIN inkoop_invoice_headers h ON h.invoice_number = t.invoice_number`,
    order: "t.invoice_number",
    company: "t.company_number",
    columns: [
      { key: "invoice_date", label: "Factuurdatum", type: "date", sql: "COALESCE(h.invoice_date, t.first_line_date)" },
      { key: "invoice_number", label: "Invoice", type: "text", sql: "t.invoice_number" },
      { key: "invoice_type", label: "Type", type: "text", sql: "t.invoice_type", options: INKOOP_INVOICE_TYPES },
      { key: "company_number", label: "Company", type: "text", sql: "t.company_number" },
      { key: "company_name", label: "Company name", type: "text", sql: "t.company_name" },
      { key: "products", label: "Products", type: "number", sql: "(CASE WHEN t.summary_line_count = 0 THEN t.detail_total ELSE t.products END)" },
      { key: "emballage", label: "Emballage", type: "number", sql: "t.emballage" },
      { key: "fees", label: "Fees", type: "number", sql: "t.fees" },
      { key: "total", label: "Total excl. BTW", type: "number", sql: "(CASE WHEN t.summary_line_count = 0 THEN t.detail_total ELSE t.products END + t.emballage + t.fees)" },
      { key: "grand_total", label: "Total incl. BTW", type: "number", sql: "h.grand_total" },
      { key: "line_count", label: "Lines", type: "number", sql: "t.line_count" },
    ],
  },
  invoice_lines: {
    label: "Invoice lines",
    from: "inkoop_invoice_lines l",
    order: "l.id",
    company: "l.company_number",
    columns: [
      { key: "invoice_date", label: "Date", type: "date", sql: "l.invoice_date" },
      { key: "invoice_number", label: "Invoice", type: "text", sql: "l.invoice_number" },
      { key: "invoice_type", label: "Type", type: "text", sql: "l.invoice_type", options: INKOOP_INVOICE_TYPES },
      { key: "company_number", label: "Company", type: "text", sql: "l.company_number" },
      { key: "kind", label: "Kind", type: "text", sql: `(${INKOOP_LINE_KIND_SQL})`, options: INKOOP_LINE_KINDS },
      { key: "pav", label: "PAV", type: "text", sql: "l.reference_bt" },
      { key: "description", label: "Product", type: "text", sql: "l.description" },
      { key: "supplier_name", label: "Grower / supplier", type: "text", sql: "l.supplier_name" },
      { key: "supplier_fh_number", label: "FH number", type: "text", sql: "l.supplier_fh_number" },
      { key: "quantity", label: "Quantity", type: "number", sql: "l.quantity" },
      { key: "unit_price", label: "Price", type: "number", sql: "l.unit_price" },
      { key: "total", label: "Total", type: "number", sql: "l.total" },
    ],
  },
  erp_lines: {
    label: "Connect lines",
    from: "inkoop_erp_lines e",
    order: "e.lot",
    columns: [
      { key: "erp_date", label: "Date", type: "date", sql: "e.erp_date" },
      { key: "lot", label: "Lot", type: "number", sql: "e.lot" },
      { key: "pav", label: "PAV", type: "text", sql: "e.pav" },
      { key: "description", label: "Product", type: "text", sql: "e.description" },
      { key: "suppl", label: "Supplier", type: "text", sql: "e.suppl" },
      { key: "avc", label: "AVC", type: "text", sql: "e.avc" },
      { key: "transp", label: "Transport", type: "text", sql: "e.transp" },
      { key: "pieces", label: "Pieces", type: "number", sql: "e.pieces" },
      { key: "price", label: "Price", type: "number", sql: "e.price" },
      { key: "t_price", label: "Total", type: "number", sql: "e.t_price" },
      { key: "deb_no", label: "Deb. no.", type: "text", sql: "e.deb_no" },
      { key: "inv_no", label: "Inv. no.", type: "text", sql: "e.inv_no" },
    ],
  },
  dispatches: {
    label: "Dispatches",
    from: "inkoop_dispatch_lots d CROSS JOIN LATERAL jsonb_array_elements(COALESCE(d.dispatches, '[]'::jsonb)) WITH ORDINALITY AS x(dispatch, position)",
    order: "d.lot, x.position",
    columns: [
      { key: "erp_date", label: "Date", type: "date", sql: "d.erp_date" },
      { key: "lot", label: "Lot", type: "number", sql: "d.lot" },
      { key: "pav", label: "PAV", type: "text", sql: "d.pav" },
      { key: "description", label: "Product", type: "text", sql: "d.description" },
      { key: "suppl", label: "Supplier", type: "text", sql: "d.suppl" },
      { key: "customer_code", label: "Customer / dispatch code", type: "text", sql: "upper(btrim(x.dispatch->>'code'))" },
      { key: "customer_name", label: "Customer name", type: "text", sql: null },
      { key: "dispatched_pieces", label: "Pieces sent", type: "number", sql: "NULLIF(x.dispatch->>'pieces', '')::numeric" },
      { key: "lot_pieces", label: "Lot pieces", type: "number", sql: "d.pieces" },
      { key: "lot_total", label: "Lot total", type: "number", sql: "d.t_price" },
    ],
  },
  match_rows: {
    label: "Comparison results",
    from: "inkoop_match_rows m",
    order: "m.id",
    company: "m.company_number",
    columns: [
      { key: "match_date", label: "Date", type: "date", sql: "m.match_date" },
      { key: "list", label: "Result", type: "text", sql: "m.list", options: INKOOP_LINE_LISTS },
      { key: "company_number", label: "Company", type: "text", sql: "m.company_number" },
      { key: "invoice_number", label: "Invoice", type: "text", sql: "m.invoice_number" },
      { key: "pav", label: "PAV", type: "text", sql: "m.pav" },
      { key: "lot", label: "Lot", type: "text", sql: "m.lot" },
      { key: "supplier_code", label: "Supplier code", type: "text", sql: "m.supplier_code" },
      { key: "supplier_name", label: "Grower / supplier", type: "text", sql: "m.supplier_name" },
      { key: "description", label: "Product", type: "text", sql: "m.description" },
      { key: "invoice_quantity", label: "Invoice qty", type: "number", sql: "m.invoice_quantity" },
      { key: "invoice_total", label: "Invoice total", type: "number", sql: "m.invoice_total" },
      { key: "erp_quantity", label: "Connect qty", type: "number", sql: "m.erp_quantity" },
      { key: "erp_total", label: "Connect total", type: "number", sql: "m.erp_total" },
      { key: "difference_total", label: "Difference", type: "number", sql: "m.difference_total" },
      { key: "note", label: "Note", type: "text", sql: "m.note" },
    ],
  },
};

export function inkoopDataTableDefinitions() {
  return Object.fromEntries(Object.entries(INKOOP_DATA_TABLES).map(([key, table]) => [key, {
    label: table.label,
    columns: table.columns.map(({ key: column, label, type, options, sql }) => ({ key: column, label, type, options: options || null, filterable: Boolean(sql), sortable: Boolean(sql) })),
  }]));
}

const INKOOP_DATA_COUNT_CAP = 100000;

// filters: { column: { text } | { min, max } | { from, to } | { in: [...] } }
//   text: part of the value (case-insensitive); "=x" exactly x; "!x" not containing x;
//   several words must all be there.
export async function queryInkoopDataTable({ table, filters = {}, sort, dir, page = 1, size = 100, company = "", limit = null } = {}) {
  const definition = INKOOP_DATA_TABLES[table];
  if (!pool || !definition) {
    return { rows: [], total: 0, total_capped: false };
  }
  const values = [];
  const add = (value) => { values.push(value); return `$${values.length}`; };
  const like = (value) => `%${String(value).replace(/[\\%_]/g, (match) => `\\${match}`)}%`;
  const conditions = [];
  for (const column of definition.columns) {
    const filter = filters?.[column.key];
    if (!filter || !column.sql) continue;
    if (Array.isArray(filter.in) && filter.in.length) {
      conditions.push(`${column.sql} = ANY(${add(filter.in.map(String))}::text[])`);
    }
    if (column.type === "text" && String(filter.text || "").trim()) {
      const text = String(filter.text).trim();
      if (text.startsWith("=")) {
        conditions.push(`lower(COALESCE(${column.sql}::text, '')) = lower(${add(text.slice(1).trim())})`);
      } else if (text.startsWith("!")) {
        conditions.push(`COALESCE(${column.sql}::text, '') NOT ILIKE ${add(like(text.slice(1).trim()))}`);
      } else {
        for (const word of text.split(/\s+/).filter(Boolean).slice(0, 8)) {
          conditions.push(`${column.sql}::text ILIKE ${add(like(word))}`);
        }
      }
    }
    if (column.type === "number") {
      const min = Number.parseFloat(String(filter.min ?? "").replace(",", "."));
      const max = Number.parseFloat(String(filter.max ?? "").replace(",", "."));
      if (Number.isFinite(min)) conditions.push(`${column.sql} >= ${add(min)}`);
      if (Number.isFinite(max)) conditions.push(`${column.sql} <= ${add(max)}`);
    }
    if (column.type === "date") {
      if (/^\d{4}-\d{2}-\d{2}$/.test(String(filter.from || ""))) conditions.push(`${column.sql} >= ${add(filter.from)}::date`);
      if (/^\d{4}-\d{2}-\d{2}$/.test(String(filter.to || ""))) conditions.push(`${column.sql} <= ${add(filter.to)}::date`);
    }
  }
  if (company && definition.company) {
    conditions.push(`${definition.company} = ${add(String(company))}`);
  }
  const where = conditions.length ? `WHERE ${conditions.join(" AND ")}` : "";
  const sortColumn = definition.columns.find((column) => column.key === sort && column.sql) || definition.columns[0];
  const direction = String(dir).toLowerCase() === "asc" ? "ASC" : "DESC";
  const select = definition.columns.map((column) => (column.sql ? (column.type === "date" ? `to_char(${column.sql}, 'YYYY-MM-DD') AS "${column.key}"` : `${column.sql} AS "${column.key}"`) : `NULL AS "${column.key}"`)).join(", ");
  const pageSize = Math.max(1, Math.min(limit ? 50000 : 500, Number(limit || size) || 100));
  const offset = limit ? 0 : Math.max(0, (Math.max(1, Number(page) || 1) - 1) * pageSize);
  const queryValues = [...values];
  const rowsResult = await pool.query(
    `SELECT ${select} FROM ${definition.from} ${where}
     ORDER BY ${sortColumn.sql} ${direction} NULLS LAST, ${definition.order}
     LIMIT ${pageSize} OFFSET ${offset}`,
    queryValues,
  );
  let total = null;
  let totalCapped = false;
  if (!limit) {
    const countResult = await pool.query(
      `SELECT COUNT(*)::int AS count FROM (SELECT 1 FROM ${definition.from} ${where} LIMIT ${INKOOP_DATA_COUNT_CAP + 1}) capped`,
      values,
    );
    total = countResult.rows[0]?.count || 0;
    totalCapped = total > INKOOP_DATA_COUNT_CAP;
    if (totalCapped) total = INKOOP_DATA_COUNT_CAP;
  }
  const rows = rowsResult.rows.map((row) => {
    const out = { ...row };
    for (const column of definition.columns) {
      const value = out[column.key];
      if (value instanceof Date) out[column.key] = value.toISOString().slice(0, 10);
      else if (column.type === "number" && value !== null && value !== undefined) out[column.key] = Number(value);
    }
    return out;
  });
  return { rows, total, total_capped: totalCapped, page: Math.max(1, Number(page) || 1), size: pageSize };
}

// Destinations "Corrections check" straight from the tables (it ran the
// whole invoice-vs-ERP match for every day of the period just to pick out
// these few lines): the product lines with a negative quantity or amount in
// the period, every product line sharing their PAV a few days around it
// (original purchase, credit, invoiced again), and the ERP lots of those
// PAVs.
export async function getInkoopCorrectionLines({ from, to, marginDays = 4 } = {}) {
  if (!pool || !from || !to) {
    return { credits: [], pavLines: [], erpLots: [] };
  }
  const select = `
    SELECT l.id, l.invoice_number, l.invoice_type, l.company_number, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date,
      l.reference_bt AS pav, l.description, l.supplier_name, l.quantity::float8 AS quantity,
      l.unit_price::float8 AS unit_price, l.total::float8 AS total, l.raw->>'credit_of' AS credit_of
    FROM inkoop_invoice_lines l`;
  const credits = await pool.query(
    `${select}
     WHERE l.invoice_date >= $1::date AND l.invoice_date <= $2::date
       AND l.quantity IS NOT NULL AND (l.quantity < 0 OR l.total < 0)
       AND ${INKOOP_LINE_KIND_SQL} = 'product'
     ORDER BY l.invoice_date, l.invoice_number, l.id`,
    [from, to],
  );
  const pavs = [...new Set(credits.rows.map((row) => String(row.pav || "").trim()).filter(Boolean))];
  if (!pavs.length) {
    return { credits: credits.rows, pavLines: [], erpLots: [] };
  }
  const pavLines = await pool.query(
    `${select}
     WHERE l.reference_bt = ANY($1::text[])
       AND l.invoice_date >= ($2::date - $4::int) AND l.invoice_date <= ($3::date + $4::int)
       AND l.quantity IS NOT NULL
       AND ${INKOOP_LINE_KIND_SQL} = 'product'
     ORDER BY l.invoice_date, l.invoice_number, l.id`,
    [pavs, from, to, marginDays],
  );
  // FloraHolland splits a lot for delivery by changing the brief number's
  // last letter (F9H9CDa -> F9H9CDb): the Connect lots of every letter of
  // the same base count for that purchase.
  const letters = "abcdefghijklmnopqrstuvwxyz".split("");
  const pavVariants = [...new Set(pavs.flatMap((pav) => {
    const base = pav.replace(/[a-z]$/, "");
    return base === pav ? [pav] : [base, ...letters.map((letter) => base + letter)];
  }))];
  const erpLots = await pool.query(
    "SELECT lot::text AS lot, pav, pieces::float8 AS pieces, description, to_char(erp_date, 'YYYY-MM-DD') AS erp_date FROM inkoop_erp_lines WHERE pav = ANY($1::text[])",
    [pavVariants],
  );
  // The letters that are an invoice line of their own (051795a / b / c each
  // its own purchase): their lots are not a delivery split of another letter.
  const invoiced = await pool.query(
    `SELECT DISTINCT l.reference_bt AS pav FROM inkoop_invoice_lines l
     WHERE l.reference_bt = ANY($1::text[])
       AND l.invoice_date >= ($2::date - 60) AND l.invoice_date <= ($3::date + 60)`,
    [pavVariants, from, to],
  );
  return { credits: credits.rows, pavLines: pavLines.rows, erpLots: erpLots.rows, invoicedPavs: invoiced.rows.map((row) => String(row.pav || "")) };
}

// The credit lines (a negative quantity or total) on the brief numbers of
// some lots, from a day on -- a lot booked to a retour customer waits for
// one. A brief number's split letters (F9H9CDa / b) count as the same.
// FloraHolland's account (001 flowers, 002 / 003 plants) of invoice lines by
// id -- the comparison leaves it out of its lines.
export async function getInkoopInvoiceLineAccounts(ids) {
  const list = [...new Set((ids || []).map((id) => String(id || "").trim()).filter(Boolean))];
  if (!pool || !list.length) return [];
  const result = await pool.query(
    "SELECT id, COALESCE(raw->>'account_id', '') AS account FROM inkoop_invoice_lines WHERE id = ANY($1::text[])",
    [list],
  );
  return result.rows;
}

// Invoice lines by their own id (a correction's credit line linked to a lot
// by hand in the Corrections check).
export async function getInkoopInvoiceLinesByIds(ids) {
  const list = [...new Set((ids || []).map((id) => String(id || "").trim()).filter(Boolean))];
  if (!pool || !list.length) return [];
  const result = await pool.query(
    `SELECT l.id, l.invoice_number, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.reference_bt AS pav,
       l.quantity::float8 AS quantity, l.total::float8 AS total
     FROM inkoop_invoice_lines l WHERE l.id = ANY($1::text[])
     ORDER BY l.invoice_date, l.invoice_number`,
    [list],
  );
  return result.rows;
}

// Processors (Koning): the Connect lots booked under their return codes
// (KONPAK) in a period.
export async function getInkoopErpLotsBySuppliers({ from, to, codes } = {}) {
  const list = [...new Set((codes || []).map((code) => String(code || "").trim().toUpperCase()).filter(Boolean))];
  if (!pool || !from || !to || !list.length) return [];
  const result = await pool.query(
    `SELECT lot::text AS lot, to_char(erp_date, 'YYYY-MM-DD') AS date, upper(trim(suppl)) AS suppl, description,
       pieces::float8 AS pieces, price::float8 AS price, t_price::float8 AS t_price, raw->>'t' AS t
     FROM inkoop_erp_lines
     WHERE erp_date >= $1::date AND erp_date <= $2::date AND upper(trim(suppl)) = ANY($3::text[])
     ORDER BY erp_date, lot`,
    [from, to, list],
  );
  return result.rows;
}

// Invoice lines with their supplier name and product (the processing card).
export async function getInkoopInvoiceLinesDetailByIds(ids) {
  const list = [...new Set((ids || []).map((id) => String(id || "").trim()).filter(Boolean))];
  if (!pool || !list.length) return [];
  const result = await pool.query(
    `SELECT l.id, l.invoice_number, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.description,
       l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total, l.supplier_name
     FROM inkoop_invoice_lines l WHERE l.id = ANY($1::text[])
     ORDER BY l.invoice_date, l.invoice_number`,
    [list],
  );
  return result.rows;
}

// The comparison's rows of some Connect lots: how each lot was matched to its
// purchase invoice (a row may hold several lots, "A + B").
export async function getInkoopMatchRowsByLots({ from, to, lots } = {}) {
  const list = [...new Set((lots || []).map((lot) => String(lot || "").trim()).filter(Boolean))];
  if (!pool || !from || !to || !list.length) return [];
  const result = await pool.query(
    `SELECT to_char(m.match_date, 'YYYY-MM-DD') AS match_date, m.list, m.lot, m.invoice_number, m.supplier_code, m.supplier_name, m.description,
       m.invoice_quantity::float8 AS invoice_quantity, m.invoice_price::float8 AS invoice_price, m.invoice_total::float8 AS invoice_total,
       m.erp_quantity::float8 AS erp_quantity, m.erp_price::float8 AS erp_price, m.erp_total::float8 AS erp_total, m.note
     FROM inkoop_match_rows m
     WHERE m.match_date >= $1::date AND m.match_date <= $2::date AND m.lot <> ''
       AND regexp_split_to_array(m.lot, '\\s*\\+\\s*') && $3::text[]
     ORDER BY m.match_date
     LIMIT 500`,
    [from, to, list],
  );
  return result.rows;
}

// The lots the comparison paired with some invoices' line of one product
// (a correction's line invoiced again: the lot that was kept).
export async function getInkoopMatchRowsByInvoices({ from, to, invoices, description, pav } = {}) {
  const list = [...new Set((invoices || []).map((value) => String(value || "").trim()).filter(Boolean))];
  const text = String(description || "").replace(/\s+/g, " ").trim();
  if (!pool || !from || !to || !list.length || !text) return [];
  const result = await pool.query(
    `SELECT to_char(m.match_date, 'YYYY-MM-DD') AS match_date, m.list, m.lot, m.pav, m.invoice_number, m.description,
       m.invoice_quantity::float8 AS invoice_quantity, m.erp_quantity::float8 AS erp_quantity, m.erp_total::float8 AS erp_total
     FROM inkoop_match_rows m
     WHERE m.match_date >= $1::date AND m.match_date <= $2::date AND m.lot <> ''
       AND string_to_array(m.invoice_number, ' + ') && $3::text[]
       AND upper(m.description) = upper($4)
     LIMIT 50`,
    [from, to, list, text],
  );
  return result.rows;
}

// The invoice line(s) behind one row of the comparison: its invoice(s) and
// product (a netted correction "A + B" has a line on each).
export async function getInkoopInvoiceLinesOfMatchRow({ invoices, description } = {}) {
  const list = [...new Set((invoices || []).map((value) => String(value || "").trim()).filter(Boolean))];
  const text = String(description || "").replace(/\s+/g, " ").trim();
  if (!pool || !list.length || !text) return [];
  const result = await pool.query(
    `SELECT l.id, l.invoice_number, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.description,
       l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total, l.supplier_name
     FROM inkoop_invoice_lines l
     WHERE l.invoice_number = ANY($1::text[])
       AND upper(regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g')) = upper($2)
     ORDER BY l.invoice_date, l.invoice_number, l.id
     LIMIT 50`,
    [list, text],
  );
  return result.rows;
}

// A processor's invoice lines in a period, by the supplier name on them.
export async function getInkoopInvoiceLinesBySupplierNames({ from, to, names } = {}) {
  const list = [...new Set((names || []).map((name) => String(name || "").trim()).filter(Boolean))];
  if (!pool || !from || !to || !list.length) return [];
  const result = await pool.query(
    `SELECT l.id, l.invoice_number, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.description,
       l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total, l.supplier_name
     FROM inkoop_invoice_lines l
     WHERE l.invoice_date >= $1::date AND l.invoice_date <= $2::date AND l.supplier_name = ANY($3::text[])
       -- Only lines still open in the comparison (no lot): the ones it
       -- matched already (KONKOP flowers at full price) are no work to link.
       AND EXISTS (SELECT 1 FROM inkoop_match_rows m
                    WHERE m.list IN ('only_in_invoice', 'supplier_not_linked', 'ambiguous_matches')
                      AND l.invoice_number = ANY(string_to_array(m.invoice_number, ' + '))
                      AND regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g') = m.description
                      AND l.quantity = m.invoice_quantity AND l.total = m.invoice_total)
     ORDER BY l.invoice_date, l.invoice_number
     LIMIT 500`,
    [from, to, list],
  );
  return result.rows;
}

export async function getInkoopCreditLinesByPav(pavs, from) {
  if (!pool) return [];
  const bases = [...new Set((pavs || []).map((pav) => String(pav || "").trim().replace(/[a-z]$/, "")).filter(Boolean))];
  if (!bases.length) return [];
  const letters = "abcdefghijklmnopqrstuvwxyz".split("");
  const variants = bases.flatMap((base) => [base, ...letters.map((letter) => base + letter)]);
  const result = await pool.query(
    `SELECT l.invoice_number, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.reference_bt AS pav,
       l.quantity::float8 AS quantity, l.total::float8 AS total
     FROM inkoop_invoice_lines l
     WHERE l.reference_bt = ANY($1::text[])
       AND l.quantity IS NOT NULL AND (l.quantity < 0 OR l.total < 0)
       AND ($2::date IS NULL OR l.invoice_date >= $2::date - 4)
       AND ${INKOOP_LINE_KIND_SQL} = 'product'
     ORDER BY l.invoice_date, l.invoice_number`,
    [variants, from || null],
  );
  return result.rows;
}

// The credit lines (Handel / AI2: no brief number) of some growers, by the
// name on the invoice, from a day on -- a retour lot's credit is found by
// its matched purchase line's grower, product and price.
// The matched comparison rows (not corrections) that hold one of these
// Connect lots -- read from the row table, never the whole stored days.
export async function getInkoopMatchedRowsForLots(lots, from, to) {
  const wanted = [...new Set((lots || []).map((lot) => String(lot || "").trim()).filter(Boolean))];
  if (!pool || !wanted.length || !from || !to) return [];
  const result = await pool.query(
    `SELECT DISTINCT ON (btrim(part)) btrim(part) AS lot, to_char(m.match_date, 'YYYY-MM-DD') AS date,
            m.supplier_name, m.description, m.invoice_price AS unit_price, m.invoice_number
       FROM inkoop_match_rows m
       CROSS JOIN LATERAL unnest(string_to_array(m.lot, '+')) AS part
      WHERE m.match_date >= $2::date AND m.match_date <= $3::date
        AND m.list IN ('matched_ok', 'matched_mismatch')
        AND m.supplier_name <> '' AND m.note NOT LIKE '%correction%'
        AND btrim(part) = ANY($1::text[])
      ORDER BY btrim(part), m.match_date`,
    [wanted, from, to],
  );
  return result.rows;
}

export async function getInkoopCreditLinesBySupplier(names, from) {
  if (!pool) return [];
  const keys = [...new Set((names || []).map((name) => String(name || "").trim().toLowerCase()).filter(Boolean))];
  if (!keys.length) return [];
  const result = await pool.query(
    `SELECT l.invoice_number, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.supplier_name, l.description,
       l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total
     FROM inkoop_invoice_lines l
     WHERE lower(btrim(l.supplier_name)) = ANY($1::text[])
       AND l.quantity IS NOT NULL AND (l.quantity < 0 OR l.total < 0)
       AND ($2::date IS NULL OR l.invoice_date >= $2::date - 4)
       AND ${INKOOP_LINE_KIND_SQL} = 'product'
     ORDER BY l.invoice_date, l.invoice_number
     LIMIT 5000`,
    [keys, from || null],
  );
  return result.rows;
}

// The purchases a Handel / AI2 credit (no brief number) can be of: the same
// grower's product lines at its price, up to a month before it -- with the
// Connect lot(s) the comparison paired each with.
export async function getInkoopCreditPurchaseCandidates(credits) {
  if (!pool || !credits?.length) return [];
  const result = await pool.query(
    `SELECT l.id, l.invoice_number, l.invoice_type, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.description, l.supplier_name,
            l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total,
            l.raw->>'referentie' AS referentie, l.raw->>'packages' AS packages, l.raw->>'per_package' AS per_package,
            (SELECT string_agg(DISTINCT m.lot, '+') FROM inkoop_match_rows m
              WHERE m.lot <> '' AND m.description = regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g')
                AND l.invoice_number = ANY(string_to_array(m.invoice_number, ' + '))) AS lots
       FROM inkoop_invoice_lines l
       JOIN unnest($1::text[], $2::text[], $3::float8[], $4::date[]) AS c(invoice_type, supplier_name, price, day)
         ON l.invoice_type = c.invoice_type AND l.supplier_name = c.supplier_name
        AND abs(l.unit_price - c.price) < 0.0005 AND l.quantity > 0
        AND l.invoice_date <= c.day AND l.invoice_date >= c.day - 31`,
    [credits.map((credit) => credit.invoice_type || ""), credits.map((credit) => credit.supplier_name || ""),
      credits.map((credit) => Math.abs(Number(credit.unit_price) || 0)), credits.map((credit) => credit.invoice_date)],
  );
  return result.rows;
}

// The purchase lines on a credit's own invoice (any price): one below the
// credit line can be the line invoiced again (Starline 0232: -700 @ 3.50
// credited, +700 @ 0.35 invoiced again), with the lot(s) it was matched to.
export async function getInkoopCreditInvoicePurchases(credits) {
  const list = (credits || []).filter((credit) => credit?.invoice_number && credit?.supplier_name);
  if (!pool || !list.length) return [];
  const result = await pool.query(
    `SELECT DISTINCT l.id, l.invoice_number, l.invoice_type, to_char(l.invoice_date, 'YYYY-MM-DD') AS invoice_date, l.description, l.supplier_name,
            l.quantity::float8 AS quantity, l.unit_price::float8 AS unit_price, l.total::float8 AS total,
            l.raw->>'packages' AS packages, l.raw->>'per_package' AS per_package,
            (SELECT string_agg(DISTINCT m.lot, '+') FROM inkoop_match_rows m
              WHERE m.lot <> '' AND m.description = regexp_replace(btrim(COALESCE(l.description, '')), '\\s+', ' ', 'g')
                AND l.invoice_number = ANY(string_to_array(m.invoice_number, ' + '))) AS lots
       FROM inkoop_invoice_lines l
       JOIN unnest($1::text[], $2::text[]) AS c(invoice_number, supplier_name)
         ON l.invoice_number = c.invoice_number AND l.supplier_name = c.supplier_name AND l.quantity > 0`,
    [list.map((credit) => credit.invoice_number), list.map((credit) => credit.supplier_name)],
  );
  return result.rows;
}

// Every Connect lot of one day (Track & Trace > All Connect lots of a day),
// with what the comparison made of it: inkoop_match_lots, kept per lot
// with each compared day (any day -- an AI2 invoice weeks later too).
export async function getInkoopConnectDayLots(date) {
  if (!pool || !date) return [];
  const result = await pool.query(
    `
      WITH lots AS (
        SELECT e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date, e.pav, e.suppl, e.transp, e.avc,
          e.description, e.pieces::float8 AS pieces, e.price::float8 AS price, e.t_price::float8 AS t_price,
          e.raw->>'items' AS items, e.raw->>'cont' AS cont, e.raw->>'t' AS t
        FROM inkoop_erp_lines e
        WHERE e.erp_date = $1::date
      ),
      matches AS (
        SELECT x.lot, jsonb_agg(DISTINCT jsonb_build_object('list', x.list, 'invoice_number', x.invoice_number, 'supplier_name', x.supplier_name,
          'description', x.description, 'invoice_quantity', x.invoice_quantity::float8, 'invoice_total', x.invoice_total::float8, 'match_date', to_char(x.match_date, 'YYYY-MM-DD'))) AS matches
        FROM inkoop_match_lots x
        JOIN lots ON lots.lot = x.lot
        GROUP BY x.lot
      )
      SELECT l.*, COALESCE(mt.matches, '[]'::jsonb) AS matches
      FROM lots l
      LEFT JOIN matches mt ON mt.lot = l.lot
      ORDER BY l.suppl, l.description, l.lot
    `,
    [date],
  );
  return result.rows;
}

// The days compared before inkoop_match_lots existed: their lots filled
// from the stored rows, a few days per call (null: nothing left).
export async function fillMissingInkoopMatchLots(days = 10) {
  if (!pool) return null;
  const missing = await pool.query(
    `SELECT to_char(d.match_date, 'YYYY-MM-DD') AS date FROM inkoop_match_days d
     WHERE EXISTS (SELECT 1 FROM inkoop_match_rows m WHERE m.match_date = d.match_date AND m.lot <> '')
       AND NOT EXISTS (SELECT 1 FROM inkoop_match_lots x WHERE x.match_date = d.match_date)
     ORDER BY d.match_date DESC LIMIT $1`,
    [days],
  );
  if (!missing.rows.length) return null;
  for (const { date } of missing.rows) {
    const client = await pool.connect();
    try {
      await client.query("BEGIN");
      await client.query("DELETE FROM inkoop_match_lots WHERE match_date = $1::date", [date]);
      await client.query(`INSERT INTO inkoop_match_lots (match_date, lot, list, invoice_number, supplier_name, description, invoice_quantity, invoice_total, note)
       SELECT m.match_date, btrim(one), m.list, m.invoice_number, m.supplier_name, m.description, m.invoice_quantity, m.invoice_total, m.note
       FROM inkoop_match_rows m CROSS JOIN LATERAL unnest(string_to_array(m.lot, '+')) AS one
       WHERE m.match_date = $1::date AND m.lot <> '' AND btrim(one) <> ''`, [date]);
      await client.query("COMMIT");
    } catch (error) {
      await client.query("ROLLBACK").catch(() => {});
      throw error;
    } finally {
      client.release();
    }
  }
  return missing.rows.length;
}

// Inkoop Controle "Search" -- ERP side: the ERP's purchase lots by ERP date
// and any of product, supplier code, PAV / lot and the customers the lot was
// dispatched to ("Dispatched to : <code>" rows of the dump, stored per lot
// in inkoop_dispatch_lots). Product and supplier match every word.
export async function searchInkoopErpLines({ from, to, product, supplier, pav, customerCodes, avcPattern, supplierCodes, limit = 500 } = {}) {
  if (!pool || !from || !to) {
    return { rows: [], truncated: false };
  }
  const conditions = ["e.erp_date >= $1::date", "e.erp_date <= $2::date"];
  const values = [from, to];
  const like = (value) => `%${String(value).replace(/[\\%_]/g, (match) => `\\${match}`)}%`;
  const words = (value) => String(value || "").split(/\s+/).filter(Boolean).slice(0, 8);
  for (const word of words(product)) {
    values.push(like(word));
    conditions.push(`e.description ILIKE $${values.length}`);
  }
  for (const word of words(supplier)) {
    values.push(like(word));
    conditions.push(`e.suppl ILIKE $${values.length}`);
  }
  if (pav) {
    values.push(like(pav));
    conditions.push(`(e.pav ILIKE $${values.length} OR e.lot::text ILIKE $${values.length})`);
  }
  // AVC as a regular expression (the clock buyer codes: W0091B, W08D10).
  if (avcPattern) {
    values.push(String(avcPattern));
    conditions.push(`upper(btrim(COALESCE(e.avc, ''))) ~ $${values.length}`);
  }
  // Booked under one of these supplier codes (exact, case and spaces at the
  // ends ignored).
  if (Array.isArray(supplierCodes)) {
    values.push(supplierCodes.map((code) => String(code).trim().toUpperCase()));
    conditions.push(`upper(btrim(COALESCE(e.suppl, ''))) = ANY($${values.length}::text[])`);
  }
  if (Array.isArray(customerCodes)) {
    values.push(customerCodes.map((code) => String(code).toUpperCase()));
    conditions.push(`EXISTS (
      SELECT 1 FROM jsonb_array_elements(COALESCE(d.dispatches, '[]'::jsonb)) dispatch
      WHERE upper(btrim(dispatch->>'code')) = ANY($${values.length}::text[])
    )`);
  }
  values.push(Math.max(1, Math.min(2000, Number(limit) || 500)) + 1);
  const result = await pool.query(
    `
      SELECT e.lot::text AS lot, to_char(e.erp_date, 'YYYY-MM-DD') AS erp_date, e.pav, e.suppl, e.transp, e.avc,
        e.description, e.pieces::float8 AS pieces, e.price::float8 AS price, e.t_price::float8 AS t_price,
        COALESCE(d.dispatches, '[]'::jsonb) AS dispatches
      FROM inkoop_erp_lines e
      LEFT JOIN inkoop_dispatch_lots d ON d.lot = e.lot
      WHERE ${conditions.join(" AND ")}
      ORDER BY e.erp_date DESC, e.lot
      LIMIT $${values.length}
    `,
    values,
  );
  const max = values[values.length - 1] - 1;
  return { rows: result.rows.slice(0, max), truncated: result.rows.length > max };
}

// The few distinct companies, found by jumping through the company_number
// index (one lookup per company) instead of grouping every invoice line ever
// uploaded -- that ran on every opening of Inkoop Controle.
export async function getInkoopCompanies() {
  if (!pool) {
    return [];
  }
  const result = await pool.query(
    `
      WITH RECURSIVE companies AS (
        SELECT MIN(company_number) AS company_number FROM inkoop_invoice_lines WHERE company_number > ''
        UNION ALL
        SELECT (SELECT MIN(l.company_number) FROM inkoop_invoice_lines l WHERE l.company_number > c.company_number)
        FROM companies c WHERE c.company_number IS NOT NULL
      )
      SELECT c.company_number,
        (SELECT l.company_name FROM inkoop_invoice_lines l
          WHERE l.company_number = c.company_number AND l.company_name IS NOT NULL AND l.company_name <> '' LIMIT 1) AS company_name
      FROM companies c
      WHERE c.company_number IS NOT NULL
      ORDER BY c.company_number
    `,
  );
  return result.rows;
}

export async function saveInkoopIssueStatus(issue) {
  if (!pool || !issue?.id) {
    return;
  }
  const before = (await pool.query("SELECT status, assigned_to, note FROM inkoop_issue_status WHERE id = $1", [issue.id])).rows[0] || { status: "open", assigned_to: "", note: "" };
  const changes = [["status", before.status || "open", issue.status || "open"], ["assigned_to", before.assigned_to || "", issue.assigned_to || ""], ["note", before.note || "", issue.note || ""]]
    .filter(([, from, to]) => from !== to);
  if (changes.length) {
    await insertInkoopFollowupEvents(changes.map(([action, from, to]) => ({ item_id: issue.id, by: issue.updated_by, action, from, to })));
  }
  await pool.query(
    `
      INSERT INTO inkoop_issue_status (id, issue_type, status, assigned_to, note, updated_by, updated_at)
      VALUES ($1, $2, $3, $4, $5, $6, now())
      ON CONFLICT (id) DO UPDATE SET
        issue_type = EXCLUDED.issue_type,
        status = EXCLUDED.status,
        assigned_to = EXCLUDED.assigned_to,
        note = EXCLUDED.note,
        updated_by = EXCLUDED.updated_by,
        updated_at = now()
    `,
    [
      issue.id,
      issue.issue_type || "",
      issue.status || "open",
      issue.assigned_to || "",
      issue.note || "",
      issue.updated_by || "",
    ],
  );
}

export async function getInkoopIssueStatuses() {
  if (!pool) {
    return [];
  }
  const result = await pool.query("SELECT *, to_char(due_date, 'YYYY-MM-DD') AS due_day, to_char(item_date, 'YYYY-MM-DD') AS item_day FROM inkoop_issue_status");
  return result.rows;
}

// History rows of the follow-up (see inkoop_followup_events).
export async function insertInkoopFollowupEvents(events, client = pool) {
  const rows = (events || []).filter((event) => event?.action);
  if (!client || !rows.length) return;
  const values = [];
  const placeholders = rows.map((event) => {
    values.push(event.item_id || "", event.claim_id || "", event.by || "", event.action, String(event.from ?? "").slice(0, 2000), String(event.to ?? "").slice(0, 2000), String(event.note ?? "").slice(0, 2000));
    const base = values.length - 7;
    return `($${base + 1}, $${base + 2}, $${base + 3}, $${base + 4}, $${base + 5}, $${base + 6}, $${base + 7})`;
  });
  await client.query(`INSERT INTO inkoop_followup_events (item_id, claim_id, by_user, action, from_value, to_value, note) VALUES ${placeholders.join(", ")}`, values);
}

const INKOOP_FOLLOWUP_FIELDS = ["status", "department", "category", "due_date", "note", "claim_id", "resolution", "claim_amount", "claim_text"];

// Change follow-up lines (one or many): only the fields given change; each
// change is a history row with the note (a move to another department
// carries its reason). items: [{ id, date, snapshot }]. Returns the rows.
export async function updateInkoopFollowupItems(items, changes, { by = "", note = "" } = {}) {
  const list = (items || []).filter((item) => item?.id);
  if (!pool || !list.length) return [];
  const fields = INKOOP_FOLLOWUP_FIELDS.filter((field) => Object.prototype.hasOwnProperty.call(changes || {}, field));
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    const existing = new Map((await client.query("SELECT *, to_char(due_date, 'YYYY-MM-DD') AS due_day FROM inkoop_issue_status WHERE id = ANY($1::text[]) FOR UPDATE", [list.map((item) => item.id)])).rows.map((row) => [row.id, row]));
    const events = [];
    const saved = [];
    for (const item of list) {
      const before = existing.get(item.id) || {};
      const current = {
        status: before.status || "open",
        department: before.department || "control",
        category: before.category || "",
        due_date: before.due_day || "",
        note: before.note || "",
        claim_id: before.claim_id || "",
        resolution: before.resolution || "",
        claim_amount: before.claim_amount === null || before.claim_amount === undefined ? "" : String(Number(before.claim_amount)),
        claim_text: before.claim_text || "",
      };
      const next = { ...current };
      for (const field of fields) next[field] = String(changes[field] ?? "");
      for (const field of fields) {
        if (next[field] === current[field]) continue;
        // The note itself is its own row; on another change it is the reason.
        events.push({ item_id: item.id, claim_id: next.claim_id || current.claim_id, by, action: field, from: current[field], to: next[field], note: field === "note" ? "" : note });
      }
      if (!fields.includes("note") && note && !events.some((event) => event.item_id === item.id)) {
        events.push({ item_id: item.id, by, action: "comment", to: note });
      }
      const row = (await client.query(
        `INSERT INTO inkoop_issue_status (id, issue_type, status, assigned_to, note, updated_by, updated_at, department, category, due_date, claim_id, opened_at, item_date, snapshot, resolution, claim_amount, claim_text)
         VALUES ($1, $2, $3, $4, $5, $6, now(), $7, $8, $9::date, $10, now(), $11::date, $12::jsonb, $13, $14::numeric, $15)
         ON CONFLICT (id) DO UPDATE SET status = EXCLUDED.status, note = EXCLUDED.note, updated_by = EXCLUDED.updated_by, updated_at = now(),
           department = EXCLUDED.department, category = EXCLUDED.category, due_date = EXCLUDED.due_date, claim_id = EXCLUDED.claim_id,
           opened_at = COALESCE(inkoop_issue_status.opened_at, EXCLUDED.opened_at),
           item_date = COALESCE(EXCLUDED.item_date, inkoop_issue_status.item_date),
           snapshot = COALESCE(EXCLUDED.snapshot, inkoop_issue_status.snapshot),
           resolution = EXCLUDED.resolution,
           claim_amount = EXCLUDED.claim_amount, claim_text = EXCLUDED.claim_text
         RETURNING *, to_char(due_date, 'YYYY-MM-DD') AS due_day, to_char(item_date, 'YYYY-MM-DD') AS item_day`,
        [item.id, String(item.id).split(":")[0] || "", next.status, before.assigned_to || "", next.note, by, next.department === "control" && !before.department ? null : next.department,
          next.category || null, next.due_date || null, next.claim_id || null, item.date || null, item.snapshot ? JSON.stringify(item.snapshot) : null, next.resolution || null,
          next.claim_amount === "" ? null : Number(next.claim_amount), next.claim_text || null],
      )).rows[0];
      saved.push(row);
    }
    await insertInkoopFollowupEvents(events, client);
    await client.query("COMMIT");
    return saved;
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
}

const INKOOP_CLAIM_COLUMNS = `id::text AS id, grower, department, category, status, amount_claimed::float8 AS amount_claimed, amount_credited::float8 AS amount_credited,
  credit_note_number, item_ids, note, created_by, created_at, to_char(asked_at, 'YYYY-MM-DD') AS asked_at, to_char(received_at, 'YYYY-MM-DD') AS received_at,
  to_char(closed_at, 'YYYY-MM-DD') AS closed_at, updated_at`;

export async function createInkoopClaim({ grower, department = "finance", category = "", amount = 0, itemIds = [], note = "", by = "" }) {
  if (!pool) return null;
  const row = (await pool.query(
    `INSERT INTO inkoop_claims (grower, department, category, status, amount_claimed, item_ids, note, created_by)
     VALUES ($1, $2, $3, 'draft', $4, $5::text[], $6, $7) RETURNING ${INKOOP_CLAIM_COLUMNS}`,
    [grower, department, category || "", Math.round((Number(amount) || 0) * 100) / 100, itemIds, note || "", by || ""],
  )).rows[0];
  await insertInkoopFollowupEvents([{ claim_id: row.id, by, action: "claim", to: `draft ${row.amount_claimed}`, note: `${itemIds.length} line(s)${note ? ` -- ${note}` : ""}` }]);
  return row;
}

export async function deleteInkoopClaim(id) {
  if (!pool || !id) return;
  await pool.query("DELETE FROM inkoop_claims WHERE id = $1::bigint", [id]);
}

export async function getInkoopClaims({ grower = "", open = false, id = "" } = {}) {
  if (!pool) return [];
  const params = [];
  const where = [];
  if (id) { params.push(id); where.push(`id = $${params.length}::bigint`); }
  if (grower) { params.push(grower); where.push(`grower = $${params.length}`); }
  if (open) where.push("status NOT IN ('closed', 'written_off')");
  const result = await pool.query(`SELECT ${INKOOP_CLAIM_COLUMNS} FROM inkoop_claims ${where.length ? `WHERE ${where.join(" AND ")}` : ""} ORDER BY created_at DESC LIMIT 2000`, params);
  return result.rows;
}

// A claim's next step: fields { status, asked_at, received_at, closed_at,
// credit_note_number, amount_credited, department, note } -- each change a
// history row with the note.
export async function updateInkoopClaim(id, fields, { by = "", note = "" } = {}) {
  if (!pool || !id) return null;
  const before = (await getInkoopClaims({ id }))[0];
  if (!before) return null;
  const allowed = ["status", "asked_at", "received_at", "closed_at", "credit_note_number", "amount_credited", "department", "category", "note"];
  const sets = [];
  const params = [id];
  const events = [];
  for (const key of allowed) {
    if (!Object.prototype.hasOwnProperty.call(fields || {}, key)) continue;
    const value = fields[key] === "" && /_at$|amount/.test(key) ? null : fields[key];
    if (String(value ?? "") === String(before[key] ?? "")) continue;
    params.push(value);
    sets.push(`${key} = $${params.length}${/_at$/.test(key) ? "::date" : ""}`);
    events.push({ claim_id: String(id), by, action: `claim_${key}`, from: before[key] ?? "", to: value ?? "", note });
  }
  if (!sets.length) return before;
  const row = (await pool.query(`UPDATE inkoop_claims SET ${sets.join(", ")}, updated_at = now() WHERE id = $1::bigint RETURNING ${INKOOP_CLAIM_COLUMNS}`, params)).rows[0];
  await insertInkoopFollowupEvents(events);
  return row;
}

// The follow-up lines of some claims (their saved state and snapshot).
export async function getInkoopClaimItemStatuses(claimIds) {
  if (!pool || !claimIds?.length) return [];
  const result = await pool.query(
    `SELECT *, to_char(due_date, 'YYYY-MM-DD') AS due_day, to_char(item_date, 'YYYY-MM-DD') AS item_day FROM inkoop_issue_status WHERE claim_id = ANY($1::text[])`,
    [claimIds],
  );
  return result.rows;
}

// A follow-up line's (or a claim's) history, newest first.
export async function getInkoopFollowupEvents({ itemId = "", claimId = "" } = {}) {
  if (!pool || (!itemId && !claimId)) return [];
  const result = await pool.query(
    `SELECT id, item_id, claim_id, at, by_user, action, from_value, to_value, note FROM inkoop_followup_events
      WHERE ${itemId ? "item_id = $1" : "claim_id = $1"} ORDER BY at DESC, id DESC LIMIT 500`,
    [itemId || claimId],
  );
  return result.rows;
}

// The status and department changes of some lines, oldest first (the week
// overview works out what was open where at each week's end).
export async function getInkoopFollowupEventsForItems(itemIds) {
  if (!pool || !itemIds?.length) return [];
  const result = await pool.query(
    `SELECT item_id, at, action, to_value FROM inkoop_followup_events
      WHERE item_id = ANY($1::text[]) AND action IN ('status', 'department') ORDER BY at, id`,
    [itemIds],
  );
  return result.rows;
}

// The last history row of some lines (the lists' "last action").
export async function getInkoopFollowupLastEvents(itemIds) {
  if (!pool || !itemIds?.length) return [];
  const result = await pool.query(
    `SELECT DISTINCT ON (item_id) item_id, at, by_user, action, from_value, to_value, note FROM inkoop_followup_events
      WHERE item_id = ANY($1::text[]) ORDER BY item_id, at DESC, id DESC`,
    [itemIds],
  );
  return result.rows;
}

// The lines with a category (a category's page reads them whatever the period).
export async function getInkoopCategorisedStatuses(category = "") {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT *, to_char(due_date, 'YYYY-MM-DD') AS due_day, to_char(item_date, 'YYYY-MM-DD') AS item_day FROM inkoop_issue_status WHERE COALESCE(category, '') <> ''${category ? " AND category = $1" : ""}`,
    category ? [category] : [],
  );
  return result.rows;
}

// One file of a day marked "none that day" (or the mark taken off).
export async function setInkoopDayFileNone(date, file, none, setBy) {
  if (!pool || !date || !file) return;
  await pool.query(
    `INSERT INTO inkoop_day_ready (ready_date, state, note, set_by, set_at, files_none)
     VALUES ($1::date, '', '', $3, now(), CASE WHEN $4 THEN ARRAY[$2]::text[] ELSE '{}'::text[] END)
     ON CONFLICT (ready_date) DO UPDATE SET set_by = EXCLUDED.set_by, set_at = now(),
       files_none = CASE WHEN $4 THEN (SELECT ARRAY(SELECT DISTINCT unnest(inkoop_day_ready.files_none || ARRAY[$2]::text[])))
                         ELSE array_remove(inkoop_day_ready.files_none, $2) END`,
    [date, file, setBy || "", Boolean(none)],
  );
  await pool.query("DELETE FROM inkoop_day_ready WHERE ready_date = $1::date AND state = '' AND cardinality(files_none) = 0", [date]);
}

// Per day, which of its data is in: the invoices, the Connect export (lots),
// the Communications / night action (lots with a row, Afgemeld rows) and
// Levering BB (lots with a row) -- counts, last upload and file name. Read
// only; the follow-up starts on a day once all of it is there.
export async function getInkoopDataDays(from, to) {
  if (!pool || !from || !to) return [];
  const result = await pool.query(
    `WITH days AS (SELECT generate_series($1::date, $2::date, '1 day')::date AS d),
     -- Every brief number Levering BB brought (with a lot or "gekoppeld"):
     -- a weekend's Connect lots carry none, its invoice lines do.
     bbpav AS (SELECT pav FROM inkoop_levering_bb_linked UNION SELECT upper(btrim(pav)) FROM inkoop_levering_bb),
     inv AS (
       SELECT i.invoice_date AS d, COUNT(*)::int AS lines, COALESCE(SUM(i.total), 0)::float8 AS value, MAX(i.imported_at) AS at,
              (array_agg(i.source_file_name ORDER BY i.imported_at DESC))[1] AS file,
              COUNT(bbp.pav)::int AS bb_lines
         FROM inkoop_invoice_lines i
         LEFT JOIN bbpav bbp ON bbp.pav = upper(btrim(i.reference_bt))
        WHERE i.invoice_date BETWEEN $1::date AND $2::date GROUP BY 1
     ),
     erp AS (
       SELECT e.erp_date AS d, COUNT(*)::int AS lots, MAX(e.imported_at) AS at,
              COUNT(*) FILTER (WHERE COALESCE(e.pav, '') ~ '^0*$')::int AS lots_no_pav,
              COUNT(ep.lot)::int AS night_lots, MAX(ep.imported_at) AS night_at,
              (array_agg(ep.source_file_name ORDER BY ep.imported_at DESC) FILTER (WHERE ep.lot IS NOT NULL))[1] AS night_file,
              COUNT(*) FILTER (WHERE bb.lot IS NOT NULL OR bl.pav IS NOT NULL)::int AS bb_lots,
              COUNT(*) FILTER (WHERE bb.lot IS NULL AND bl.pav IS NOT NULL)::int AS bb_linked_lots,
              GREATEST(MAX(bb.imported_at), MAX(bl.imported_at)) AS bb_at,
              (array_agg(COALESCE(bb.source_file_name, bl.source_file_name) ORDER BY COALESCE(bb.imported_at, bl.imported_at) DESC) FILTER (WHERE bb.lot IS NOT NULL OR bl.pav IS NOT NULL))[1] AS bb_file
         FROM inkoop_erp_lines e
         LEFT JOIN inkoop_lot_epp ep ON ep.lot = e.lot
         LEFT JOIN inkoop_levering_bb bb ON bb.lot = e.lot
         -- A "gekoppeld" row: the lot's own brief number.
         LEFT JOIN inkoop_levering_bb_linked bl ON bl.pav = upper(btrim(e.pav)) AND btrim(COALESCE(e.pav, '')) !~ '^0*$'
        WHERE e.erp_date BETWEEN $1::date AND $2::date GROUP BY 1
     ),
     af AS (
       SELECT msg_date AS d, COUNT(*)::int AS rows, MAX(imported_at) AS at FROM inkoop_afgemeld_messages
        WHERE msg_date BETWEEN $1::date AND $2::date GROUP BY 1
     )
     SELECT to_char(days.d, 'YYYY-MM-DD') AS date,
            COALESCE(inv.lines, 0) AS invoice_lines, COALESCE(inv.value, 0) AS invoice_value, inv.at AS invoice_at, inv.file AS invoice_file,
            COALESCE(erp.lots, 0) AS lots, COALESCE(erp.lots_no_pav, 0) AS lots_no_pav, erp.at AS lots_at,
            COALESCE(erp.night_lots, 0) AS night_lots, erp.night_at, erp.night_file, COALESCE(af.rows, 0) AS afgemeld_rows, af.at AS afgemeld_at,
            COALESCE(erp.bb_lots, 0) AS bb_lots, COALESCE(erp.bb_linked_lots, 0) AS bb_linked_lots, COALESCE(inv.bb_lines, 0) AS bb_invoice_lines, erp.bb_at, erp.bb_file,
            NULLIF(r.state, '') AS override, r.note AS override_note, r.set_by AS override_by, r.set_at AS override_at,
            COALESCE(r.files_none, '{}') AS files_none
       FROM days LEFT JOIN inv ON inv.d = days.d LEFT JOIN erp ON erp.d = days.d LEFT JOIN af ON af.d = days.d
       LEFT JOIN inkoop_day_ready r ON r.ready_date = days.d
      ORDER BY days.d DESC`,
    [from, to],
  );
  return result.rows;
}

// A day marked by hand: 'ready' (e.g. a day without Levering BB deliveries)
// or 'hold' (kept out of the follow-up); '' removes the mark.
export async function setInkoopDayReady(date, state, note, setBy) {
  if (!pool || !date) return;
  if (!state) {
    // The day's mark off; files marked "none that day" stay.
    await pool.query("UPDATE inkoop_day_ready SET state = '', note = '', set_by = $2, set_at = now() WHERE ready_date = $1::date", [date, setBy || ""]);
    await pool.query("DELETE FROM inkoop_day_ready WHERE ready_date = $1::date AND state = '' AND cardinality(files_none) = 0", [date]);
    return;
  }
  await pool.query(
    `INSERT INTO inkoop_day_ready (ready_date, state, note, set_by, set_at) VALUES ($1::date, $2, $3, $4, now())
     ON CONFLICT (ready_date) DO UPDATE SET state = EXCLUDED.state, note = EXCLUDED.note, set_by = EXCLUDED.set_by, set_at = now()`,
    [date, state, note || "", setBy || ""],
  );
}

// Reference-code-level rows from the Fust API import (svdvyver.fr) -- kept
// separate from fust_actions since a Code isn't a real customer for
// CMR/Fustbon/confirmation purposes. A null metric here means "no data
// yet" (the source only fills DC-Actual/DCS/etc. in once a day closes
// out), so every numeric/boolean column is nullable with no default.
export async function saveFustReferenceAction(row) {
  if (!pool || !row?.id) {
    return;
  }
  await pool.query(
    `
      INSERT INTO fust_reference_actions (
        id, action_date, country, code, group_with, carrier1_name, carrier2_name,
        matched_customer_name, matched_connect_name, matched_customer_code, matched_by,
        hours, flo, pla, acc, all_flag, boxes,
        dc_planning, dc_actual, dcs, dco, cctag, vk, pal, raw, updated_at
      )
      VALUES (
        $1, $2, $3, $4, $5, $6, $7,
        $8, $9, $10, $11,
        $12, $13, $14, $15, $16, $17,
        $18, $19, $20, $21, $22, $23, $24, $25::jsonb, now()
      )
      ON CONFLICT (id) DO UPDATE SET
        action_date = EXCLUDED.action_date,
        country = EXCLUDED.country,
        code = EXCLUDED.code,
        group_with = EXCLUDED.group_with,
        carrier1_name = EXCLUDED.carrier1_name,
        carrier2_name = EXCLUDED.carrier2_name,
        matched_customer_name = EXCLUDED.matched_customer_name,
        matched_connect_name = EXCLUDED.matched_connect_name,
        matched_customer_code = EXCLUDED.matched_customer_code,
        matched_by = EXCLUDED.matched_by,
        hours = EXCLUDED.hours,
        flo = EXCLUDED.flo,
        pla = EXCLUDED.pla,
        acc = EXCLUDED.acc,
        all_flag = EXCLUDED.all_flag,
        boxes = EXCLUDED.boxes,
        dc_planning = EXCLUDED.dc_planning,
        dc_actual = EXCLUDED.dc_actual,
        dcs = EXCLUDED.dcs,
        dco = EXCLUDED.dco,
        cctag = EXCLUDED.cctag,
        vk = EXCLUDED.vk,
        pal = EXCLUDED.pal,
        raw = EXCLUDED.raw,
        updated_at = now()
    `,
    [
      row.id,
      row.action_date,
      row.country,
      row.code,
      row.group_with || "",
      row.carrier1_name || "",
      row.carrier2_name || "",
      row.matched_customer_name || "",
      row.matched_connect_name || "",
      row.matched_customer_code || "",
      row.matched_by || "",
      row.hours || "",
      row.flo === null || row.flo === undefined ? null : Boolean(row.flo),
      row.pla === null || row.pla === undefined ? null : Boolean(row.pla),
      row.acc === null || row.acc === undefined ? null : Boolean(row.acc),
      row.all_flag === null || row.all_flag === undefined ? null : Boolean(row.all_flag),
      numberOrNull(row.boxes),
      numberOrNull(row.dc_planning),
      numberOrNull(row.dc_actual),
      numberOrNull(row.dcs),
      numberOrNull(row.dco),
      numberOrNull(row.cctag),
      numberOrNull(row.vk),
      numberOrNull(row.pal),
      JSON.stringify(row.raw || {}),
    ],
  );
}

// Removes the rows for one date that the Fust API no longer returns (e.g.
// test data deleted in the Fust Planning app) -- keepIds is exactly the set
// the API just returned and saved for that date. Returns what was removed.
export async function deleteFustReferenceActionsForDateExcept(date, keepIds) {
  if (!pool || !date) {
    return [];
  }
  const result = await pool.query(
    `
      DELETE FROM fust_reference_actions
      WHERE action_date = $1::date AND NOT (id = ANY($2::text[]))
      RETURNING id, code, matched_customer_name
    `,
    [date, Array.isArray(keepIds) ? keepIds : []],
  );
  return result.rows;
}

// Feeds the Fust Planning viewer (the reference-code-level API import had no
// read path at all until this was added -- see saveFustReferenceAction above).
export async function getFustReferenceActions({ from, to } = {}) {
  if (!pool || !from || !to) {
    return [];
  }
  const result = await pool.query(
    `
      SELECT * FROM fust_reference_actions
      WHERE action_date >= $1::date AND action_date <= $2::date
      ORDER BY action_date DESC, code ASC
    `,
    [from, to],
  );
  return result.rows;
}

function mapUkdocsCsiParsedDocumentRow(row) {
  if (!row) {
    return null;
  }
  return {
    id: Number(row.id || 0),
    collection_id: String(row.collection_id || "").trim(),
    shipment_id: String(row.shipment_id || "").trim(),
    document_kind: String(row.document_kind || "").trim(),
    storage_name: String(row.storage_name || "").trim(),
    original_name: String(row.original_name || "").trim(),
    content_type: String(row.content_type || "").trim(),
    document_domain: String(row.document_domain || "").trim(),
    pcnu_number: String(row.pcnu_number || "").trim(),
    line_count: Number(row.line_count || 0),
    parsed_data: jsonValue(row.parsed_data_json, null),
    meta: jsonValue(row.meta_json, {}),
    parsed_at: row.parsed_at ? new Date(row.parsed_at).toISOString() : "",
    created_at: row.created_at ? new Date(row.created_at).toISOString() : "",
    updated_at: row.updated_at ? new Date(row.updated_at).toISOString() : "",
  };
}

function mapUkdocsCsiParsedDocumentItemRow(row) {
  return {
    row_index: Number(row?.row_index || 0),
    source_kind: String(row?.source_kind || "").trim(),
    source_document: String(row?.source_document || "").trim(),
    product_name: String(row?.product_name || "").trim(),
    botanical_name: String(row?.botanical_name || "").trim(),
    mapped_group: String(row?.mapped_group || "").trim(),
    commodity_code: String(row?.commodity_code || "").trim(),
    quantity: numberOrNull(row?.quantity),
    package_count: numberOrNull(row?.package_count),
    package_unit: String(row?.package_unit || "").trim(),
    quantity_unit: String(row?.quantity_unit || "").trim(),
    pcnu_number: String(row?.pcnu_number || "").trim(),
    raw_row: jsonValue(row?.raw_row_json, {}),
    created_at: row?.created_at ? new Date(row.created_at).toISOString() : "",
    updated_at: row?.updated_at ? new Date(row.updated_at).toISOString() : "",
  };
}

export async function saveUkdocsCsiParsedDocumentToDatabase(snapshot) {
  if (!pool || !snapshot?.collection_id || !snapshot?.document_kind || !snapshot?.storage_name) {
    return null;
  }

  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    const documentResult = await client.query(
      `
        INSERT INTO ukdocs_csi_parsed_documents (
          collection_id, shipment_id, document_kind, storage_name, original_name, content_type,
          document_domain, pcnu_number, line_count, parsed_data_json, meta_json, parsed_at, updated_at
        )
        VALUES (
          $1, $2, $3, $4, $5, $6,
          $7, $8, $9, $10::jsonb, $11::jsonb, now(), now()
        )
        ON CONFLICT (collection_id, document_kind, storage_name) DO UPDATE SET
          shipment_id = EXCLUDED.shipment_id,
          original_name = EXCLUDED.original_name,
          content_type = EXCLUDED.content_type,
          document_domain = EXCLUDED.document_domain,
          pcnu_number = EXCLUDED.pcnu_number,
          line_count = EXCLUDED.line_count,
          parsed_data_json = EXCLUDED.parsed_data_json,
          meta_json = EXCLUDED.meta_json,
          parsed_at = now(),
          updated_at = now()
        RETURNING id
      `,
      [
        String(snapshot.collection_id || "").trim(),
        String(snapshot.shipment_id || "").trim(),
        String(snapshot.document_kind || "").trim(),
        String(snapshot.storage_name || "").trim(),
        String(snapshot.original_name || "").trim(),
        String(snapshot.content_type || "").trim(),
        String(snapshot.document_domain || "").trim(),
        String(snapshot.pcnu_number || "").trim(),
        Number(snapshot.line_count || 0),
        JSON.stringify(snapshot.parsed_data || null),
        JSON.stringify(snapshot.meta || {}),
      ],
    );
    const documentId = Number(documentResult.rows?.[0]?.id || 0);

    await client.query(
      `
        DELETE FROM ukdocs_csi_parsed_document_rows
        WHERE document_id = $1
      `,
      [documentId],
    );

    const rows = Array.isArray(snapshot.rows) ? snapshot.rows : [];
    for (let index = 0; index < rows.length; index += 1) {
      const row = rows[index] || {};
      await client.query(
        `
          INSERT INTO ukdocs_csi_parsed_document_rows (
            document_id, row_index, source_kind, source_document, product_name, botanical_name,
            mapped_group, commodity_code, quantity, package_count, package_unit, quantity_unit,
            pcnu_number, raw_row_json, updated_at
          )
          VALUES (
            $1, $2, $3, $4, $5, $6,
            $7, $8, $9, $10, $11, $12,
            $13, $14::jsonb, now()
          )
        `,
        [
          documentId,
          Number(row.row_index ?? index),
          String(row.source_kind || "").trim(),
          String(row.source_document || "").trim(),
          String(row.product_name || "").trim(),
          String(row.botanical_name || "").trim(),
          String(row.mapped_group || "").trim(),
          String(row.commodity_code || "").trim(),
          numberOrNull(row.quantity),
          numberOrNull(row.package_count),
          String(row.package_unit || "").trim(),
          String(row.quantity_unit || "").trim(),
          String(row.pcnu_number || "").trim(),
          JSON.stringify(row.raw_row || {}),
        ],
      );
    }

    await client.query("COMMIT");
    return documentId;
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}

export async function getUkdocsCsiParsedDocumentFromDatabase(collectionId, documentKind, storageName) {
  if (!pool || !collectionId || !documentKind || !storageName) {
    return null;
  }

  const documentResult = await pool.query(
    `
      SELECT *
      FROM ukdocs_csi_parsed_documents
      WHERE collection_id = $1
        AND document_kind = $2
        AND storage_name = $3
      LIMIT 1
    `,
    [String(collectionId).trim(), String(documentKind).trim(), String(storageName).trim()],
  );

  const mappedDocument = mapUkdocsCsiParsedDocumentRow(documentResult.rows?.[0]);
  if (!mappedDocument) {
    return null;
  }

  const rowsResult = await pool.query(
    `
      SELECT *
      FROM ukdocs_csi_parsed_document_rows
      WHERE document_id = $1
      ORDER BY row_index ASC, id ASC
    `,
    [mappedDocument.id],
  );

  return {
    ...mappedDocument,
    rows: (rowsResult.rows || []).map(mapUkdocsCsiParsedDocumentItemRow),
  };
}

export async function deleteUkdocsCsiParsedDocumentFromDatabase(collectionId, documentKind, storageName) {
  if (!pool || !collectionId || !documentKind || !storageName) {
    return;
  }
  await pool.query(
    `
      DELETE FROM ukdocs_csi_parsed_documents
      WHERE collection_id = $1
        AND document_kind = $2
        AND storage_name = $3
    `,
    [String(collectionId).trim(), String(documentKind).trim(), String(storageName).trim()],
  );
}

export async function markFustActionDeletedInDatabase(actionId, deletedAt = null, deletedBy = "") {
  if (!pool || !actionId) {
    return;
  }
  await pool.query(
    `
      UPDATE fust_actions
      SET deleted = true, deleted_at = COALESCE($2, now()), deleted_by = COALESCE($3, deleted_by), updated_at = now()
      WHERE id = $1
    `,
    [actionId, deletedAt || null, deletedBy || null],
  );
}

function jsonOrEmpty(value) {
  if (value === null || value === undefined) {
    return {};
  }
  if (typeof value === "object") {
    return value;
  }
  try {
    return JSON.parse(value);
  } catch {
    return {};
  }
}

function fustActionRowFromDatabase(row, documentsByKind) {
  return {
    id: row.id,
    type: row.type,
    action_date: row.action_date instanceof Date ? row.action_date.toISOString().slice(0, 10) : String(row.action_date || ""),
    week: row.week === null || row.week === undefined ? null : Number(row.week),
    day_name: row.day_name || "",
    country: row.country || "",
    customer_name: row.customer_name || "",
    customer_code: row.customer_code || "",
    connect_name: row.connect_name || "",
    remark: row.remark || "",
    fustbon_reference: row.fustbon_reference || "",
    fustfactuur_reference: row.fustfactuur_reference || "",
    metrics: {
      dc: Number(row.dc || 0),
      cctag: Number(row.cctag || 0),
      dcs: Number(row.dcs || 0),
      dco: Number(row.dco || 0),
      pal: Number(row.pal || 0),
      vk: Number(row.vk || 0),
    },
    created_by: row.created_by || "",
    created_at: row.created_at ? new Date(row.created_at).toISOString() : "",
    confirmed_at: row.confirmed_at ? new Date(row.confirmed_at).toISOString() : "",
    confirmed_by: row.confirmed_by || "",
    import_source: jsonOrEmpty(row.import_source),
    deleted: row.deleted === true,
    deleted_at: row.deleted_at ? new Date(row.deleted_at).toISOString() : "",
    deleted_by: row.deleted_by || "",
    sheet_sync: jsonOrEmpty(row.sheet_sync),
    email_sync: jsonOrEmpty(row.email_sync),
    db_sync: jsonOrEmpty(row.db_sync),
    confirmation_reminder: jsonOrEmpty(row.confirmation_reminder),
    cmr: documentsByKind.cmr || {},
    fustbon: documentsByKind.fustbon || {},
  };
}

// Mirror image of saveFustActionToDatabase(): reconstructs full action records
// (including nested document status) straight from Postgres, so it can be
// used as the primary read source for the live action list instead of
// re-parsing the Retour/Uitgaand sheets.
// The LAN warehouse backend (serverBackend.js) pushes here on its own
// schedule -- upserts the single status snapshot and appends whatever new
// activity events came in since the last push.
export async function upsertWarehouseStatus(data) {
  if (!pool) {
    return;
  }
  await pool.query(
    `
      INSERT INTO warehouse_status (id, data, updated_at)
      VALUES (1, $1::jsonb, now())
      ON CONFLICT (id) DO UPDATE SET data = $1::jsonb, updated_at = now()
    `,
    [JSON.stringify(data ?? {})],
  );
}

function warehouseEventTimestamp(event) {
  const parsed = new Date(event?.timestamp);
  return Number.isNaN(parsed.getTime()) ? new Date() : parsed;
}

export async function insertWarehouseActivityEvents(events) {
  if (!pool || !Array.isArray(events) || !events.length) {
    return;
  }
  const values = [];
  const placeholders = events.map((event) => {
    values.push(JSON.stringify(event ?? {}), warehouseEventTimestamp(event));
    return `($${values.length - 1}::jsonb, $${values.length})`;
  });
  await pool.query(
    `INSERT INTO warehouse_activity_log (event, ts) VALUES ${placeholders.join(", ")}`,
    values,
  );
}

export async function getWarehouseStatus() {
  if (!pool) {
    return {};
  }
  const result = await pool.query("SELECT data FROM warehouse_status WHERE id = 1");
  return result.rows[0]?.data || {};
}

export async function getWarehouseActivityLog({ date, limit } = {}) {
  if (!pool) {
    return [];
  }
  const safeLimit = Number(limit) > 0 ? Math.min(Number(limit), 20000) : 5000;
  const result = date
    ? await pool.query(
      "SELECT event FROM warehouse_activity_log WHERE ts::date = $1 ORDER BY ts DESC LIMIT $2",
      [date, safeLimit],
    )
    : await pool.query(
      "SELECT event FROM warehouse_activity_log ORDER BY ts DESC LIMIT $1",
      [safeLimit],
    );
  return result.rows.map((row) => row.event).reverse();
}

export async function getFustActionsFromDatabase() {
  if (!pool) {
    return [];
  }

  const [actionsResult, documentsResult] = await Promise.all([
    pool.query("SELECT * FROM fust_actions"),
    pool.query("SELECT * FROM fust_action_documents"),
  ]);

  const documentsByAction = new Map();
  for (const docRow of documentsResult.rows) {
    if (!documentsByAction.has(docRow.action_id)) {
      documentsByAction.set(docRow.action_id, {});
    }
    documentsByAction.get(docRow.action_id)[docRow.document_kind] = {
      status: docRow.status || "missing",
      file_id: docRow.file_id || "",
      file_name: docRow.file_name || "",
      web_link: docRow.web_link || "",
      mime_type: docRow.mime_type || "",
      folder_id: docRow.folder_id || "",
      error: docRow.error || "",
      uploaded_at: docRow.uploaded_at ? new Date(docRow.uploaded_at).toISOString() : "",
      uploaded_by: docRow.uploaded_by || "",
    };
  }

  return actionsResult.rows.map((row) => fustActionRowFromDatabase(row, documentsByAction.get(row.id) || {}));
}

export async function getFustDatabaseStats() {
  if (!pool) {
    return {
      total_actions: 0,
      active_actions: 0,
      deleted_actions: 0,
      document_rows: 0,
    };
  }

  const [actionsResult, documentsResult] = await Promise.all([
    pool.query(`
      SELECT
        COUNT(*)::int AS total_actions,
        COUNT(*) FILTER (WHERE deleted = false)::int AS active_actions,
        COUNT(*) FILTER (WHERE deleted = true)::int AS deleted_actions
      FROM fust_actions
    `),
    pool.query("SELECT COUNT(*)::int AS document_rows FROM fust_action_documents"),
  ]);

  return {
    total_actions: Number(actionsResult.rows?.[0]?.total_actions || 0),
    active_actions: Number(actionsResult.rows?.[0]?.active_actions || 0),
    deleted_actions: Number(actionsResult.rows?.[0]?.deleted_actions || 0),
    document_rows: Number(documentsResult.rows?.[0]?.document_rows || 0),
  };
}

function jsonValue(value, fallback = {}) {
  if (value && typeof value === "object") {
    return value;
  }
  if (typeof value === "string") {
    try {
      return JSON.parse(value);
    } catch {
      return fallback;
    }
  }
  return fallback;
}

function hashLlmAgentKey(apiKey) {
  return crypto.createHash("sha256").update(String(apiKey || "")).digest("hex");
}

function mapLlmAgentRow(row) {
  return {
    agent_name: String(row?.agent_name || "").trim(),
    pc_name: String(row?.pc_name || "").trim(),
    model_name: String(row?.model_name || "").trim(),
    version: String(row?.version || "").trim(),
    status: String(row?.status || "").trim() || "offline",
    capabilities: jsonValue(row?.capabilities, []),
    meta: jsonValue(row?.meta, {}),
    last_seen_at: row?.last_seen_at ? new Date(row.last_seen_at).toISOString() : "",
    last_job_claimed_at: row?.last_job_claimed_at ? new Date(row.last_job_claimed_at).toISOString() : "",
    created_at: row?.created_at ? new Date(row.created_at).toISOString() : "",
    updated_at: row?.updated_at ? new Date(row.updated_at).toISOString() : "",
  };
}

// A job without its files (shelf_count photos, CSI documents, invoice
// workbooks, a generated PDF) -- for lists. SELECT * of the queue loaded
// every queued night's photos into memory on each refresh of the Shelf
// count monitor (every 30 s): Render "Ran out of memory (used over 2GB)".
const LLM_JOB_LIGHT_COLUMNS = `id, job_type, status, created_by, shipment_id, collection_id, document_kind,
  priority, attempt_count, max_attempts, agent_name,
  payload_json - 'vision_documents' - 'workbook_content_base64' - 'pdfs' AS payload_json,
  CASE WHEN result_json->'excel_pdf_result' ? 'content_base64'
    THEN jsonb_set(result_json, '{excel_pdf_result}', (result_json->'excel_pdf_result') - 'content_base64')
    ELSE result_json END AS result_json,
  error_text, created_at, claimed_at, finished_at, updated_at`;

// A finished / failed job as its result handlers need it: everything but
// the photos a shelf count (or vision) job carries -- read back whole they
// were tens of MB per job, many jobs a night.
const LLM_JOB_REPORT_COLUMNS = `id, job_type, status, created_by, shipment_id, collection_id, document_kind,
  priority, attempt_count, max_attempts, agent_name,
  payload_json - 'vision_documents' AS payload_json, result_json,
  error_text, created_at, claimed_at, finished_at, updated_at`;

function mapLlmJobRow(row) {
  return {
    id: String(row?.id || "").trim(),
    job_type: String(row?.job_type || "").trim(),
    status: String(row?.status || "").trim() || "pending",
    created_by: String(row?.created_by || "").trim(),
    shipment_id: String(row?.shipment_id || "").trim(),
    collection_id: String(row?.collection_id || "").trim(),
    document_kind: String(row?.document_kind || "").trim(),
    priority: Number(row?.priority || 0),
    attempt_count: Number(row?.attempt_count || 0),
    max_attempts: Number(row?.max_attempts || 3),
    agent_name: String(row?.agent_name || "").trim(),
    payload_json: jsonValue(row?.payload_json, {}),
    result_json: jsonValue(row?.result_json, {}),
    error_text: String(row?.error_text || "").trim(),
    created_at: row?.created_at ? new Date(row.created_at).toISOString() : "",
    claimed_at: row?.claimed_at ? new Date(row.claimed_at).toISOString() : "",
    finished_at: row?.finished_at ? new Date(row.finished_at).toISOString() : "",
    updated_at: row?.updated_at ? new Date(row.updated_at).toISOString() : "",
  };
}

export async function upsertLlmAgentHeartbeat(agent, apiKey) {
  if (!pool || !String(agent?.agent_name || "").trim() || !String(apiKey || "").trim()) {
    return null;
  }
  const result = await pool.query(
    `
      INSERT INTO llm_agents (
        agent_name, api_key_hash, pc_name, model_name, version, status, capabilities, meta,
        last_seen_at, updated_at
      )
      VALUES (
        $1, $2, $3, $4, $5, $6, $7::jsonb, $8::jsonb,
        now(), now()
      )
      ON CONFLICT (agent_name) DO UPDATE SET
        api_key_hash = EXCLUDED.api_key_hash,
        pc_name = EXCLUDED.pc_name,
        model_name = EXCLUDED.model_name,
        version = EXCLUDED.version,
        status = EXCLUDED.status,
        capabilities = EXCLUDED.capabilities,
        meta = EXCLUDED.meta,
        last_seen_at = now(),
        updated_at = now()
      RETURNING *
    `,
    [
      String(agent.agent_name || "").trim(),
      hashLlmAgentKey(apiKey),
      String(agent.pc_name || "").trim(),
      String(agent.model_name || "").trim(),
      String(agent.version || "").trim(),
      String(agent.status || "online").trim() || "online",
      JSON.stringify(Array.isArray(agent.capabilities) ? agent.capabilities : []),
      JSON.stringify(agent.meta && typeof agent.meta === "object" ? agent.meta : {}),
    ],
  );
  return mapLlmAgentRow(result.rows?.[0] || {});
}

export async function claimNextLlmJob(agentName, apiKey, options = {}) {
  if (!pool || !String(agentName || "").trim() || !String(apiKey || "").trim()) {
    return null;
  }
  const expectedHash = hashLlmAgentKey(apiKey);
  const client = await pool.connect();
  try {
    await client.query("BEGIN");
    const agentResult = await client.query(
      `
        SELECT *
        FROM llm_agents
        WHERE agent_name = $1 AND api_key_hash = $2
        FOR UPDATE
      `,
      [String(agentName || "").trim(), expectedHash],
    );
    const agentRow = agentResult.rows?.[0];
    if (!agentRow) {
      await client.query("ROLLBACK");
      return null;
    }

    // job_types is an explicit opt-in allowlist, sent only by a poller that
    // knows how to handle that specific type (e.g. the dedicated shelf-count
    // poller sends ["shelf_count"]) -- the existing poller was deliberately
    // left untouched and never sends this, so its own claiming behavior for
    // every job type it already knows is completely unaffected. The one
    // exception: "shelf_count" is never handed to a poller that didn't ask
    // for it by name, so an unrelated/older poller can never claim (and
    // wrongly fail) a job type it has no idea how to run. Same for
    // "king_export" (the King ERP delivery poller, king-poller-app), and
    // every "media_*" job (photos / videos / AI for Campagnes, run only by
    // the BEAST PC's media-poller-app).
    const allowedJobTypes = Array.isArray(options.jobTypes) ? options.jobTypes.filter(Boolean) : null;
    const jobResult = await client.query(
      `
        SELECT id
        FROM llm_jobs
        WHERE status = 'pending'
          AND attempt_count < max_attempts
          AND (
            ($1::text[] IS NOT NULL AND job_type = ANY($1::text[]))
            OR ($1::text[] IS NULL AND job_type NOT IN ('shelf_count', 'king_export') AND job_type NOT LIKE 'media\\_%')
          )
        ORDER BY priority DESC, created_at ASC
        LIMIT 1
        FOR UPDATE SKIP LOCKED
      `,
      [allowedJobTypes],
    );
    const jobRow = jobResult.rows?.[0];
    if (!jobRow) {
      await client.query(
        `
          UPDATE llm_agents
          SET status = $2, last_seen_at = now(), updated_at = now()
          WHERE agent_name = $1
        `,
        [String(agentName || "").trim(), String(options.agent_status || "idle").trim() || "idle"],
      );
      await client.query("COMMIT");
      return { agent: mapLlmAgentRow(agentRow), job: null };
    }

    const updatedJobResult = await client.query(
      `
        UPDATE llm_jobs
        SET
          status = 'claimed',
          agent_name = $2,
          claimed_at = now(),
          updated_at = now(),
          attempt_count = attempt_count + 1,
          error_text = ''
        WHERE id = $1
        RETURNING *
      `,
      [String(jobRow.id || "").trim(), String(agentName || "").trim()],
    );
    const updatedAgentResult = await client.query(
      `
        UPDATE llm_agents
        SET status = 'busy', last_seen_at = now(), last_job_claimed_at = now(), updated_at = now()
        WHERE agent_name = $1
        RETURNING *
      `,
      [String(agentName || "").trim()],
    );
    await client.query("COMMIT");
    return {
      agent: mapLlmAgentRow(updatedAgentResult.rows?.[0] || agentRow),
      job: mapLlmJobRow(updatedJobResult.rows?.[0] || {}),
    };
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}

export async function createLlmJob(job) {
  if (!pool) {
    throw new Error("Database is not initialized");
  }
  const jobId = String(job?.id || crypto.randomUUID()).trim();
  const result = await pool.query(
    `
      INSERT INTO llm_jobs (
        id, job_type, status, created_by, shipment_id, collection_id, document_kind,
        priority, attempt_count, max_attempts, agent_name, payload_json, result_json,
        error_text, created_at, updated_at
      )
      VALUES (
        $1, $2, 'pending', $3, $4, $5, $6,
        $7, 0, $8, '', $9::jsonb, '{}'::jsonb,
        '', now(), now()
      )
      RETURNING ${LLM_JOB_REPORT_COLUMNS}
    `,
    [
      jobId,
      String(job?.job_type || "").trim(),
      String(job?.created_by || "").trim(),
      String(job?.shipment_id || "").trim(),
      String(job?.collection_id || "").trim(),
      String(job?.document_kind || "").trim(),
      Number(job?.priority || 0),
      Math.max(1, Number(job?.max_attempts || 3)),
      JSON.stringify(job?.payload_json && typeof job.payload_json === "object" ? job.payload_json : {}),
    ],
  );
  return mapLlmJobRow(result.rows?.[0] || {});
}

export async function completeLlmJob(jobId, agentName, resultJson) {
  if (!pool) {
    throw new Error("Database is not initialized");
  }
  const result = await pool.query(
    `
      UPDATE llm_jobs
      SET
        status = 'done',
        result_json = $3::jsonb,
        finished_at = now(),
        updated_at = now(),
        error_text = ''
      WHERE id = $1
        AND agent_name = $2
      RETURNING ${LLM_JOB_REPORT_COLUMNS}
    `,
    [
      String(jobId || "").trim(),
      String(agentName || "").trim(),
      JSON.stringify(resultJson && typeof resultJson === "object" ? resultJson : {}),
    ],
  );
  return result.rows?.[0] ? mapLlmJobRow(result.rows[0]) : null;
}

export async function failLlmJob(jobId, agentName, errorText, allowRetry = false) {
  if (!pool) {
    throw new Error("Database is not initialized");
  }
  const result = await pool.query(
    `
      UPDATE llm_jobs
      SET
        status = CASE
          WHEN $4 = true AND attempt_count < max_attempts THEN 'pending'
          ELSE 'failed'
        END,
        agent_name = CASE
          WHEN $4 = true AND attempt_count < max_attempts THEN ''
          ELSE agent_name
        END,
        claimed_at = CASE
          WHEN $4 = true AND attempt_count < max_attempts THEN null
          ELSE claimed_at
        END,
        finished_at = CASE
          WHEN $4 = true AND attempt_count < max_attempts THEN null
          ELSE now()
        END,
        updated_at = now(),
        error_text = $3
      WHERE id = $1
        AND agent_name = $2
      RETURNING ${LLM_JOB_REPORT_COLUMNS}
    `,
    [
      String(jobId || "").trim(),
      String(agentName || "").trim(),
      String(errorText || "").trim(),
      allowRetry === true,
    ],
  );
  return result.rows?.[0] ? mapLlmJobRow(result.rows[0]) : null;
}

export async function getLlmQueueSnapshot() {
  if (!pool) {
    return {
      agents: [],
      jobs: [],
      summary: {
        total_jobs: 0,
        pending_jobs: 0,
        claimed_jobs: 0,
        failed_jobs: 0,
        done_jobs: 0,
        online_agents: 0,
      },
    };
  }
  const [agentsResult, jobsResult, summaryResult] = await Promise.all([
    pool.query("SELECT * FROM llm_agents ORDER BY agent_name ASC"),
    pool.query(`SELECT ${LLM_JOB_LIGHT_COLUMNS} FROM llm_jobs ORDER BY created_at DESC LIMIT 50`),
    pool.query(`
      SELECT
        COUNT(*)::int AS total_jobs,
        COUNT(*) FILTER (WHERE status = 'pending')::int AS pending_jobs,
        COUNT(*) FILTER (WHERE status = 'claimed')::int AS claimed_jobs,
        COUNT(*) FILTER (WHERE status = 'failed')::int AS failed_jobs,
        COUNT(*) FILTER (WHERE status = 'done')::int AS done_jobs,
        (SELECT COUNT(*)::int FROM llm_agents WHERE status IN ('online', 'idle', 'busy')) AS online_agents
      FROM llm_jobs
    `),
  ]);
  return {
    agents: (agentsResult.rows || []).map(mapLlmAgentRow),
    jobs: (jobsResult.rows || []).map(mapLlmJobRow),
    summary: {
      total_jobs: Number(summaryResult.rows?.[0]?.total_jobs || 0),
      pending_jobs: Number(summaryResult.rows?.[0]?.pending_jobs || 0),
      claimed_jobs: Number(summaryResult.rows?.[0]?.claimed_jobs || 0),
      failed_jobs: Number(summaryResult.rows?.[0]?.failed_jobs || 0),
      done_jobs: Number(summaryResult.rows?.[0]?.done_jobs || 0),
      online_agents: Number(summaryResult.rows?.[0]?.online_agents || 0),
    },
  };
}

// getLlmQueueSnapshot() caps at the 50 most recently created jobs across
// every job type, for the admin UI. That cap makes it useless for finding a
// specific stale job once enough other jobs (any type) have been created
// since -- an old excel_to_pdf job can silently fall out of that window
// while still stuck pending/claimed. This query is scoped to one job_type
// and only pending/claimed rows, so it stays small and complete regardless
// of total queue traffic.
// Finished jobs keep their whole payload/result forever otherwise --
// shelf_count photos (~5-10 MB per reference, every night), CSI audit
// documents, invoice workbooks, the generated invoice PDF (already saved as
// a file by then) and King export PDFs. That grew the database by hundreds
// of MB a week (suspected cause of Postgres crashing into "recovery mode").
// Strips just those file fields from jobs that finished more than
// `olderThanHours` ago; the job rows and every other field stay.
export async function compactFinishedLlmJobs(olderThanHours = 6) {
  if (!pool) {
    return 0;
  }
  const result = await pool.query(
    `
      UPDATE llm_jobs
      SET payload_json = payload_json - 'vision_documents' - 'workbook_content_base64' - 'pdfs',
          result_json = CASE
            WHEN result_json->'excel_pdf_result' ? 'content_base64'
              THEN jsonb_set(result_json, '{excel_pdf_result}', (result_json->'excel_pdf_result') - 'content_base64')
            ELSE result_json
          END
      WHERE status IN ('done', 'failed')
        AND updated_at < now() - make_interval(hours => $1)
        AND (
          payload_json ?| ARRAY['vision_documents', 'workbook_content_base64', 'pdfs']
          OR result_json->'excel_pdf_result' ? 'content_base64'
        )
    `,
    [Math.max(1, Number(olderThanHours) || 6)],
  );
  return result.rowCount || 0;
}

export async function getLlmJobById(jobId) {
  if (!pool || !String(jobId || "").trim()) {
    return null;
  }
  const result = await pool.query("SELECT * FROM llm_jobs WHERE id = $1", [String(jobId).trim()]);
  return result.rows?.[0] ? mapLlmJobRow(result.rows[0]) : null;
}

// A job finished whoever holds it now -- a King delivery reported after its
// claim moved on, or confirmed by finance in the app.
export async function completeLlmJobById(jobId, resultJson) {
  if (!pool) {
    throw new Error("Database is not initialized");
  }
  const result = await pool.query(
    `UPDATE llm_jobs SET status = 'done', result_json = $2::jsonb, finished_at = COALESCE(finished_at, now()), updated_at = now(), error_text = ''
      WHERE id = $1 RETURNING *`,
    [String(jobId || "").trim(), JSON.stringify(resultJson && typeof resultJson === "object" ? resultJson : {})],
  );
  return result.rows?.[0] ? mapLlmJobRow(result.rows[0]) : null;
}

// The King export rows of one batch.
// ---- Daily invoice-email import (Gmail) ----
export async function startInkoopMailRun({ runDate, trigger = "auto", createdBy = "" }) {
  if (!pool) return null;
  const result = await pool.query(
    "INSERT INTO inkoop_mail_runs (run_date, trigger, created_by) VALUES ($1::date, $2, $3) RETURNING id",
    [runDate, trigger, createdBy],
  );
  return result.rows[0]?.id || null;
}

export async function finishInkoopMailRun(id, fields) {
  if (!pool || !id) return;
  await pool.query(
    `UPDATE inkoop_mail_runs SET status = $2, emails_found = $3, emails_new = $4, invoices = $5, invoice_lines = $6, pdfs = $7,
       skipped = $8::jsonb, error_text = $9, attention_invoices = $10, finished_at = now() WHERE id = $1`,
    [id, fields.status || "done", fields.emails_found || 0, fields.emails_new || 0, fields.invoices || 0, fields.invoice_lines || 0, fields.pdfs || 0,
      JSON.stringify(fields.skipped || []), String(fields.error_text || "").slice(0, 2000), fields.attention_invoices || 0],
  );
}

// A day's daily run is there when one did not fail; a failed one (stopped,
// cut off by a restart) is tried again, at most 3 daily runs a day.
export async function hasInkoopMailAutoRun(runDate) {
  if (!pool) return true;
  const result = await pool.query(
    "SELECT count(*) FILTER (WHERE status <> 'failed')::int AS good, count(*)::int AS runs FROM inkoop_mail_runs WHERE run_date = $1::date AND trigger = 'auto'",
    [runDate],
  );
  const row = result.rows[0] || {};
  return (row.good || 0) > 0 || (row.runs || 0) >= 3;
}

// At start: a run still "running" was cut off by the restart (one server
// runs the import) -- marked failed so it is not shown running forever.
export async function failInterruptedInkoopMailRuns(startedBefore) {
  if (!pool) return 0;
  const result = await pool.query(
    "UPDATE inkoop_mail_runs SET status = 'failed', error_text = 'Stopped: the server restarted during the run', finished_at = now() WHERE status = 'running' AND started_at < $1::timestamptz",
    [startedBefore],
  );
  return result.rowCount || 0;
}

export async function getInkoopMailRuns(limit = 30) {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT id, to_char(run_date, 'YYYY-MM-DD') AS run_date, trigger, created_by, status, emails_found, emails_new, invoices, invoice_lines, pdfs,
            attention_invoices, skipped, error_text, started_at, finished_at FROM inkoop_mail_runs ORDER BY started_at DESC LIMIT $1`,
    [limit],
  );
  return result.rows;
}

export async function getInkoopMailImportedIds(messageIds) {
  if (!pool || !messageIds.length) return new Set();
  const result = await pool.query("SELECT message_id FROM inkoop_mail_messages WHERE message_id = ANY($1::text[])", [messageIds]);
  return new Set(result.rows.map((row) => row.message_id));
}

export async function saveInkoopMailMessages(rows) {
  if (!pool || !rows.length) return;
  for (const row of rows) {
    await pool.query(
      `INSERT INTO inkoop_mail_messages (message_id, mail_date, subject, status, run_id) VALUES ($1, $2::date, $3, $4, $5)
       ON CONFLICT (message_id) DO UPDATE SET status = EXCLUDED.status, run_id = EXCLUDED.run_id, imported_at = now()`,
      [row.message_id, row.mail_date || null, String(row.subject || "").slice(0, 500), row.status || "", row.run_id || null],
    );
  }
}

// Import naar King: per invoice date, the uploaded invoices not (yet) in
// King -- never sent, or the send failed -- since a date.
export async function getKingPendingDays(fromDate) {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT to_char(h.invoice_date, 'YYYY-MM-DD') AS date, COUNT(*)::int AS invoices, COALESCE(SUM(h.grand_total), 0)::float8 AS total,
            COUNT(*) FILTER (WHERE e.status = 'failed')::int AS failed
       FROM inkoop_invoice_headers h
       LEFT JOIN king_exports e ON e.invoice_number = h.invoice_number
      WHERE h.invoice_date >= $1::date AND (e.invoice_number IS NULL OR e.status = 'failed')
        AND NOT EXISTS (SELECT 1 FROM king_days_marked m WHERE m.day = h.invoice_date AND h.invoice_number = ANY(m.invoice_numbers))
      GROUP BY 1 ORDER BY 1 DESC`,
    [fromDate],
  );
  return result.rows;
}

// Mark a day done / skipped for King: its invoices not in King yet (now).
export async function markKingDay(day, { kind = "done", note = "", by = "" } = {}) {
  if (!pool) return null;
  const numbers = (await pool.query(
    `SELECT h.invoice_number FROM inkoop_invoice_headers h LEFT JOIN king_exports e ON e.invoice_number = h.invoice_number
      WHERE h.invoice_date = $1::date AND (e.invoice_number IS NULL OR e.status = 'failed')`,
    [day],
  )).rows.map((row) => row.invoice_number);
  const result = await pool.query(
    `INSERT INTO king_days_marked (day, kind, invoice_numbers, note, set_by, set_at) VALUES ($1::date, $2, $3::text[], $4, $5, now())
     ON CONFLICT (day) DO UPDATE SET kind = EXCLUDED.kind, note = EXCLUDED.note, set_by = EXCLUDED.set_by, set_at = now(),
       invoice_numbers = ARRAY(SELECT DISTINCT unnest(king_days_marked.invoice_numbers || EXCLUDED.invoice_numbers))
     RETURNING to_char(day, 'YYYY-MM-DD') AS day, kind, cardinality(invoice_numbers) AS invoices`,
    [day, kind, numbers, note, by],
  );
  return result.rows[0];
}

export async function unmarkKingDay(day) {
  if (!pool) return 0;
  return (await pool.query("DELETE FROM king_days_marked WHERE day = $1::date", [day])).rowCount;
}

export async function getKingMarkedDays(fromDate) {
  if (!pool) return [];
  const result = await pool.query(
    `SELECT to_char(day, 'YYYY-MM-DD') AS day, kind, cardinality(invoice_numbers)::int AS invoices, note, set_by, set_at
       FROM king_days_marked WHERE day >= $1::date ORDER BY day DESC`,
    [fromDate],
  );
  return result.rows;
}

export async function getKingExportBatch(batchId) {
  if (!pool || !batchId) return [];
  const result = await pool.query(
    `SELECT invoice_number, batch_id, stuknummer, extern_id, status, job_id, error_text, exported_by, exported_at, delivered_at
       FROM king_exports WHERE batch_id = $1`,
    [String(batchId)],
  );
  return result.rows;
}

export async function getActiveLlmJobsByType(jobType) {
  if (!pool) {
    return [];
  }
  const result = await pool.query(
    `SELECT ${LLM_JOB_LIGHT_COLUMNS} FROM llm_jobs WHERE job_type = $1 AND status IN ('pending', 'claimed') ORDER BY created_at ASC`,
    [String(jobType || "").trim()],
  );
  return (result.rows || []).map(mapLlmJobRow);
}

const databaseMigrations = [
  `
    CREATE TABLE IF NOT EXISTS fust_actions (
      id text PRIMARY KEY,
      type text NOT NULL,
      action_date date NOT NULL,
      week integer,
      day_name text,
      country text NOT NULL,
      customer_name text NOT NULL,
      customer_code text,
      connect_name text,
      remark text,
      fustbon_reference text,
      fustfactuur_reference text,
      dc integer NOT NULL DEFAULT 0,
      cctag integer NOT NULL DEFAULT 0,
      dcs integer NOT NULL DEFAULT 0,
      dco integer NOT NULL DEFAULT 0,
      pal integer NOT NULL DEFAULT 0,
      vk integer NOT NULL DEFAULT 0,
      deleted boolean NOT NULL DEFAULT false,
      created_by text,
      created_at timestamptz NOT NULL DEFAULT now(),
      confirmed_at timestamptz,
      confirmed_by text,
      import_source jsonb NOT NULL DEFAULT '{}'::jsonb,
      confirmation_reminder jsonb NOT NULL DEFAULT '{}'::jsonb,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS confirmed_at timestamptz
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS confirmed_by text
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS import_source jsonb NOT NULL DEFAULT '{}'::jsonb
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS confirmation_reminder jsonb NOT NULL DEFAULT '{}'::jsonb
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS deleted_at timestamptz
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS deleted_by text
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS sheet_sync jsonb NOT NULL DEFAULT '{}'::jsonb
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS email_sync jsonb NOT NULL DEFAULT '{}'::jsonb
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ADD COLUMN IF NOT EXISTS db_sync jsonb NOT NULL DEFAULT '{}'::jsonb
  `,
  `
    CREATE TABLE IF NOT EXISTS fust_action_documents (
      id bigserial PRIMARY KEY,
      action_id text NOT NULL REFERENCES fust_actions(id) ON DELETE CASCADE,
      document_kind text NOT NULL,
      status text NOT NULL DEFAULT 'missing',
      file_id text,
      file_name text,
      web_link text,
      mime_type text,
      folder_id text,
      error text,
      uploaded_at timestamptz,
      uploaded_by text,
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now(),
      UNIQUE(action_id, document_kind)
    )
  `,
  `
    ALTER TABLE IF EXISTS fust_action_documents
    DROP CONSTRAINT IF EXISTS fust_action_documents_action_id_fkey
  `,
  `
    ALTER TABLE IF EXISTS fust_action_documents
    ALTER COLUMN action_id TYPE text USING action_id::text
  `,
  `
    ALTER TABLE IF EXISTS fust_actions
    ALTER COLUMN id TYPE text USING id::text
  `,
  `
    DO $$
    BEGIN
      IF NOT EXISTS (
        SELECT 1
        FROM pg_constraint
        WHERE conname = 'fust_action_documents_action_id_fkey'
      ) THEN
        ALTER TABLE fust_action_documents
        ADD CONSTRAINT fust_action_documents_action_id_fkey
        FOREIGN KEY (action_id) REFERENCES fust_actions(id) ON DELETE CASCADE;
      END IF;
    END $$;
  `,
  `
    CREATE TABLE IF NOT EXISTS llm_agents (
      agent_name text PRIMARY KEY,
      api_key_hash text NOT NULL,
      pc_name text,
      model_name text,
      version text,
      status text NOT NULL DEFAULT 'offline',
      capabilities jsonb NOT NULL DEFAULT '[]'::jsonb,
      meta jsonb NOT NULL DEFAULT '{}'::jsonb,
      last_seen_at timestamptz,
      last_job_claimed_at timestamptz,
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS llm_jobs (
      id text PRIMARY KEY,
      job_type text NOT NULL,
      status text NOT NULL DEFAULT 'pending',
      created_by text,
      shipment_id text,
      collection_id text,
      document_kind text,
      priority integer NOT NULL DEFAULT 0,
      attempt_count integer NOT NULL DEFAULT 0,
      max_attempts integer NOT NULL DEFAULT 3,
      agent_name text NOT NULL DEFAULT '',
      payload_json jsonb NOT NULL DEFAULT '{}'::jsonb,
      result_json jsonb NOT NULL DEFAULT '{}'::jsonb,
      error_text text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      claimed_at timestamptz,
      finished_at timestamptz,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS ukdocs_csi_parsed_documents (
      id bigserial PRIMARY KEY,
      collection_id text NOT NULL,
      shipment_id text NOT NULL DEFAULT '',
      document_kind text NOT NULL,
      storage_name text NOT NULL,
      original_name text,
      content_type text,
      document_domain text,
      pcnu_number text,
      line_count integer NOT NULL DEFAULT 0,
      parsed_data_json jsonb NOT NULL DEFAULT 'null'::jsonb,
      meta_json jsonb NOT NULL DEFAULT '{}'::jsonb,
      parsed_at timestamptz NOT NULL DEFAULT now(),
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now(),
      UNIQUE(collection_id, document_kind, storage_name)
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS ukdocs_csi_parsed_document_rows (
      id bigserial PRIMARY KEY,
      document_id bigint NOT NULL REFERENCES ukdocs_csi_parsed_documents(id) ON DELETE CASCADE,
      row_index integer NOT NULL DEFAULT 0,
      source_kind text,
      source_document text,
      product_name text,
      botanical_name text,
      mapped_group text,
      commodity_code text,
      quantity numeric,
      package_count numeric,
      package_unit text,
      quantity_unit text,
      pcnu_number text,
      raw_row_json jsonb NOT NULL DEFAULT '{}'::jsonb,
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS ukdocs_csi_parsed_documents_lookup_idx
    ON ukdocs_csi_parsed_documents (collection_id, document_kind, storage_name)
  `,
  `
    CREATE INDEX IF NOT EXISTS ukdocs_csi_parsed_document_rows_document_idx
    ON ukdocs_csi_parsed_document_rows (document_id, row_index)
  `,
  // Single always-id=1 row (upserted) -- the warehouse dashboard only ever
  // needs the current snapshot, not per-location history.
  `
    CREATE TABLE IF NOT EXISTS warehouse_status (
      id integer PRIMARY KEY DEFAULT 1,
      data jsonb NOT NULL,
      updated_at timestamptz NOT NULL DEFAULT now(),
      CHECK (id = 1)
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS warehouse_activity_log (
      id bigserial PRIMARY KEY,
      event jsonb NOT NULL,
      ts timestamptz NOT NULL
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS warehouse_activity_log_ts_idx
    ON warehouse_activity_log (ts)
  `,
  `
    CREATE TABLE IF NOT EXISTS fust_reference_actions (
      id text PRIMARY KEY,
      action_date date NOT NULL,
      country text NOT NULL,
      code text NOT NULL,
      group_with text,
      carrier1_name text,
      carrier2_name text,
      matched_customer_name text,
      matched_connect_name text,
      matched_customer_code text,
      matched_by text,
      hours text,
      flo boolean,
      pla boolean,
      acc boolean,
      all_flag boolean,
      boxes integer,
      dc_planning integer,
      dc_actual integer,
      dcs integer,
      dco integer,
      cctag integer,
      vk integer,
      pal integer,
      raw jsonb NOT NULL,
      imported_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS fust_reference_actions_date_idx
    ON fust_reference_actions (action_date)
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_erp_lines (
      lot bigint PRIMARY KEY,
      erp_date date,
      pav text,
      suppl text,
      transp text,
      avc text,
      description text,
      pieces numeric,
      price numeric,
      t_price numeric,
      deb_no text,
      inv_no text,
      raw jsonb NOT NULL,
      imported_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_erp_lines_pav_idx ON inkoop_erp_lines (pav)
  `,
  // EPP list (read from Uniware by the recorder): per Connect lot its EPP
  // number; the last 6 digits are the brief number of the invoice line
  // when that one is numeric ("445726a" <- EPP 9100185445726).
  `
    CREATE TABLE IF NOT EXISTS inkoop_lot_epp (
      lot bigint PRIMARY KEY,
      epp text NOT NULL,
      source_file_name text,
      imported_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // The night action's popup (Shift+?) per lot: all its lines, the order
  // number (without the 3 digits Uniware adds) and the supplier's GLN.
  `ALTER TABLE IF EXISTS inkoop_lot_epp ADD COLUMN IF NOT EXISTS info text`,
  `ALTER TABLE IF EXISTS inkoop_lot_epp ADD COLUMN IF NOT EXISTS order_number text`,
  `ALTER TABLE IF EXISTS inkoop_lot_epp ADD COLUMN IF NOT EXISTS gln text`,
  `ALTER TABLE IF EXISTS inkoop_lot_epp ALTER COLUMN epp DROP NOT NULL`,
  // Every 13-digit number in the popup (a clock lot's transaction numbers):
  // one that is an invoice line's reference (VN, AAG, SS, ADJ) links them.
  `ALTER TABLE IF EXISTS inkoop_lot_epp ADD COLUMN IF NOT EXISTS refs text[]`,
  // Night action rows "Afgemeld" (no Connect lot: the message came after the
  // lot was entered by hand, or the lot was split): per TrNum the order
  // number, Aanv., product, boxes x per box and price -- the link between an
  // invoice line and a lot entered by hand.
  `
    CREATE TABLE IF NOT EXISTS inkoop_afgemeld_messages (
      trnum text PRIMARY KEY,
      msg_date date,
      order_number text,
      brief text,
      epp text,
      aanv text,
      vbn text,
      description text,
      boxes numeric,
      per_box numeric,
      price numeric,
      info text,
      source_file_name text,
      imported_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `CREATE INDEX IF NOT EXISTS inkoop_afgemeld_messages_date_idx ON inkoop_afgemeld_messages (msg_date)`,
  // The bottom bar's "Aanv.: x94478" (the grower's Kwekercod).
  `ALTER TABLE IF EXISTS inkoop_lot_epp ADD COLUMN IF NOT EXISTS aanv text`,
  // The list row's VBN code and Omschrijving (Uniware's product name).
  `ALTER TABLE IF EXISTS inkoop_lot_epp ADD COLUMN IF NOT EXISTS vbn text`,
  `ALTER TABLE IF EXISTS inkoop_lot_epp ADD COLUMN IF NOT EXISTS description text`,
  `ALTER TABLE IF EXISTS inkoop_lot_epp ADD COLUMN IF NOT EXISTS trnum text`,
  // "Levering BB" (a Connect Screen export of deliveries): per Connect lot
  // ("Prt") the FloraHolland brief number ("Info", F9NKFJ/F -> F9NKFJf) and
  // order number. A bridge for Connect lots that have no PAV of their own.
  `
    CREATE TABLE IF NOT EXISTS inkoop_levering_bb (
      lot bigint PRIMARY KEY,
      pav text NOT NULL,
      info text,
      order_nr text,
      vbn text,
      description text,
      quantity numeric,
      price numeric,
      fust text,
      source_file_name text,
      imported_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_erp_lines_suppl_idx ON inkoop_erp_lines (suppl)
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_erp_lines_date_idx ON inkoop_erp_lines (erp_date)
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_invoice_lines (
      id text PRIMARY KEY,
      invoice_number text NOT NULL,
      invoice_type text NOT NULL,
      reference_bt text,
      supplier_gln text,
      supplier_fh_number text,
      supplier_name text,
      description text,
      quantity numeric,
      unit_price numeric,
      total numeric,
      raw jsonb NOT NULL,
      source_file_name text,
      invoice_date date,
      imported_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_invoice_lines_reference_bt_idx ON inkoop_invoice_lines (reference_bt)
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_invoice_lines_supplier_name_idx ON inkoop_invoice_lines (supplier_name)
  `,
  // The invoice-number prefix (e.g. "063155") identifying which of our own
  // buying entities an invoice was billed to -- verified 1:1 against the
  // real InvoiceeParty name in the XML (company_name), so both ride
  // together as a single filterable dimension across the whole page.
  `
    ALTER TABLE inkoop_invoice_lines ADD COLUMN IF NOT EXISTS company_number text
  `,
  `
    ALTER TABLE inkoop_invoice_lines ADD COLUMN IF NOT EXISTS company_name text
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_invoice_lines_company_number_idx ON inkoop_invoice_lines (company_number)
  `,
  // The Calendar's per-day figures, computed once and read back (per
  // company; company '' = all). Rows for days an upload touches are
  // removed so they're recomputed; state_fingerprint marks which master
  // data (supplier links, groups, BW...) they were computed with.
  `
    CREATE TABLE IF NOT EXISTS inkoop_day_summaries (
      summary_date date NOT NULL,
      company text NOT NULL DEFAULT '',
      bucket jsonb NOT NULL,
      state_fingerprint text NOT NULL DEFAULT '',
      computed_at timestamptz NOT NULL DEFAULT now(),
      PRIMARY KEY (summary_date, company)
    )
  `,
  // The invoice-vs-ERP comparison, done once per day in the background and
  // stored -- every tab reads these instead of matching again on each page
  // load. status: pending (to do) / running / ready / failed; generation goes
  // up on every "do it again" (an upload, changed master data), so a result
  // computed from older data never ends up as ready; priority puts a day
  // someone is looking at first.
  `
    CREATE TABLE IF NOT EXISTS inkoop_match_days (
      match_date date PRIMARY KEY,
      status text NOT NULL DEFAULT 'pending',
      generation integer NOT NULL DEFAULT 0,
      priority smallint NOT NULL DEFAULT 0,
      fingerprint text NOT NULL DEFAULT '',
      result jsonb,
      aggregate jsonb,
      counts jsonb,
      error_text text NOT NULL DEFAULT '',
      attempts integer NOT NULL DEFAULT 0,
      duration_ms integer,
      queued_at timestamptz NOT NULL DEFAULT now(),
      computed_at timestamptz
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_match_days_queue_idx ON inkoop_match_days (status, priority DESC, match_date DESC)
  `,
  // The comparison's log book (Inkoop Settings): every time days were put
  // in the queue -- by whom, why, which days -- and every run of the
  // worker (how many days, how long, which failed). Kept 90 days.
  `
    CREATE TABLE IF NOT EXISTS inkoop_comparison_log (
      id bigserial PRIMARY KEY,
      at timestamptz NOT NULL DEFAULT now(),
      kind text NOT NULL DEFAULT '',
      who text NOT NULL DEFAULT '',
      what text NOT NULL DEFAULT '',
      why text NOT NULL DEFAULT '',
      days integer NOT NULL DEFAULT 0,
      date_from date,
      date_to date,
      duration_ms integer,
      detail jsonb
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_comparison_log_at_idx ON inkoop_comparison_log (at DESC)
  `,
  // The day's Track & Trace / follow-up lines, built once when the day is
  // compared (Track & Trace read a month of whole day results for them on
  // every load). issues_version on the day: which build of them it has
  // (0 = none yet: built on first read / in the background).
  `
    ALTER TABLE inkoop_match_days ADD COLUMN IF NOT EXISTS issues_version integer NOT NULL DEFAULT 0
  `,
  `
    ALTER TABLE inkoop_match_days ADD COLUMN IF NOT EXISTS issue_totals jsonb
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_day_issues (
      match_date date NOT NULL,
      ord integer NOT NULL,
      issue_type text NOT NULL DEFAULT '',
      explained boolean NOT NULL DEFAULT false,
      payload jsonb NOT NULL
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_day_issues_date_idx ON inkoop_day_issues (match_date, ord)
  `,
  // The day's Dashboard figures (per company, "" = all, "~other" = a
  // company not on the day): the mergeable sums the Dashboard adds up over
  // a period, instead of reading every day's whole result. views_version:
  // which build (0 = none yet).
  `
    ALTER TABLE inkoop_match_days ADD COLUMN IF NOT EXISTS views jsonb
  `,
  `
    ALTER TABLE inkoop_match_days ADD COLUMN IF NOT EXISTS views_version integer NOT NULL DEFAULT 0
  `,
  // Every comparison result line as a row (the Data tab filters these
  // across days: "all differences in September for grower X").
  `
    CREATE TABLE IF NOT EXISTS inkoop_match_rows (
      id bigserial PRIMARY KEY,
      match_date date NOT NULL,
      list text NOT NULL,
      company_number text NOT NULL DEFAULT '',
      invoice_number text NOT NULL DEFAULT '',
      invoice_type text NOT NULL DEFAULT '',
      pav text NOT NULL DEFAULT '',
      lot text NOT NULL DEFAULT '',
      supplier_code text NOT NULL DEFAULT '',
      supplier_name text NOT NULL DEFAULT '',
      description text NOT NULL DEFAULT '',
      invoice_quantity numeric,
      invoice_price numeric,
      invoice_total numeric,
      erp_quantity numeric,
      erp_price numeric,
      erp_total numeric,
      difference_total numeric,
      note text NOT NULL DEFAULT ''
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_match_rows_date_idx ON inkoop_match_rows (match_date, list)
  `,
  // Per Connect lot what the comparison made of it (one row per lot of each
  // result row; "a+b" split): kept with the day's result -- rewritten only
  // when that day is compared again -- so a day's Connect list reads it
  // straight by lot.
  `
    CREATE TABLE IF NOT EXISTS inkoop_match_lots (
      match_date date NOT NULL,
      lot text NOT NULL,
      list text NOT NULL,
      invoice_number text NOT NULL DEFAULT '',
      supplier_name text NOT NULL DEFAULT '',
      description text NOT NULL DEFAULT '',
      invoice_quantity numeric,
      invoice_total numeric,
      note text NOT NULL DEFAULT ''
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_match_lots_lot_idx ON inkoop_match_lots (lot)
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_match_lots_date_idx ON inkoop_match_lots (match_date)
  `,
  // One row per invoice with its totals, written at upload -- the Overview
  // reads these instead of adding up every line of the month.
  `
    CREATE TABLE IF NOT EXISTS inkoop_invoice_totals (
      invoice_number text NOT NULL,
      invoice_type text NOT NULL DEFAULT '',
      company_number text NOT NULL DEFAULT '',
      company_name text NOT NULL DEFAULT '',
      first_line_date date,
      line_count integer NOT NULL DEFAULT 0,
      summary_line_count integer NOT NULL DEFAULT 0,
      products numeric NOT NULL DEFAULT 0,
      emballage numeric NOT NULL DEFAULT 0,
      fees numeric NOT NULL DEFAULT 0,
      detail_total numeric NOT NULL DEFAULT 0,
      updated_at timestamptz NOT NULL DEFAULT now(),
      PRIMARY KEY (invoice_number, invoice_type)
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_invoice_totals_date_idx ON inkoop_invoice_totals (first_line_date)
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_issue_status (
      id text PRIMARY KEY,
      issue_type text NOT NULL,
      status text NOT NULL DEFAULT 'open',
      assigned_to text,
      note text,
      updated_by text,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // The follow-up menu: who has it (department: control / inkoop / finance;
  // none = control), a category ("High control"), a due date, the claim it
  // is in, when it was first handled, its day and what it looked like (a
  // line matched later still shows in a category's list).
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS department text`,
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS category text`,
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS due_date date`,
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS claim_id text`,
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS opened_at timestamptz`,
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS item_date date`,
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS snapshot jsonb`,
  // How a resolved line was verified (Geverifieerd): transport / invoice_diff
  // / other_costs -- the Verified tab sums them per kind.
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS resolution text`,
  // A claim (the supplier credits later): the amount to be credited and what
  // was agreed, changeable afterwards.
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS claim_amount numeric`,
  `ALTER TABLE IF EXISTS inkoop_issue_status ADD COLUMN IF NOT EXISTS claim_text text`,
  // Every change of a follow-up line or claim: who, when, what (from -> to)
  // and why -- for the bank. Never cleared by "start fresh".
  `
    CREATE TABLE IF NOT EXISTS inkoop_followup_events (
      id bigserial PRIMARY KEY,
      item_id text NOT NULL DEFAULT '',
      claim_id text NOT NULL DEFAULT '',
      at timestamptz NOT NULL DEFAULT now(),
      by_user text NOT NULL DEFAULT '',
      action text NOT NULL,
      from_value text NOT NULL DEFAULT '',
      to_value text NOT NULL DEFAULT '',
      note text NOT NULL DEFAULT ''
    )
  `,
  `CREATE INDEX IF NOT EXISTS inkoop_followup_events_item_idx ON inkoop_followup_events (item_id, at)`,
  `CREATE INDEX IF NOT EXISTS inkoop_followup_events_claim_idx ON inkoop_followup_events (claim_id, at)`,
  // A claim to a grower: some follow-up lines, asked -> credit note received
  // -> closed (or written off). Never cleared by "start fresh".
  `
    CREATE TABLE IF NOT EXISTS inkoop_claims (
      id bigserial PRIMARY KEY,
      grower text NOT NULL,
      department text NOT NULL DEFAULT 'finance',
      category text NOT NULL DEFAULT '',
      status text NOT NULL DEFAULT 'draft',
      amount_claimed numeric NOT NULL DEFAULT 0,
      amount_credited numeric,
      credit_note_number text NOT NULL DEFAULT '',
      item_ids text[] NOT NULL DEFAULT '{}',
      note text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      asked_at date,
      received_at date,
      closed_at date,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `CREATE INDEX IF NOT EXISTS inkoop_claims_grower_idx ON inkoop_claims (grower, status)`,
  // Files with no data that day by nature (no Communications or Levering BB
  // on a Sunday): marked by hand, they count as in for that day.
  `ALTER TABLE IF EXISTS inkoop_day_ready ADD COLUMN IF NOT EXISTS files_none text[] NOT NULL DEFAULT '{}'`,
  // Levering BB rows "gekoppeld" (no lot number, Connect linked them
  // itself): their brief numbers, so the day of their lots counts as having
  // its Levering BB (Connect data per day).
  `
    CREATE TABLE IF NOT EXISTS inkoop_levering_bb_linked (
      pav text PRIMARY KEY,
      info text NOT NULL DEFAULT '',
      order_nr text NOT NULL DEFAULT '',
      vbn text NOT NULL DEFAULT '',
      description text NOT NULL DEFAULT '',
      quantity numeric,
      price numeric,
      source_file_name text NOT NULL DEFAULT '',
      imported_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // A day marked by hand for the follow-up: 'ready' (all its data is in,
  // e.g. no Levering BB that day) or 'hold' (not yet).
  `
    CREATE TABLE IF NOT EXISTS inkoop_day_ready (
      ready_date date PRIMARY KEY,
      state text NOT NULL,
      note text NOT NULL DEFAULT '',
      set_by text NOT NULL DEFAULT '',
      set_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // One row per ERP purchase lot, carrying the "Dispatched to : <customer
  // code>" rows the ERP "Screen" export now interleaves after each lot --
  // where that lot's stock actually went. A separate, independently
  // scheduled upload from the day-to-day Klokfactuur/Connect/Handel
  // reconciliation ledger (inkoop_erp_lines) -- keyed the same way (lot) but
  // deliberately its own table, since it's sourced from its own dump file on
  // its own cadence, not tied to a specific invoice-compare run.
  `
    CREATE TABLE IF NOT EXISTS inkoop_dispatch_lots (
      lot bigint PRIMARY KEY,
      erp_date date,
      pav text,
      suppl text,
      description text,
      pieces numeric,
      price numeric,
      t_price numeric,
      dispatches jsonb NOT NULL DEFAULT '[]'::jsonb,
      imported_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_dispatch_lots_date_idx ON inkoop_dispatch_lots (erp_date)
  `,
  // Klant inzicht: our own product list (the product export) -- each
  // product's sales group, and its last sale. Merged on each upload, never
  // wiped.
  `
    CREATE TABLE IF NOT EXISTS inkoop_products (
      product_id text PRIMARY KEY,
      sales_group_id text,
      sales_group text,
      description text,
      height numeric,
      pot_size numeric,
      ready_for_sales text,
      on_list text,
      last_sale_date date,
      last_client text,
      last_price numeric,
      imported_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // A Connect lot's product name -> its sales group (worked out from the
  // product list: "Chr g Topspin" -> "topspin" = Chr g).
  `
    CREATE TABLE IF NOT EXISTS inkoop_product_names (
      name_key text PRIMARY KEY,
      sales_group text NOT NULL,
      products integer NOT NULL DEFAULT 0,
      other_groups jsonb NOT NULL DEFAULT '[]'::jsonb,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // A sales group's main group, set by hand in Settings (else suggested).
  `
    CREATE TABLE IF NOT EXISTS inkoop_sales_group_map (
      sales_group text PRIMARY KEY,
      main_group text NOT NULL,
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // Where a dispatch customer is (the klant gegevens export's place
  // columns) -- apart from the customer map, so it never re-compares a day.
  `
    CREATE TABLE IF NOT EXISTS inkoop_customer_places (
      code text PRIMARY KEY,
      city text NOT NULL DEFAULT '',
      postcode text NOT NULL DEFAULT '',
      address text NOT NULL DEFAULT '',
      country text NOT NULL DEFAULT '',
      departement text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // What each dispatch customer got per month, sales group and Connect T --
  // worked out from inkoop_dispatch_lots (a month at a time, rebuilt).
  `
    CREATE TABLE IF NOT EXISTS inkoop_customer_month (
      month date NOT NULL,
      customer_code text NOT NULL,
      sales_group text NOT NULL DEFAULT '',
      t text NOT NULL DEFAULT '',
      pieces numeric NOT NULL DEFAULT 0,
      value numeric NOT NULL DEFAULT 0,
      lots integer NOT NULL DEFAULT 0,
      min_price numeric,
      max_price numeric,
      PRIMARY KEY (month, customer_code, sales_group, t)
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_customer_month_customer_idx ON inkoop_customer_month (customer_code, month)
  `,
  // Where a row's group came from (the sales list, an invoice VBN code, the
  // product name) and the VBN level 1 (FH account) -- part of the key. The
  // table is worked out from the dispatches, so an older one is emptied and
  // rebuilt with the new key.
  `
    ALTER TABLE inkoop_customer_month ADD COLUMN IF NOT EXISTS src text NOT NULL DEFAULT ''
  `,
  `
    ALTER TABLE inkoop_customer_month ADD COLUMN IF NOT EXISTS level1 text NOT NULL DEFAULT ''
  `,
  `
    DO $$
    BEGIN
      IF NOT EXISTS (
        SELECT 1 FROM pg_index i JOIN pg_attribute a ON a.attrelid = i.indrelid AND a.attnum = ANY(i.indkey)
         WHERE i.indrelid = 'inkoop_customer_month'::regclass AND i.indisprimary AND a.attname = 'level1'
      ) THEN
        DELETE FROM inkoop_customer_month;
        ALTER TABLE inkoop_customer_month DROP CONSTRAINT IF EXISTS inkoop_customer_month_pkey;
        ALTER TABLE inkoop_customer_month ADD PRIMARY KEY (month, customer_code, sales_group, t, src, level1);
      END IF;
    END $$
  `,
  // The sales list (our sales export): each lot (Partij) with its
  // Productgroep and Asrt. Merged on each upload.
  `
    CREATE TABLE IF NOT EXISTS inkoop_lot_groups (
      lot bigint PRIMARY KEY,
      product_group text NOT NULL DEFAULT '',
      group_id text NOT NULL DEFAULT '',
      asrt text NOT NULL DEFAULT '',
      description text NOT NULL DEFAULT '',
      first_date date,
      lines integer NOT NULL DEFAULT 0,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // Each matched lot's invoice VBN code and FH account (worked out from the
  // match rows), and each VBN code's group (from the sales list's lots).
  `
    CREATE TABLE IF NOT EXISTS inkoop_lot_vbn (
      lot bigint PRIMARY KEY,
      vbn text NOT NULL,
      account text NOT NULL DEFAULT ''
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_vbn_groups (
      vbn text PRIMARY KEY,
      product_group text NOT NULL,
      asrt text NOT NULL DEFAULT '',
      lots integer NOT NULL DEFAULT 0,
      share numeric
    )
  `,
  // The Hoofdgroep (our selling groups: Chr t, Lilium, Fillers B, Green per
  // Bunch ...): the mapping's zoektermen, a lot's Hoofdgroep (from its sales
  // line's Omschrijving / Productgroep), a VBN code's, and the month figures
  // per Hoofdgroep. The month table is worked out from the dispatches, so an
  // older one is emptied and rebuilt with the new key (at start, by itself).
  `
    CREATE TABLE IF NOT EXISTS inkoop_hoofdgroep_terms (
      term text PRIMARY KEY,
      product text NOT NULL DEFAULT '',
      hoofdgroep text NOT NULL,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    ALTER TABLE inkoop_lot_groups ADD COLUMN IF NOT EXISTS hoofdgroep text NOT NULL DEFAULT ''
  `,
  // Every line of the sales list as it is (one per sale: day, Bedrijf,
  // Klant, the lot, quote code, Kweker, prices ...): extra info per lot and
  // the sales per quote code. Never read by the comparison. An upload
  // replaces the days it holds (never fewer than half the lines of a day).
  `
    CREATE TABLE IF NOT EXISTS inkoop_sales_lines (
      id bigserial PRIMARY KEY,
      sale_date date NOT NULL,
      lot bigint,
      bedrijf text NOT NULL DEFAULT '', type text NOT NULL DEFAULT '', credit text NOT NULL DEFAULT '', klant text NOT NULL DEFAULT '',
      asrt text NOT NULL DEFAULT '', artikelgroep text NOT NULL DEFAULT '', productgroep text NOT NULL DEFAULT '', omschrijving text NOT NULL DEFAULT '',
      potmaat text NOT NULL DEFAULT '', potsoort text NOT NULL DEFAULT '', invoice text NOT NULL DEFAULT '', quote_code text NOT NULL DEFAULT '',
      intern_code text NOT NULL DEFAULT '', fustcode text NOT NULL DEFAULT '', kweker text NOT NULL DEFAULT '', kweker_gln text NOT NULL DEFAULT '',
      gr_article_code text NOT NULL DEFAULT '',
      hoogte numeric, aantal numeric, per_unit numeric, stuks numeric,
      inkoop numeric, itotaal numeric, ink_incl numeric, iitotaal numeric, start_basis numeric, start_btotaal numeric,
      basis numeric, btotaal numeric, verkoop numeric, vtotaal numeric,
      source_file text NOT NULL DEFAULT '',
      imported_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  "CREATE INDEX IF NOT EXISTS inkoop_sales_lines_date_idx ON inkoop_sales_lines (sale_date)",
  "CREATE INDEX IF NOT EXISTS inkoop_sales_lines_lot_idx ON inkoop_sales_lines (lot) WHERE lot IS NOT NULL",
  "CREATE INDEX IF NOT EXISTS inkoop_sales_lines_quote_idx ON inkoop_sales_lines (quote_code, sale_date)",
  "CREATE INDEX IF NOT EXISTS inkoop_sales_lines_klant_idx ON inkoop_sales_lines (klant, sale_date)",
  // An upload's lines while it is read (by upload id), then moved day by
  // day into inkoop_sales_lines -- emptied afterwards; not in the backup.
  `
    CREATE TABLE IF NOT EXISTS inkoop_sales_lines_stage (
      upload_id text NOT NULL,
      line jsonb NOT NULL
    )
  `,
  "CREATE INDEX IF NOT EXISTS inkoop_sales_lines_stage_idx ON inkoop_sales_lines_stage (upload_id)",
  // Per lot what the sales list says about it (the value most of its lines
  // have): the real grower (Kweker; the GLN as info only), the full name,
  // group, height / pot, quote codes. Extra info only -- the comparison
  // never reads it.
  `
    CREATE TABLE IF NOT EXISTS inkoop_lot_sales (
      lot bigint PRIMARY KEY,
      kweker text NOT NULL DEFAULT '', kweker_gln text NOT NULL DEFAULT '', omschrijving text NOT NULL DEFAULT '',
      productgroep text NOT NULL DEFAULT '', artikelgroep text NOT NULL DEFAULT '', asrt text NOT NULL DEFAULT '',
      hoogte numeric, potmaat text NOT NULL DEFAULT '', fustcode text NOT NULL DEFAULT '',
      quote_codes text[] NOT NULL DEFAULT '{}', gr_article_code text NOT NULL DEFAULT '',
      first_date date, last_date date, lines integer NOT NULL DEFAULT 0, stuks numeric,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // 4-Attention invoices (PDF, uploaded in Track & Trace): kept as read, one
  // row per invoice and per line. Checked against Connect's 4TENS lots on
  // their own screen; the comparison does not read them (yet).
  `
    CREATE TABLE IF NOT EXISTS inkoop_attention_invoices (
      invoice_number text PRIMARY KEY,
      invoice_date date,
      lines_total numeric, base_total numeric, vat_total numeric, total numeric,
      orders integer NOT NULL DEFAULT 0, lines integer NOT NULL DEFAULT 0,
      btw jsonb NOT NULL DEFAULT '[]'::jsonb,
      file_name text NOT NULL DEFAULT '', uploaded_by text NOT NULL DEFAULT '',
      uploaded_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_attention_lines (
      invoice_number text NOT NULL,
      line_no integer NOT NULL,
      order_date date, order_number text NOT NULL DEFAULT '', klant text NOT NULL DEFAULT '',
      article text NOT NULL DEFAULT '', description text NOT NULL DEFAULT '', colour text NOT NULL DEFAULT '',
      pieces numeric, price numeric, total numeric,
      PRIMARY KEY (invoice_number, line_no)
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_attention_lines_date_idx ON inkoop_attention_lines (order_date)
  `,
  // A 4-Attention line linked by hand on the check card (its Connect lots),
  // or marked as having no Connect lot (own use). The check card only.
  `
    ALTER TABLE inkoop_mail_runs ADD COLUMN IF NOT EXISTS attention_invoices integer NOT NULL DEFAULT 0
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_attention_links (
      invoice_number text NOT NULL,
      line_no integer NOT NULL,
      lots text[] NOT NULL DEFAULT '{}',
      no_lot boolean NOT NULL DEFAULT false,
      note text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      PRIMARY KEY (invoice_number, line_no)
    )
  `,
  // Radio & Alarm: the last full setup the warehouse laptop sent (its
  // alarms.db stays the source of truth) -- shown while it is offline.
  `
    CREATE TABLE IF NOT EXISTS radio_snapshot (
      id integer PRIMARY KEY,
      data jsonb NOT NULL,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    ALTER TABLE inkoop_vbn_groups ADD COLUMN IF NOT EXISTS hoofdgroep text NOT NULL DEFAULT ''
  `,
  `
    ALTER TABLE inkoop_customer_month ADD COLUMN IF NOT EXISTS hoofdgroep text NOT NULL DEFAULT ''
  `,
  `
    DO $$
    BEGIN
      IF NOT EXISTS (
        SELECT 1 FROM pg_index i JOIN pg_attribute a ON a.attrelid = i.indrelid AND a.attnum = ANY(i.indkey)
         WHERE i.indrelid = 'inkoop_customer_month'::regclass AND i.indisprimary AND a.attname = 'hoofdgroep'
      ) THEN
        DELETE FROM inkoop_customer_month;
        ALTER TABLE inkoop_customer_month DROP CONSTRAINT IF EXISTS inkoop_customer_month_pkey;
        ALTER TABLE inkoop_customer_month ADD PRIMARY KEY (month, customer_code, sales_group, t, src, level1, hoofdgroep);
      END IF;
    END $$
  `,
  // The Hoofdgroepen themselves (Klant inzicht › Manage Hoofdgroepen): a
  // group can exist before it has a zoekterm, and has a note; every change
  // of the mapping by hand is logged.
  `
    CREATE TABLE IF NOT EXISTS inkoop_hoofdgroepen (
      name text PRIMARY KEY,
      note text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_hoofdgroep_log (
      id bigserial PRIMARY KEY,
      at timestamptz NOT NULL DEFAULT now(),
      user_name text NOT NULL DEFAULT '',
      action text NOT NULL,
      detail jsonb NOT NULL DEFAULT '{}'::jsonb
    )
  `,
  // One row per FloraHolland invoice: the totals King's journal export
  // needs (total incl. BTW, BTW per category, klok location) -- parsed from
  // the invoice XML header (see inkoop_veiling_worker.py
  // parse_invoice_header), which the per-line ledger doesn't carry.
  `
    CREATE TABLE IF NOT EXISTS inkoop_invoice_headers (
      invoice_number text PRIMARY KEY,
      invoice_type text,
      company_number text,
      company_name text,
      invoice_date date,
      grand_total numeric,
      currency text,
      vat_subtotals jsonb NOT NULL DEFAULT '[]'::jsonb,
      klok_location text,
      klok_locations jsonb NOT NULL DEFAULT '[]'::jsonb,
      source_file_name text,
      imported_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_invoice_headers_date_idx ON inkoop_invoice_headers (invoice_date)
  `,
  // Booking lines for invoices without per-product summary lines in the
  // stored invoice lines -- AI2 notas (from their Dagnota XML).
  `
    ALTER TABLE inkoop_invoice_headers ADD COLUMN IF NOT EXISTS king_summary jsonb NOT NULL DEFAULT '[]'::jsonb
  `,
  // What has been sent to King, per invoice -- the single source of truth
  // that keeps an invoice from being booked twice. Deliberately NOT cleared
  // by "Start fresh" (clearInkoopUploads): re-uploading an invoice later
  // must still know it already went to King.
  // Hourly compressed copies of the important state files (ukdocs-state.json
  // with every zending, fust-actions.json, ...): restorable from the app,
  // and safe in the database (its own backups) even if the disk is lost.
  `
    CREATE TABLE IF NOT EXISTS state_file_history (
      id bigserial PRIMARY KEY,
      file_name text NOT NULL,
      taken_at timestamptz NOT NULL DEFAULT now(),
      size_bytes bigint NOT NULL,
      sha256 text NOT NULL,
      records integer,
      data bytea NOT NULL
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS state_file_history_file_idx ON state_file_history (file_name, taken_at DESC)
  `,
  `
    CREATE TABLE IF NOT EXISTS king_exports (
      invoice_number text PRIMARY KEY,
      batch_id text NOT NULL,
      stuknummer integer,
      extern_id text,
      status text NOT NULL DEFAULT 'queued',
      job_id text,
      error_text text,
      exported_by text,
      exported_at timestamptz NOT NULL DEFAULT now(),
      delivered_at timestamptz,
      journal_json jsonb
    )
  `,
  // Days marked "done" for King by hand (imported before this menu, or
  // skipped): the invoices of that day at that moment leave the "Not yet in
  // King" list -- nothing is sent, king_exports and the stuknummer stay as
  // they are; an invoice of that day uploaded later shows again.
  `
    CREATE TABLE IF NOT EXISTS king_days_marked (
      day date PRIMARY KEY,
      kind text NOT NULL DEFAULT 'done',
      invoice_numbers text[] NOT NULL DEFAULT '{}',
      note text NOT NULL DEFAULT '',
      set_by text NOT NULL DEFAULT '',
      set_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // The daily invoice-email import (Gmail): every run, and every email it
  // imported (never imported twice).
  `
    CREATE TABLE IF NOT EXISTS inkoop_mail_runs (
      id bigserial PRIMARY KEY,
      run_date date NOT NULL,
      trigger text NOT NULL DEFAULT 'auto',
      created_by text NOT NULL DEFAULT '',
      status text NOT NULL DEFAULT 'running',
      emails_found integer NOT NULL DEFAULT 0,
      emails_new integer NOT NULL DEFAULT 0,
      invoices integer NOT NULL DEFAULT 0,
      invoice_lines integer NOT NULL DEFAULT 0,
      pdfs integer NOT NULL DEFAULT 0,
      skipped jsonb NOT NULL DEFAULT '[]'::jsonb,
      error_text text NOT NULL DEFAULT '',
      started_at timestamptz NOT NULL DEFAULT now(),
      finished_at timestamptz
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS inkoop_mail_runs_date_idx ON inkoop_mail_runs (run_date, trigger)
  `,
  `
    CREATE TABLE IF NOT EXISTS inkoop_mail_messages (
      message_id text PRIMARY KEY,
      mail_date date,
      subject text NOT NULL DEFAULT '',
      status text NOT NULL DEFAULT '',
      run_id bigint,
      imported_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS king_exports_batch_idx ON king_exports (batch_id)
  `,
  // Corrected design (superseding a first attempt that invented a new
  // per-trolley identity/ingest pipeline that turned out to be unnecessary):
  // warehouse_activity_log's own "scan_complete" events already carry
  // photoCount/rfidCount/trolleyCount per customer reference -- once
  // photoCount reaches trolleyCount, that reference's photos are complete
  // and ready to count, no new "trolley" concept or ingest route needed.
  // shelf_counts is therefore keyed by (customer_reference, date), not a
  // manufactured trolley id.
  //
  // This used to DROP TABLE shelf_counts/warehouse_trolley_scans here first,
  // to clear out the original attempt's shape (trolley_scan_id PRIMARY KEY),
  // which never held any real data since its RFID-portal ingest route was
  // never wired up externally. That was only ever meant to run once --
  // applyDatabaseMigrations re-runs this whole list on every server start
  // (confirmed real, and confirmed the actual bug: it silently wiped every
  // real shelf_counts row -- a full night's worth of LLM-counted
  // shelves/levels/confidence -- on every single deploy, forever, since an
  // unconditional DROP has no way to know the one-time cleanup it was meant
  // for already happened). Removed now that the old shape is long gone and
  // shelf_counts holds real production data that must survive a restart.
  // expected_average/deviation stay null in Phase 1 -- there is no manual
  // "expected count" config; a later training/derivation phase fills these
  // in from accumulated real counts, not a config screen.
  `
    CREATE TABLE IF NOT EXISTS shelf_counts (
      customer_reference text NOT NULL,
      nightly_run_date date NOT NULL,
      drive_folder_name text NOT NULL DEFAULT '',
      trolley_count integer NOT NULL DEFAULT 0,
      photo_count integer NOT NULL DEFAULT 0,
      shelf_count integer,
      level_count integer,
      confidence numeric,
      expected_average numeric,
      deviation numeric,
      extension_count integer,
      extension_expected numeric,
      extension_deviation numeric,
      status text NOT NULL DEFAULT 'pending',
      model_version text NOT NULL DEFAULT '',
      job_id text,
      error_text text NOT NULL DEFAULT '',
      processed_at timestamptz,
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now(),
      PRIMARY KEY (customer_reference, nightly_run_date)
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS shelf_counts_run_date_idx ON shelf_counts (nightly_run_date)
  `,
  // Trolley pole extensions (the "DCO" code) -- 0-4 per trolley, added when
  // a trolley is loaded high enough to need them. Counted by the same LLM
  // job as shelf_count/level_count, shadowed against Fust Planning's DCO
  // the same way shelf_count is shadowed against DC.
  `
    ALTER TABLE shelf_counts ADD COLUMN IF NOT EXISTS extension_count integer
  `,
  `
    ALTER TABLE shelf_counts ADD COLUMN IF NOT EXISTS extension_expected numeric
  `,
  `
    ALTER TABLE shelf_counts ADD COLUMN IF NOT EXISTS extension_deviation numeric
  `,
  // A reference can have several trolleys (trolley_count) -- the model is
  // told how many and returns one {shelves, levels, extensions} entry per
  // trolley next to the totals, so a multi-trolley count can be checked.
  `
    ALTER TABLE shelf_counts ADD COLUMN IF NOT EXISTS per_trolley jsonb
  `,
  // Side-by-side count from the trained YOLO shelf model (shelf-training,
  // run by shelf-poller-app next to the Ollama count) -- for comparison
  // only; shelf_count/level_count stay the official Ollama figures.
  `
    ALTER TABLE shelf_counts ADD COLUMN IF NOT EXISTS trained_model jsonb
  `,
  // Fust Planning's trolley count (DC) for the reference, next to the RFID
  // scan's own trolley_count -- expected_average holds the shelves (DCS).
  `
    ALTER TABLE shelf_counts ADD COLUMN IF NOT EXISTS expected_trolleys numeric
  `,
  // "Combined"/"Mixed" references (Halindeling app maincode) are loaded onto
  // their main code's trolleys and never photographed themselves -- the
  // main code they belong to.
  `
    ALTER TABLE shelf_counts ADD COLUMN IF NOT EXISTS combined_into text
  `,
  // One row per calendar day the nightly trigger has run for -- its own
  // existence for a given run_date is what makes the trigger idempotent
  // (skip if already run) while still being explicitly re-runnable (a
  // manual re-run for a specific date just calls the same function again).
  `
    CREATE TABLE IF NOT EXISTS shelf_count_nightly_runs (
      run_date date PRIMARY KEY,
      status text NOT NULL DEFAULT 'running',
      totals jsonb NOT NULL DEFAULT '{}'::jsonb,
      issues jsonb NOT NULL DEFAULT '[]'::jsonb,
      started_at timestamptz NOT NULL DEFAULT now(),
      completed_at timestamptz,
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // Tasks + chat between users (server/tasks.js, the floating widget).
  `
    CREATE TABLE IF NOT EXISTS app_tasks (
      id bigserial PRIMARY KEY,
      title text NOT NULL,
      body text NOT NULL DEFAULT '',
      assignee_user text,
      assignee_team text,
      created_by text NOT NULL DEFAULT '',
      priority text NOT NULL DEFAULT 'normal',
      due_date date,
      status text NOT NULL DEFAULT 'open',
      done_by text,
      done_at timestamptz,
      source text NOT NULL DEFAULT 'manual',
      source_key text UNIQUE,
      link jsonb NOT NULL DEFAULT '{}'::jsonb,
      repeat text NOT NULL DEFAULT 'none',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS app_tasks_open_idx ON app_tasks (status, assignee_user, assignee_team)
  `,
  `
    CREATE TABLE IF NOT EXISTS app_task_events (
      id bigserial PRIMARY KEY,
      task_id bigint NOT NULL,
      at timestamptz NOT NULL DEFAULT now(),
      by_user text NOT NULL DEFAULT '',
      action text NOT NULL,
      from_value text NOT NULL DEFAULT '',
      to_value text NOT NULL DEFAULT ''
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS app_task_events_task_idx ON app_task_events (task_id, id)
  `,
  `
    CREATE TABLE IF NOT EXISTS app_chat_messages (
      id bigserial PRIMARY KEY,
      channel text NOT NULL,
      from_user text NOT NULL,
      body text NOT NULL,
      at timestamptz NOT NULL DEFAULT now(),
      edited_at timestamptz,
      deleted boolean NOT NULL DEFAULT false
    )
  `,
  `
    CREATE INDEX IF NOT EXISTS app_chat_messages_channel_idx ON app_chat_messages (channel, id)
  `,
  `
    CREATE TABLE IF NOT EXISTS app_chat_reads (
      user_name text NOT NULL,
      channel text NOT NULL,
      last_read_id bigint NOT NULL DEFAULT 0,
      PRIMARY KEY (user_name, channel)
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS app_task_settings (
      key text PRIMARY KEY,
      value jsonb NOT NULL DEFAULT '{}'::jsonb,
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // ---- Campagnes (server/campaigns.js) -- monthly offer catalogue, grower
  // deals. Own tables only; nothing else reads or changes them.
  // A master article card: the steady conditions of an article (as the
  // invoice shows it), reused by every campaign it is offered in.
  `
    CREATE TABLE IF NOT EXISTS camp_articles (
      id bigserial PRIMARY KEY,
      name text NOT NULL DEFAULT '',
      name_fr text NOT NULL DEFAULT '',
      name_en text NOT NULL DEFAULT '',
      vbn_codes text[] NOT NULL DEFAULT '{}',
      product_id text NOT NULL DEFAULT '',
      hoofdgroep text NOT NULL DEFAULT '',
      sales_group text NOT NULL DEFAULT '',
      conditions jsonb NOT NULL DEFAULT '{}'::jsonb,
      growers jsonb NOT NULL DEFAULT '[]'::jsonb,
      match_rules jsonb NOT NULL DEFAULT '{}'::jsonb,
      photo_asset_ids text[] NOT NULL DEFAULT '{}',
      notes text NOT NULL DEFAULT '',
      archived boolean NOT NULL DEFAULT false,
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // One offer month: the campaign window runs before it (default the month
  // before), stage = where the month is in its timeline.
  `
    CREATE TABLE IF NOT EXISTS camp_campaigns (
      id bigserial PRIMARY KEY,
      offer_month text NOT NULL UNIQUE,
      title_fr text NOT NULL DEFAULT '',
      title_en text NOT NULL DEFAULT '',
      campaign_start date,
      campaign_end date,
      stage text NOT NULL DEFAULT 'selecting',
      deadlines jsonb NOT NULL DEFAULT '{}'::jsonb,
      notes text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // An article in a campaign: the month's own offer price / quantity.
  `
    CREATE TABLE IF NOT EXISTS camp_items (
      id bigserial PRIMARY KEY,
      campaign_id bigint NOT NULL REFERENCES camp_campaigns(id) ON DELETE CASCADE,
      article_id bigint NOT NULL REFERENCES camp_articles(id),
      status text NOT NULL DEFAULT 'shortlist',
      offer_price numeric,
      planned_qty numeric,
      sort_order integer NOT NULL DEFAULT 0,
      notes text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now(),
      UNIQUE (campaign_id, article_id)
    )
  `,
  // An agreement with a grower about an article in a campaign.
  `
    CREATE TABLE IF NOT EXISTS camp_grower_deals (
      id bigserial PRIMARY KEY,
      item_id bigint NOT NULL REFERENCES camp_items(id) ON DELETE CASCADE,
      grower_name text NOT NULL DEFAULT '',
      grower_code text NOT NULL DEFAULT '',
      grower_gln text NOT NULL DEFAULT '',
      grower_fh text NOT NULL DEFAULT '',
      status text NOT NULL DEFAULT 'idea',
      agreed_price numeric,
      qty_plan jsonb NOT NULL DEFAULT '[]'::jsonb,
      conditions jsonb NOT NULL DEFAULT '{}'::jsonb,
      valid_from date,
      valid_to date,
      next_action_at date,
      next_action text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS camp_grower_contacts (
      id bigserial PRIMARY KEY,
      deal_id bigint NOT NULL REFERENCES camp_grower_deals(id) ON DELETE CASCADE,
      at timestamptz NOT NULL DEFAULT now(),
      kind text NOT NULL DEFAULT 'note',
      note text NOT NULL DEFAULT '',
      by_user text NOT NULL DEFAULT ''
    )
  `,
  "CREATE INDEX IF NOT EXISTS camp_items_campaign_idx ON camp_items (campaign_id)",
  "CREATE INDEX IF NOT EXISTS camp_grower_deals_item_idx ON camp_grower_deals (item_id)",
  "CREATE INDEX IF NOT EXISTS camp_grower_contacts_deal_idx ON camp_grower_contacts (deal_id)",
  // Module settings (task target, default lead time) -- one jsonb row.
  `
    CREATE TABLE IF NOT EXISTS camp_settings (
      key text PRIMARY KEY,
      value jsonb NOT NULL DEFAULT '{}'::jsonb,
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // ---- Sales manager (server/sales.js): accounts (prospects + PT Connect
  // customers once used), intake forms (one-time shop link: only its sha256
  // is kept), visits and follow-ups.
  `
    CREATE TABLE IF NOT EXISTS sales_accounts (
      id bigserial PRIMARY KEY,
      status text NOT NULL DEFAULT 'prospect',
      connect_code text NOT NULL DEFAULT '',
      name text NOT NULL DEFAULT '',
      legal_form text NOT NULL DEFAULT '',
      nif text NOT NULL DEFAULT '',
      address text NOT NULL DEFAULT '',
      postcode text NOT NULL DEFAULT '',
      city text NOT NULL DEFAULT '',
      district text NOT NULL DEFAULT '',
      country text NOT NULL DEFAULT 'PT',
      phone text NOT NULL DEFAULT '',
      mobile text NOT NULL DEFAULT '',
      email text NOT NULL DEFAULT '',
      website text NOT NULL DEFAULT '',
      contact_name text NOT NULL DEFAULT '',
      contact_position text NOT NULL DEFAULT '',
      owner text NOT NULL DEFAULT '',
      salesman text NOT NULL DEFAULT '',
      notes text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  "CREATE INDEX IF NOT EXISTS sales_accounts_code_idx ON sales_accounts (upper(connect_code))",
  // Possible customers found online (OpenStreetMap) near our customers:
  // status 'lead', where they are, what kind of shop, and the customer they
  // were found near. source_ref = "osm:node/123" (one account per shop).
  "ALTER TABLE sales_accounts ADD COLUMN IF NOT EXISTS lat double precision",
  "ALTER TABLE sales_accounts ADD COLUMN IF NOT EXISTS lon double precision",
  "ALTER TABLE sales_accounts ADD COLUMN IF NOT EXISTS source text NOT NULL DEFAULT ''",
  "ALTER TABLE sales_accounts ADD COLUMN IF NOT EXISTS source_ref text NOT NULL DEFAULT ''",
  "ALTER TABLE sales_accounts ADD COLUMN IF NOT EXISTS shop_kind text NOT NULL DEFAULT ''",
  "ALTER TABLE sales_accounts ADD COLUMN IF NOT EXISTS near_customer text NOT NULL DEFAULT ''",
  "ALTER TABLE sales_accounts ADD COLUMN IF NOT EXISTS near_km real",
  "CREATE UNIQUE INDEX IF NOT EXISTS sales_accounts_source_ref_idx ON sales_accounts (source_ref) WHERE source_ref <> ''",
  // Where a customer's town is (Nominatim), so each town is looked up once.
  `
    CREATE TABLE IF NOT EXISTS sales_geo_cache (
      key text PRIMARY KEY,
      lat double precision,
      lon double precision,
      label text NOT NULL DEFAULT '',
      looked_up_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS sales_intakes (
      id bigserial PRIMARY KEY,
      account_id bigint REFERENCES sales_accounts(id) ON DELETE SET NULL,
      status text NOT NULL DEFAULT 'draft',
      data jsonb NOT NULL DEFAULT '{}'::jsonb,
      signature_png text NOT NULL DEFAULT '',
      signed_name text NOT NULL DEFAULT '',
      signed_position text NOT NULL DEFAULT '',
      signed_date date,
      authority_to_sign boolean NOT NULL DEFAULT false,
      token_hash text NOT NULL DEFAULT '',
      token_expires_at timestamptz,
      sent_to_email text NOT NULL DEFAULT '',
      submitted_at timestamptz,
      submitted_ip text NOT NULL DEFAULT '',
      approved_by text NOT NULL DEFAULT '',
      approved_at timestamptz,
      review_note text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  "CREATE INDEX IF NOT EXISTS sales_intakes_token_idx ON sales_intakes (token_hash) WHERE token_hash <> ''",
  `
    CREATE TABLE IF NOT EXISTS sales_visits (
      id bigserial PRIMARY KEY,
      account_id bigint NOT NULL REFERENCES sales_accounts(id) ON DELETE CASCADE,
      planned_date date NOT NULL,
      planned_time text NOT NULL DEFAULT '',
      salesman text NOT NULL DEFAULT '',
      purpose text NOT NULL DEFAULT '',
      status text NOT NULL DEFAULT 'planned',
      report text NOT NULL DEFAULT '',
      outcome text NOT NULL DEFAULT '',
      done_at timestamptz,
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  "CREATE INDEX IF NOT EXISTS sales_visits_date_idx ON sales_visits (planned_date)",
  "CREATE INDEX IF NOT EXISTS sales_visits_account_idx ON sales_visits (account_id)",
  `
    CREATE TABLE IF NOT EXISTS sales_followups (
      id bigserial PRIMARY KEY,
      account_id bigint NOT NULL REFERENCES sales_accounts(id) ON DELETE CASCADE,
      visit_id bigint REFERENCES sales_visits(id) ON DELETE SET NULL,
      due_date date,
      assigned_to text NOT NULL DEFAULT '',
      text text NOT NULL DEFAULT '',
      task_id bigint,
      done_at timestamptz,
      done_by text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  "CREATE INDEX IF NOT EXISTS sales_followups_account_idx ON sales_followups (account_id)",
  `
    CREATE TABLE IF NOT EXISTS sales_settings (
      key text PRIMARY KEY,
      value jsonb NOT NULL DEFAULT '{}'::jsonb,
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // The Connect customer cards (PT / ES) uploaded in Sales manager ›
  // Customers: address, postcode, contacts, credit limit ... per Connect code.
  // An upload only adds or fills in, never removes a card.
  `
    CREATE TABLE IF NOT EXISTS sales_customer_cards (
      code text PRIMARY KEY,
      account text NOT NULL DEFAULT '',
      country text NOT NULL DEFAULT '',
      data jsonb NOT NULL DEFAULT '{}'::jsonb,
      source_file text NOT NULL DEFAULT '',
      imported_by text NOT NULL DEFAULT '',
      imported_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // Connect's "Relatie Lijst" of all customers, old and current (Sales
  // manager › Customers upload): the ones without a card and without
  // purchases in the last 12 months show as former customers.
  `
    CREATE TABLE IF NOT EXISTS sales_former_customers (
      code text PRIMARY KEY,
      account text NOT NULL DEFAULT '',
      country text NOT NULL DEFAULT '',
      data jsonb NOT NULL DEFAULT '{}'::jsonb,
      source_file text NOT NULL DEFAULT '',
      imported_by text NOT NULL DEFAULT '',
      imported_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // Carriers (PT / ES transport companies) and which one delivers which
  // customer (Sales manager › Carriers). A carrier is never deleted, only
  // made inactive; seed_key marks the ones from the starting list.
  `
    CREATE TABLE IF NOT EXISTS sales_carriers (
      id bigserial PRIMARY KEY,
      name text NOT NULL,
      country text NOT NULL DEFAULT '',
      hq_town text NOT NULL DEFAULT '',
      hq_region text NOT NULL DEFAULT '',
      lat double precision,
      lon double precision,
      bases jsonb NOT NULL DEFAULT '[]'::jsonb,
      tags text[] NOT NULL DEFAULT '{}',
      description text NOT NULL DEFAULT '',
      website text NOT NULL DEFAULT '',
      phone text NOT NULL DEFAULT '',
      email text NOT NULL DEFAULT '',
      contact text NOT NULL DEFAULT '',
      notes text NOT NULL DEFAULT '',
      active boolean NOT NULL DEFAULT true,
      seed_key text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  "CREATE UNIQUE INDEX IF NOT EXISTS sales_carriers_seed_idx ON sales_carriers (seed_key) WHERE seed_key <> ''",
  // The carrier's own Connect customer codes (they are in Connect for their
  // invoices): those are left out of the customer lists.
  "ALTER TABLE sales_carriers ADD COLUMN IF NOT EXISTS connect_codes text[] NOT NULL DEFAULT '{}'",
  // customer_key: "c:<Connect code>" or "a:<sales account id>".
  `
    CREATE TABLE IF NOT EXISTS sales_customer_carriers (
      customer_key text NOT NULL,
      carrier_id bigint NOT NULL REFERENCES sales_carriers(id) ON DELETE CASCADE,
      role text NOT NULL DEFAULT 'main',
      note text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      PRIMARY KEY (customer_key, carrier_id)
    )
  `,
  // ---- Campagnes media (server/media.js) -- made on the BEAST PC.
  `
    CREATE TABLE IF NOT EXISTS media_themes (
      id bigserial PRIMARY KEY,
      key text NOT NULL UNIQUE,
      name text NOT NULL DEFAULT '',
      description text NOT NULL DEFAULT '',
      recipes text[] NOT NULL DEFAULT '{}',
      caption_prompt text NOT NULL DEFAULT '',
      hashtags text NOT NULL DEFAULT '',
      look jsonb NOT NULL DEFAULT '{}'::jsonb,
      music text NOT NULL DEFAULT '',
      cadence text NOT NULL DEFAULT '',
      autopilot boolean NOT NULL DEFAULT false,
      active boolean NOT NULL DEFAULT true,
      sort_order integer NOT NULL DEFAULT 0,
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // A photo in the Social Drive library (found by the BEAST's scan).
  `
    CREATE TABLE IF NOT EXISTS media_assets (
      id bigserial PRIMARY KEY,
      drive_id text NOT NULL UNIQUE,
      name text NOT NULL DEFAULT '',
      folder_path text NOT NULL DEFAULT '',
      mime text NOT NULL DEFAULT '',
      width integer,
      height integer,
      size bigint,
      taken_at timestamptz,
      thumb_id text NOT NULL DEFAULT '',
      tags text[] NOT NULL DEFAULT '{}',
      article_ids bigint[] NOT NULL DEFAULT '{}',
      theme_keys text[] NOT NULL DEFAULT '{}',
      scan_id text,
      missing boolean NOT NULL DEFAULT false,
      seen_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // Something the BEAST makes (a video / photo set) and its Drive outputs.
  `
    CREATE TABLE IF NOT EXISTS media_items (
      id bigserial PRIMARY KEY,
      title text NOT NULL DEFAULT '',
      theme_key text NOT NULL DEFAULT '',
      recipe text NOT NULL DEFAULT '',
      article_ids bigint[] NOT NULL DEFAULT '{}',
      campaign_id bigint,
      asset_ids bigint[] NOT NULL DEFAULT '{}',
      options jsonb NOT NULL DEFAULT '{}'::jsonb,
      status text NOT NULL DEFAULT 'draft',
      job_id text,
      outputs jsonb NOT NULL DEFAULT '[]'::jsonb,
      caption_fr text NOT NULL DEFAULT '',
      caption_en text NOT NULL DEFAULT '',
      hashtags text NOT NULL DEFAULT '',
      error text NOT NULL DEFAULT '',
      render_seconds numeric,
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  // A post on a platform: planned, approved, published (by hand for now).
  `
    CREATE TABLE IF NOT EXISTS social_posts (
      id bigserial PRIMARY KEY,
      media_item_id bigint REFERENCES media_items(id) ON DELETE SET NULL,
      platform text NOT NULL,
      scheduled_at timestamptz,
      posted_at timestamptz,
      status text NOT NULL DEFAULT 'planned',
      mode text NOT NULL DEFAULT 'manual',
      post_url text NOT NULL DEFAULT '',
      platform_post_id text NOT NULL DEFAULT '',
      caption text NOT NULL DEFAULT '',
      approved_by text NOT NULL DEFAULT '',
      notes text NOT NULL DEFAULT '',
      created_by text NOT NULL DEFAULT '',
      created_at timestamptz NOT NULL DEFAULT now(),
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS social_post_stats (
      post_id bigint NOT NULL REFERENCES social_posts(id) ON DELETE CASCADE,
      day date NOT NULL,
      views integer,
      reach integer,
      likes integer,
      comments integer,
      shares integer,
      saves integer,
      follows integer,
      clicks integer,
      source text NOT NULL DEFAULT 'manual',
      updated_by text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now(),
      PRIMARY KEY (post_id, day)
    )
  `,
  "CREATE INDEX IF NOT EXISTS media_items_campaign_idx ON media_items (campaign_id)",
  // Accounts posted to through the platforms' APIs (Meta: a Facebook Page
  // and its Instagram account, with the page token) -- server/social.js.
  `
    CREATE TABLE IF NOT EXISTS social_accounts (
      id bigserial PRIMARY KEY,
      platform text NOT NULL,
      account_id text NOT NULL,
      name text NOT NULL DEFAULT '',
      username text NOT NULL DEFAULT '',
      token text NOT NULL DEFAULT '',
      page_id text NOT NULL DEFAULT '',
      connected_by text NOT NULL DEFAULT '',
      disabled boolean NOT NULL DEFAULT false,
      updated_at timestamptz NOT NULL DEFAULT now(),
      UNIQUE (platform, account_id)
    )
  `,
  "ALTER TABLE social_posts ADD COLUMN IF NOT EXISTS account_id text NOT NULL DEFAULT ''",
  "ALTER TABLE social_posts ADD COLUMN IF NOT EXISTS error text NOT NULL DEFAULT ''",
  "ALTER TABLE social_posts ADD COLUMN IF NOT EXISTS publish_job_id text",
  "CREATE INDEX IF NOT EXISTS social_posts_item_idx ON social_posts (media_item_id)",
  // Backup by changes (see "Backup by changes" below): every added, changed
  // or deleted row of a backed-up table leaves a line here (a trigger), the
  // standby PC fetches them in batches and confirms each one.
  `
    CREATE TABLE IF NOT EXISTS backup_changes (
      seq bigserial PRIMARY KEY,
      table_name text NOT NULL,
      pk jsonb NOT NULL,
      changed_at timestamptz NOT NULL DEFAULT now(),
      batch_id bigint
    )
  `,
  "CREATE INDEX IF NOT EXISTS backup_changes_open_idx ON backup_changes (seq) WHERE batch_id IS NULL",
  "CREATE INDEX IF NOT EXISTS backup_changes_batch_idx ON backup_changes (batch_id)",
  // The log: every batch (and whole part) sent to the standby, and when it
  // confirmed having loaded it.
  `
    CREATE TABLE IF NOT EXISTS backup_sync_batches (
      id bigserial PRIMARY KEY,
      kind text NOT NULL DEFAULT 'changes',
      created_at timestamptz NOT NULL DEFAULT now(),
      last_sent_at timestamptz,
      sent_count integer NOT NULL DEFAULT 0,
      changes integer NOT NULL DEFAULT 0,
      upserts integer NOT NULL DEFAULT 0,
      deletes integer NOT NULL DEFAULT 0,
      bytes integer NOT NULL DEFAULT 0,
      confirmed_at timestamptz,
      note text NOT NULL DEFAULT ''
    )
  `,
  `
    CREATE TABLE IF NOT EXISTS backup_state (
      key text PRIMARY KEY,
      value text NOT NULL DEFAULT '',
      updated_at timestamptz NOT NULL DEFAULT now()
    )
  `,
];

// Every statement in databaseMigrations is idempotent (CREATE TABLE IF NOT
// EXISTS / ADD COLUMN IF NOT EXISTS / CREATE INDEX IF NOT EXISTS), so this is
// always safe to call again against an already-initialized pool -- notably
// after the standby PC restores a Postgres dump pulled from Render, which
// would otherwise leave the schema however that dump happened to look,
// until the next full server restart re-ran migrations.
// Indexes on big tables, built after the server is up: as a startup
// migration the invoice_date index on months of invoice lines (and waiting
// for the old instance still writing to that table) kept a deploy from
// opening its port within Render's limit. CONCURRENTLY doesn't block
// reads/writes; a failed attempt leaves an invalid index, dropped and
// rebuilt here.
const BACKGROUND_INDEXES = [
  // Every day-based Inkoop match looks invoice lines up by date -- without
  // this each lookup scanned every invoice line ever uploaded.
  { name: "inkoop_invoice_lines_date_idx", sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_invoice_lines_date_idx ON inkoop_invoice_lines (invoice_date)" },
  // The Overview sums lines per invoice number; the search links lines to
  // the dispatch dump by PAV.
  { name: "inkoop_invoice_lines_invoice_number_idx", sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_invoice_lines_invoice_number_idx ON inkoop_invoice_lines (invoice_number)" },
  { name: "inkoop_dispatch_lots_pav_idx", sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_dispatch_lots_pav_idx ON inkoop_dispatch_lots (pav)" },
  // "Contains" search (Search tab, Data tab filters).
  { name: "inkoop_invoice_lines_description_trgm", trigram: true, sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_invoice_lines_description_trgm ON inkoop_invoice_lines USING gin (description gin_trgm_ops)" },
  { name: "inkoop_invoice_lines_supplier_trgm", trigram: true, sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_invoice_lines_supplier_trgm ON inkoop_invoice_lines USING gin (supplier_name gin_trgm_ops)" },
  { name: "inkoop_erp_lines_description_trgm", trigram: true, sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_erp_lines_description_trgm ON inkoop_erp_lines USING gin (description gin_trgm_ops)" },
  { name: "inkoop_match_rows_description_trgm", trigram: true, sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_match_rows_description_trgm ON inkoop_match_rows USING gin (description gin_trgm_ops)" },
  { name: "inkoop_match_rows_supplier_idx", sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_match_rows_supplier_idx ON inkoop_match_rows (supplier_code, match_date)" },
  { name: "inkoop_invoice_lines_reference_date_idx", sql: "CREATE INDEX CONCURRENTLY IF NOT EXISTS inkoop_invoice_lines_reference_date_idx ON inkoop_invoice_lines (reference_bt, invoice_date)" },
];

export async function ensureBackgroundIndexes() {
  if (!pool) {
    return [];
  }
  const built = [];
  // Trigram indexes make "contains" searches (ILIKE '%naomi%') fast; they
  // need the pg_trgm extension -- without it those indexes are skipped.
  let trigram = true;
  try {
    await pool.query("CREATE EXTENSION IF NOT EXISTS pg_trgm");
  } catch (error) {
    trigram = false;
    console.warn(`pg_trgm not available, skipping the search indexes: ${error instanceof Error ? error.message : error}`);
  }
  for (const index of BACKGROUND_INDEXES) {
    if (index.trigram && !trigram) {
      continue;
    }
    const existing = await pool.query(
      "SELECT i.indisvalid FROM pg_class c JOIN pg_index i ON i.indexrelid = c.oid WHERE c.relname = $1",
      [index.name],
    );
    if (existing.rows[0]?.indisvalid) {
      continue;
    }
    if (existing.rows.length) {
      await pool.query(`DROP INDEX CONCURRENTLY IF EXISTS ${index.name}`);
    }
    try {
      await pool.query(index.sql);
      built.push(index.name);
    } catch (error) {
      // One index failing never blocks the others (retried next start).
      console.error(`Building index ${index.name} failed: ${error instanceof Error ? error.message : error}`);
    }
  }
  return built;
}

// Migrations run before the server opens its port, while the previous
// instance is still serving. "ADD COLUMN IF NOT EXISTS" / "CREATE INDEX IF
// NOT EXISTS" still take a table lock even when there's nothing to do, so a
// long query on the old instance made a deploy wait past Render's port-scan
// limit. Already-done ones are now skipped from the catalog (no lock), and
// any other statement waits at most MIGRATION_LOCK_TIMEOUT for its lock --
// if it can't get it, it's skipped this time (logged) and retried on the
// next start or restore.
const MIGRATION_LOCK_TIMEOUT = "15s";

async function migrationAlreadyApplied(client, sql) {
  const addColumn = /ALTER TABLE\s+(?:IF EXISTS\s+)?([a-z_]+)\s+ADD COLUMN IF NOT EXISTS\s+([a-z_]+)/i.exec(sql);
  if (addColumn && !/,\s*ADD/i.test(sql)) {
    const result = await client.query(
      "SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = $1 AND column_name = $2",
      [addColumn[1].toLowerCase(), addColumn[2].toLowerCase()],
    );
    return result.rows.length > 0;
  }
  const createIndex = /CREATE (?:UNIQUE )?INDEX IF NOT EXISTS\s+([a-z_0-9]+)/i.exec(sql);
  if (createIndex) {
    const result = await client.query("SELECT 1 FROM pg_class WHERE relname = $1 AND relkind = 'i'", [createIndex[1].toLowerCase()]);
    return result.rows.length > 0;
  }
  return false;
}

export async function applyDatabaseMigrations() {
  if (!pool) {
    return { ok: false, error: "Database pool is not initialized" };
  }
  const client = await pool.connect();
  try {
    await client.query(`SET lock_timeout = '${MIGRATION_LOCK_TIMEOUT}'`);
    for (const migration of databaseMigrations) {
      if (await migrationAlreadyApplied(client, migration)) {
        continue;
      }
      try {
        await client.query(migration);
      } catch (error) {
        if (error?.code === "55P03") {
          console.warn(`Migration skipped for now (table busy, lock not granted within ${MIGRATION_LOCK_TIMEOUT}): ${String(migration).trim().split("\n")[0].slice(0, 120)}`);
          continue;
        }
        throw error;
      }
    }
    return { ok: true, error: "" };
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) };
  } finally {
    await client.query("RESET lock_timeout").catch(() => {});
    client.release();
  }
}

export async function initializeDatabase() {
  if (!connectionString) {
    databaseStatus = {
      enabled: false,
      ready: false,
      error: "DATABASE_URL is not set",
    };
    return databaseStatus;
  }

  try {
    // A retry after a failed start replaces the pool of that attempt.
    if (pool) {
      const previous = pool;
      pool = null;
      await previous.end().catch(() => {});
    }
    pool = createPool();
    await pool.query("select 1");
    const migrationResult = await applyDatabaseMigrations();
    if (!migrationResult.ok) {
      throw new Error(migrationResult.error);
    }
    databaseStatus = {
      enabled: true,
      ready: true,
      error: "",
    };
  } catch (error) {
    databaseStatus = {
      enabled: true,
      ready: false,
      error: error instanceof Error ? error.message : String(error),
    };
    throw error;
  }

  return getDatabaseStatus();
}

// --- Standby backup snapshot, without pg_dump ---
// Render's pg_dump (15) refuses its own newer Postgres (18), and a native
// Render service can't install another version. So the standby copy is made
// through the normal connection instead: every table's rows as JSON lines,
// loaded on the office PC into the same tables (its own migrations create
// them) -- independent of either side's Postgres version.
const SNAPSHOT_BATCH_ROWS = 500;
const SNAPSHOT_BATCH_BYTES = 8 * 1024 * 1024;

const quoteIdent = (name) => `"${String(name).replace(/"/g, '""')}"`;

// Worked out from the other tables (the stored Inkoop comparison and its
// totals): not in the backup -- a day's result can be MBs, read 200 rows at
// a time that ran the server out of memory -- and rebuilt where it's loaded
// (a restore empties them, the comparison pipeline fills them again).
// inkoop_day_issues / inkoop_day_summaries: written with each compared day
// (Track & Trace lines, Calendar figures) -- derived the same way; the
// issues table made the standby's copy so big it took Render down (26-11).
const SNAPSHOT_DERIVED_TABLES = new Set(["inkoop_match_days", "inkoop_match_rows", "inkoop_match_lots", "inkoop_invoice_totals", "inkoop_day_issues", "inkoop_day_summaries", "inkoop_sales_lines_stage"]);

// Rows read per step: a state-file copy is several MB (its bytes as hex
// text), 200 at once was hundreds of MB in one read -- one at a time.
const SNAPSHOT_FETCH_ROWS_BY_TABLE = { state_file_history: 1, llm_jobs: 20 };

async function listPublicTablesParentsFirst(client) {
  const tables = (await client.query(
    `SELECT table_name FROM information_schema.tables WHERE table_schema = 'public' AND table_type = 'BASE TABLE' ORDER BY table_name`,
  )).rows.map((row) => row.table_name).filter((table) => !SNAPSHOT_DERIVED_TABLES.has(table) && !["backup_changes", "backup_sync_batches", "backup_state"].includes(table));
  const deps = (await client.query(`
    SELECT child.relname AS child, parent.relname AS parent
    FROM pg_constraint c
    JOIN pg_class child ON child.oid = c.conrelid
    JOIN pg_class parent ON parent.oid = c.confrelid
    JOIN pg_namespace n ON n.oid = child.relnamespace
    WHERE c.contype = 'f' AND n.nspname = 'public'
  `)).rows;
  // Parents before children, so foreign keys hold while loading.
  const ordered = [];
  const visit = (table, seen = new Set()) => {
    if (ordered.includes(table) || seen.has(table)) return;
    seen.add(table);
    for (const dep of deps) {
      if (dep.child === table && dep.parent !== table) visit(dep.parent, seen);
    }
    ordered.push(table);
  };
  tables.forEach((table) => visit(table));
  return ordered.filter((table) => tables.includes(table));
}

// Newline-delimited JSON: a header line, then per table a {"table"} line
// followed by one line per row -- handed line by line to `writeLine` (which
// may return a promise, for backpressure), never built up as one string: the
// whole database as one string ran Render out of memory (Oct 2026).
// Finished LLM jobs go without their payload/result (photos, PDFs, model
// output): a standby never re-runs those, and they're most of the size.
const SNAPSHOT_FETCH_ROWS = 200;

// Finished LLM jobs leave out payload/result *before* they're turned into
// JSON (to_jsonb(t) first would still build the whole photo payload).
async function snapshotRowSelect(client, table) {
  if (table !== "llm_jobs") {
    return `SELECT to_jsonb(t)::text AS row FROM ${quoteIdent(table)} t`;
  }
  const columns = (await client.query(
    `SELECT column_name FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'llm_jobs' ORDER BY ordinal_position`,
  )).rows.map((row) => row.column_name);
  const list = columns.map((column) => (["payload_json", "result_json"].includes(column)
    ? `CASE WHEN j.finished_at IS NOT NULL THEN '{}'::jsonb ELSE j.${quoteIdent(column)} END AS ${quoteIdent(column)}`
    : `j.${quoteIdent(column)}`)).join(", ");
  return `SELECT to_jsonb(t)::text AS row FROM (SELECT ${list} FROM llm_jobs j) t`;
}

// The copy for the standby in parts ("inkoop", "fust", ...): tables grouped by
// the first word of their name, and tables tied by a foreign key always in
// the same part (loading a part empties its tables with CASCADE -- a table
// pointing at one of them must come along, or it would be emptied too).
// The big tables get a part of their own. [{ name, tables }] parents first.
const SNAPSHOT_OWN_PART = { state_file_history: "state-history", llm_jobs: "llm-jobs" };

export async function listDatabaseSnapshotParts() {
  if (!pool) {
    throw new Error("Database is not initialized");
  }
  const client = await pool.connect();
  try {
    const tables = await listPublicTablesParentsFirst(client);
    const deps = (await client.query(`
      SELECT child.relname AS child, parent.relname AS parent
      FROM pg_constraint c
      JOIN pg_class child ON child.oid = c.conrelid
      JOIN pg_class parent ON parent.oid = c.confrelid
      JOIN pg_namespace n ON n.oid = child.relnamespace
      WHERE c.contype = 'f' AND n.nspname = 'public'
    `)).rows;
    const parent = new Map(tables.map((table) => [table, table]));
    const find = (table) => {
      while (parent.get(table) !== table) table = parent.get(table);
      return table;
    };
    const join = (a, b) => {
      if (!parent.has(a) || !parent.has(b)) return;
      const ra = find(a);
      const rb = find(b);
      if (ra !== rb) parent.set(rb, ra);
    };
    for (const dep of deps) join(dep.child, dep.parent);
    // Same area (first word), unless the table has a part of its own.
    const areaOf = (table) => SNAPSHOT_OWN_PART[table] || String(table).split("_")[0] || table;
    const firstOfArea = new Map();
    for (const table of tables) {
      if (SNAPSHOT_OWN_PART[table]) continue;
      const area = areaOf(table);
      if (firstOfArea.has(area)) join(firstOfArea.get(area), table);
      else firstOfArea.set(area, table);
    }
    const parts = new Map();
    for (const table of tables) {
      const root = find(table);
      if (!parts.has(root)) parts.set(root, []);
      parts.get(root).push(table);
    }
    // Named after the area of most of its tables.
    const used = new Set();
    return [...parts.values()].map((list) => {
      const counts = new Map();
      for (const table of list) counts.set(areaOf(table), (counts.get(areaOf(table)) || 0) + 1);
      let name = [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))[0][0];
      while (used.has(name)) name = `${name}-2`;
      used.add(name);
      return { name, tables: list };
    }).sort((a, b) => a.name.localeCompare(b.name));
  } finally {
    client.release();
  }
}

// onlyTables: just those tables (one part of the copy); else every table.
export async function exportDatabaseSnapshot(writeLine, { onlyTables = null } = {}) {
  if (!pool) {
    throw new Error("Database is not initialized");
  }
  const client = await pool.connect();
  try {
    // One consistent point in time across all tables.
    await client.query("BEGIN ISOLATION LEVEL REPEATABLE READ");
    // The first statement fixes the snapshot: the change lines of these
    // tables it sees are in this copy (backup by changes: not sent again).
    const tracked = Boolean((await client.query("SELECT to_regclass('public.backup_changes') AS t")).rows[0]?.t);
    const all = await listPublicTablesParentsFirst(client);
    const wanted = Array.isArray(onlyTables) ? new Set(onlyTables) : null;
    const tables = wanted ? all.filter((table) => wanted.has(table)) : all;
    if (tracked) {
      await client.query("UPDATE backup_changes SET batch_id = -1 WHERE batch_id IS NULL AND table_name = ANY($1::text[])", [tables]);
    }
    await writeLine(JSON.stringify({ format: "snappysjaak-db-snapshot", version: 1, created_at: new Date().toISOString(), tables }));
    for (const table of tables) {
      await writeLine(JSON.stringify({ table }));
      // A cursor reads the table straight through. The earlier
      // "ORDER BY ctid LIMIT/OFFSET" re-sorted the whole table for every
      // batch of 200 rows -- hundreds of full sorts of the big job table,
      // heavy enough to take Render's small Postgres down (Oct 2026:
      // "the database system is in recovery mode" loops).
      await client.query(`DECLARE snapshot_cursor NO SCROLL CURSOR FOR ${await snapshotRowSelect(client, table)}`);
      const fetchRows = SNAPSHOT_FETCH_ROWS_BY_TABLE[table] || SNAPSHOT_FETCH_ROWS;
      for (;;) {
        const { rows } = await client.query(`FETCH ${fetchRows} FROM snapshot_cursor`);
        for (const row of rows) {
          await writeLine(row.row);
        }
        if (rows.length < fetchRows) break;
      }
      await client.query("CLOSE snapshot_cursor");
    }
    await client.query("COMMIT");
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
}

// Replaces the local tables' contents with the snapshot, all in one
// transaction: either everything is the new copy or nothing changed.
// `lines` is an (async) iterable of the snapshot's lines, read one at a time
// so the whole copy never sits in memory as one string either.
// A copy that would lose data: in all its tables together less than half of
// the rows held here, or a table of 1000+ rows coming in empty. The history
// of state-file copies is thinned out on purpose, so it doesn't count.
const SNAPSHOT_SHRINK_IGNORE = new Set(["state_file_history"]);

function snapshotShrinkProblem(before, after) {
  let oldTotal = 0;
  let newTotal = 0;
  const emptied = [];
  for (const [table, oldCount] of Object.entries(before)) {
    if (SNAPSHOT_SHRINK_IGNORE.has(table)) continue;
    const newCount = Number(after[table] || 0);
    oldTotal += oldCount;
    newTotal += newCount;
    if (oldCount >= 1000 && newCount === 0) emptied.push(`${table} (${oldCount} rows here, 0 in the copy)`);
  }
  if (emptied.length) return `table(s) would be emptied: ${emptied.join(", ")}`;
  if (oldTotal >= 100 && newTotal < oldTotal * 0.5) return `the copy has ${newTotal} rows where this PC has ${oldTotal}`;
  return "";
}

// guard (default): refuse a copy that looks like data loss (see above).
export async function importDatabaseSnapshot(lines, { guard = true } = {}) {
  if (!pool) {
    throw new Error("Database is not initialized");
  }
  const iterator = lines[Symbol.asyncIterator] ? lines[Symbol.asyncIterator]() : lines[Symbol.iterator]();
  let first = await iterator.next();
  while (!first.done && !String(first.value).trim()) first = await iterator.next();
  const header = JSON.parse(first.done ? "{}" : first.value);
  if (header.format !== "snappysjaak-db-snapshot") {
    throw new Error("Not a SnappySjaak database snapshot");
  }
  const client = await pool.connect();
  const counts = {};
  try {
    await client.query("BEGIN");
    await client.query("SET LOCAL backup.applying = '1'");
    const localTables = new Set((await client.query(
      `SELECT table_name FROM information_schema.tables WHERE table_schema = 'public' AND table_type = 'BASE TABLE'`,
    )).rows.map((row) => row.table_name));
    const tables = (header.tables || []).filter((table) => localTables.has(table));
    // What this PC holds now, to compare with what came in (see below).
    const before = {};
    if (guard) {
      for (const name of tables) {
        before[name] = Number((await client.query(`SELECT count(*)::bigint AS n FROM ${quoteIdent(name)}`)).rows[0]?.n || 0);
      }
    }
    if (tables.length) {
      // The derived tables go too: they describe the data being replaced.
      const derived = [...SNAPSHOT_DERIVED_TABLES].filter((table) => localTables.has(table) && !tables.includes(table));
      await client.query(`TRUNCATE ${[...tables, ...derived].map(quoteIdent).join(", ")} RESTART IDENTITY CASCADE`);
    }
    const columnsOf = async (table) => (await client.query(
      `SELECT column_name FROM information_schema.columns WHERE table_schema = 'public' AND table_name = $1 AND is_generated = 'NEVER'`,
      [table],
    )).rows.map((row) => row.column_name);

    let table = null;
    let columns = [];
    let batch = [];
    let batchBytes = 0;
    const flush = async () => {
      if (!table || !batch.length) return;
      // Only columns present on both sides; a column only this PC has keeps
      // its default.
      const present = columns.filter((column) => Object.prototype.hasOwnProperty.call(batch[0], column));
      const list = present.map(quoteIdent).join(", ");
      await client.query(
        `INSERT INTO ${quoteIdent(table)} (${list}) SELECT ${list} FROM jsonb_populate_recordset(NULL::${quoteIdent(table)}, $1::jsonb)`,
        [JSON.stringify(batch)],
      );
      counts[table] = (counts[table] || 0) + batch.length;
      batch = [];
      batchBytes = 0;
    };
    for (let next = await iterator.next(); !next.done; next = await iterator.next()) {
      const line = next.value;
      if (!line || !String(line).trim()) continue;
      const parsed = JSON.parse(line);
      if (parsed && typeof parsed.table === "string" && Object.keys(parsed).length === 1) {
        await flush();
        table = localTables.has(parsed.table) ? parsed.table : null;
        columns = table ? await columnsOf(table) : [];
        if (table) counts[table] = 0;
        continue;
      }
      if (!table) continue;
      batch.push(parsed);
      batchBytes += line.length;
      if (batch.length >= SNAPSHOT_BATCH_ROWS || batchBytes >= SNAPSHOT_BATCH_BYTES) {
        await flush();
      }
    }
    await flush();

    // Never load a copy that looks like data loss (Render's database emptied
    // or broken): everything stays as it was (ROLLBACK) and the caller is
    // told why -- the standby would otherwise copy the loss over its own.
    if (guard) {
      const shrunk = snapshotShrinkProblem(before, counts);
      if (shrunk) {
        throw new Error(`REFUSED: ${shrunk} -- this copy was not loaded, the data here is unchanged.`);
      }
    }

    // Serial ids continue after the highest copied id.
    const sequences = (await client.query(`
      SELECT table_name, column_name FROM information_schema.columns
      WHERE table_schema = 'public' AND column_default LIKE 'nextval(%'
    `)).rows;
    for (const { table_name: seqTable, column_name: seqColumn } of sequences) {
      await client.query(
        `SELECT setval(pg_get_serial_sequence($1, $2), COALESCE((SELECT MAX(${quoteIdent(seqColumn)}) FROM ${quoteIdent(seqTable)}), 0) + 1, false)`,
        [`public.${quoteIdent(seqTable)}`, seqColumn],
      );
    }
    await client.query("COMMIT");
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
  return { tables: counts, snapshot_created_at: header.created_at || "" };
}

// ---------------------------------------------------------------------------
// Backup by changes. Every backed-up table has a trigger that writes one line
// per added / changed / deleted row into backup_changes (table + the row's
// key; a TRUNCATE leaves a {"__truncate": true} line). The standby PC asks for
// a batch: Render marks up to N open lines with a batch id and sends each
// row's CURRENT content (or "deleted" when the row is gone) -- so loading a
// batch twice is harmless. The PC loads it in one transaction and confirms;
// an unconfirmed batch is simply sent again. A whole part copied for the
// standby (its first copy, or a repair) marks the lines it already holds
// (batch -1) in the same snapshot it is read in. Confirmed lines are
// removed; the batches stay as the log (backup_sync_batches).
// Not tracked: the derived Inkoop tables (rebuilt on the PC), the job queue
// (photos/PDFs, temporary work), the state-file history (the files
// themselves are backed up), and these backup tables.
const BACKUP_TABLES = new Set(["backup_changes", "backup_sync_batches", "backup_state"]);
const BACKUP_UNTRACKED_TABLES = new Set([...SNAPSHOT_DERIVED_TABLES, ...BACKUP_TABLES, "llm_jobs", "state_file_history"]);
const BACKUP_TRIGGER = "backup_log_change_trg";
const BACKUP_TRUNCATE_TRIGGER = "backup_log_truncate_trg";

// The key columns of a table (its primary key), with their types.
async function backupKeyColumns(client, table) {
  return (await client.query(
    `SELECT a.attname AS name, format_type(a.atttypid, a.atttypmod) AS type
       FROM pg_index i
       JOIN pg_attribute a ON a.attrelid = i.indrelid AND a.attnum = ANY(i.indkey::int2[])
      WHERE i.indrelid = to_regclass($1) AND i.indisprimary
      ORDER BY array_position(i.indkey::int2[], a.attnum)`,
    [`public.${quoteIdent(table)}`],
  )).rows;
}

// The trigger function and a trigger on every tracked table (new tables get
// theirs at the next start). Each table on its own: a busy table is tried
// again next time. On the PC, loading a copy sets backup.applying, so its
// own loads are not logged.
export async function ensureBackupChangeTracking() {
  if (!pool) return { ok: false, error: "Database is not initialized" };
  const client = await pool.connect();
  const installed = [];
  const failed = [];
  const untracked = [];
  try {
    await client.query("SET lock_timeout = '5s'");
    await client.query(`
      CREATE OR REPLACE FUNCTION backup_log_change() RETURNS trigger LANGUAGE plpgsql AS $fn$
      DECLARE
        rec jsonb;
        old_rec jsonb;
        key jsonb := '{}'::jsonb;
        old_key jsonb := '{}'::jsonb;
        col text;
      BEGIN
        IF current_setting('backup.applying', true) = '1' THEN
          RETURN NULL;
        END IF;
        IF TG_OP = 'TRUNCATE' THEN
          INSERT INTO backup_changes (table_name, pk) VALUES (TG_TABLE_NAME, '{"__truncate": true}'::jsonb);
          RETURN NULL;
        END IF;
        IF TG_OP = 'DELETE' THEN rec := to_jsonb(OLD); ELSE rec := to_jsonb(NEW); END IF;
        FOREACH col IN ARRAY TG_ARGV LOOP
          key := key || jsonb_build_object(col, rec -> col);
        END LOOP;
        INSERT INTO backup_changes (table_name, pk) VALUES (TG_TABLE_NAME, key);
        -- A key that changed: the old key is gone.
        IF TG_OP = 'UPDATE' THEN
          old_rec := to_jsonb(OLD);
          FOREACH col IN ARRAY TG_ARGV LOOP
            old_key := old_key || jsonb_build_object(col, old_rec -> col);
          END LOOP;
          IF old_key <> key THEN
            INSERT INTO backup_changes (table_name, pk) VALUES (TG_TABLE_NAME, old_key);
          END IF;
        END IF;
        RETURN NULL;
      END
      $fn$
    `);
    const tables = await listPublicTablesParentsFirst(client);
    const existing = new Set((await client.query(
      `SELECT c.relname AS table_name, t.tgname FROM pg_trigger t JOIN pg_class c ON c.oid = t.tgrelid
        JOIN pg_namespace n ON n.oid = c.relnamespace
        WHERE n.nspname = 'public' AND t.tgname IN ($1, $2)`,
      [BACKUP_TRIGGER, BACKUP_TRUNCATE_TRIGGER],
    )).rows.map((row) => `${row.table_name}|${row.tgname}`));
    for (const table of tables) {
      if (BACKUP_UNTRACKED_TABLES.has(table)) continue;
      const keys = await backupKeyColumns(client, table);
      if (!keys.length) {
        untracked.push(table);
        continue;
      }
      try {
        if (!existing.has(`${table}|${BACKUP_TRIGGER}`)) {
          const args = keys.map((key) => `'${String(key.name).replace(/'/g, "''")}'`).join(", ");
          await client.query(`CREATE TRIGGER ${BACKUP_TRIGGER} AFTER INSERT OR UPDATE OR DELETE ON ${quoteIdent(table)} FOR EACH ROW EXECUTE PROCEDURE backup_log_change(${args})`);
          installed.push(table);
        }
        if (!existing.has(`${table}|${BACKUP_TRUNCATE_TRIGGER}`)) {
          await client.query(`CREATE TRIGGER ${BACKUP_TRUNCATE_TRIGGER} AFTER TRUNCATE ON ${quoteIdent(table)} FOR EACH STATEMENT EXECUTE PROCEDURE backup_log_change()`);
        }
      } catch (error) {
        failed.push(`${table}: ${error?.message || error}`);
      }
    }
    return { ok: !failed.length, installed, failed, untracked };
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error), installed, failed, untracked };
  } finally {
    await client.query("RESET lock_timeout").catch(() => {});
    client.release();
  }
}

// Which tables are tracked / not (no key, or left out on purpose), the open
// lines waiting, and Render's flag (a whole new copy needed after the log
// grew too long while the PC was away).
export async function getBackupChangesInfo() {
  if (!pool) throw new Error("Database is not initialized");
  const client = await pool.connect();
  try {
    if (!(await client.query("SELECT to_regclass('public.backup_changes') AS t")).rows[0]?.t) {
      return { tracking: false, tracked: [], untracked: [] };
    }
    const triggers = new Set((await client.query(
      `SELECT c.relname FROM pg_trigger t JOIN pg_class c ON c.oid = t.tgrelid JOIN pg_namespace n ON n.oid = c.relnamespace
        WHERE n.nspname = 'public' AND t.tgname = $1`,
      [BACKUP_TRIGGER],
    )).rows.map((row) => row.relname));
    const tables = (await listPublicTablesParentsFirst(client)).filter((table) => !BACKUP_TABLES.has(table));
    const open = (await client.query("SELECT count(*)::bigint AS n, min(changed_at) AS oldest FROM backup_changes WHERE batch_id IS NULL")).rows[0] || {};
    const state = Object.fromEntries((await client.query("SELECT key, value FROM backup_state")).rows.map((row) => [row.key, row.value]));
    const lastConfirmed = (await client.query("SELECT max(confirmed_at) AS at FROM backup_sync_batches WHERE confirmed_at IS NOT NULL")).rows[0]?.at || null;
    return {
      tracking: true,
      tracked: tables.filter((table) => triggers.has(table)),
      untracked: tables.filter((table) => !triggers.has(table)),
      open_changes: Number(open.n || 0),
      oldest_open: open.oldest || null,
      needs_full_since: state.needs_full_since || "",
      last_confirmed_at: lastConfirmed,
    };
  } finally {
    client.release();
  }
}

// The batch for the standby: the one it hasn't confirmed yet (sent again,
// with the rows as they are now), else a new one of up to `limit` open
// lines. Returns { batch_id, resent, tables: [{ table, keys, upserts,
// deletes }], truncated: [table], changes, has_more } -- tables parents
// first. null when there is nothing to send.
export async function takeBackupChangesBatch({ limit = 2000 } = {}) {
  if (!pool) throw new Error("Database is not initialized");
  const client = await pool.connect();
  try {
    let batchId = Number((await client.query(
      "SELECT id FROM backup_sync_batches WHERE kind = 'changes' AND confirmed_at IS NULL ORDER BY id DESC LIMIT 1",
    )).rows[0]?.id || 0);
    let changes = [];
    let resent = false;
    if (batchId) {
      changes = (await client.query("SELECT table_name, pk FROM backup_changes WHERE batch_id = $1 ORDER BY seq", [batchId])).rows;
      if (changes.length) resent = true;
      else {
        await client.query("DELETE FROM backup_sync_batches WHERE id = $1", [batchId]);
        batchId = 0;
      }
    }
    if (!batchId) {
      await client.query("BEGIN");
      batchId = Number((await client.query("INSERT INTO backup_sync_batches (kind) VALUES ('changes') RETURNING id")).rows[0].id);
      changes = (await client.query(
        `UPDATE backup_changes SET batch_id = $1
          WHERE seq IN (SELECT seq FROM backup_changes WHERE batch_id IS NULL ORDER BY seq LIMIT $2 FOR UPDATE SKIP LOCKED)
          RETURNING seq, table_name, pk`,
        [batchId, limit],
      )).rows.sort((a, b) => Number(a.seq) - Number(b.seq));
      if (!changes.length) {
        await client.query("ROLLBACK");
        return null;
      }
      await client.query("COMMIT");
    }
    // Each row once, by table.
    const byTable = new Map();
    const truncated = new Set();
    for (const change of changes) {
      if (change.pk && change.pk.__truncate) {
        truncated.add(change.table_name);
        continue;
      }
      if (!byTable.has(change.table_name)) byTable.set(change.table_name, new Map());
      byTable.get(change.table_name).set(JSON.stringify(change.pk), change.pk);
    }
    const order = await listPublicTablesParentsFirst(client);
    const tables = [];
    let upsertCount = 0;
    let deleteCount = 0;
    for (const table of order) {
      const wanted = byTable.get(table);
      if (!wanted) continue;
      const keys = await backupKeyColumns(client, table);
      if (!keys.length) continue;
      const keyList = [...wanted.values()];
      const definition = keys.map((key) => `${quoteIdent(key.name)} ${key.type}`).join(", ");
      const join = keys.map((key) => `t.${quoteIdent(key.name)} = k.${quoteIdent(key.name)}`).join(" AND ");
      const rows = (await client.query(
        `SELECT to_jsonb(t) AS row FROM ${quoteIdent(table)} t JOIN jsonb_to_recordset($1::jsonb) AS k(${definition}) ON ${join}`,
        [JSON.stringify(keyList)],
      )).rows.map((row) => row.row);
      const keyOf = (record) => JSON.stringify(keys.map((key) => record[key.name] ?? null));
      const found = new Set(rows.map(keyOf));
      const deletes = keyList.filter((key) => !found.has(keyOf(key)));
      upsertCount += rows.length;
      deleteCount += deletes.length;
      tables.push({ table, keys: keys.map((key) => key.name), upserts: rows, deletes });
    }
    const hasMore = Boolean((await client.query("SELECT 1 FROM backup_changes WHERE batch_id IS NULL LIMIT 1")).rows.length);
    await client.query(
      "UPDATE backup_sync_batches SET last_sent_at = now(), sent_count = sent_count + 1, changes = $2, upserts = $3, deletes = $4 WHERE id = $1",
      [batchId, changes.length, upsertCount, deleteCount],
    );
    return { batch_id: batchId, resent, tables, truncated: [...truncated], changes: changes.length, has_more: hasMore };
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
}

export async function noteBackupBatchBytes(batchId, bytes) {
  if (!pool || !batchId) return;
  await pool.query("UPDATE backup_sync_batches SET bytes = $2 WHERE id = $1", [batchId, Math.round(bytes) || 0]);
}

// A whole part handed to the standby: logged like a batch (kind "part:<name>").
export async function logBackupPartSent(name, { tables = [], bytes = 0 } = {}) {
  if (!pool) return 0;
  if (!(await pool.query("SELECT to_regclass('public.backup_sync_batches') AS t")).rows[0]?.t) return 0;
  return Number((await pool.query(
    "INSERT INTO backup_sync_batches (kind, last_sent_at, sent_count, bytes, note) VALUES ($1, now(), 1, $2, $3) RETURNING id",
    [`part:${name}`, Math.round(bytes) || 0, tables.join(", ").slice(0, 900)],
  )).rows[0]?.id || 0);
}

// The standby loaded it: confirmed (its lines can go).
export async function confirmBackupBatch(batchId, note = "") {
  if (!pool || !batchId) return false;
  const result = await pool.query(
    "UPDATE backup_sync_batches SET confirmed_at = COALESCE(confirmed_at, now()), note = CASE WHEN $2 = '' THEN note ELSE left($2, 900) END WHERE id = $1",
    [batchId, String(note || "")],
  );
  return result.rowCount > 0;
}

// Removes the lines the standby has (confirmed, or held by a whole part it
// was sent), keeps the log 90 days, and -- when the open lines pile up past
// `maxOpen` (the PC away for weeks) -- drops them and flags that the PC needs
// a whole new copy. onStandby: this PC serves no one, its own lines go.
export async function pruneBackupChanges({ maxOpen = 2000000, onStandby = false } = {}) {
  if (!pool) return { removed: 0 };
  if (!(await pool.query("SELECT to_regclass('public.backup_changes') AS t")).rows[0]?.t) return { removed: 0 };
  let removed = 0;
  const deleteRounds = async (sql, rounds) => {
    for (let round = 0; round < rounds; round += 1) {
      const result = await pool.query(sql);
      removed += result.rowCount;
      if (result.rowCount < 20000) break;
    }
  };
  if (onStandby) {
    await deleteRounds("DELETE FROM backup_changes WHERE seq IN (SELECT seq FROM backup_changes LIMIT 20000)", 50);
    return { removed };
  }
  await deleteRounds(
    `DELETE FROM backup_changes WHERE seq IN (
       SELECT c.seq FROM backup_changes c
        WHERE c.batch_id = -1 OR c.batch_id IN (SELECT id FROM backup_sync_batches WHERE confirmed_at IS NOT NULL)
        LIMIT 20000)`,
    50,
  );
  await pool.query("DELETE FROM backup_sync_batches WHERE created_at < now() - interval '90 days'");
  let flagged = false;
  const open = Number((await pool.query("SELECT count(*)::bigint AS n FROM backup_changes WHERE batch_id IS NULL")).rows[0]?.n || 0);
  if (open > maxOpen) {
    await pool.query(
      `INSERT INTO backup_state (key, value, updated_at) VALUES ('needs_full_since', $1, now())
       ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value, updated_at = now()`,
      [new Date().toISOString()],
    );
    await deleteRounds("DELETE FROM backup_changes WHERE seq IN (SELECT seq FROM backup_changes WHERE batch_id IS NULL LIMIT 20000)", 200);
    flagged = true;
  }
  return { removed, flagged };
}

export async function listBackupSyncBatches(limit = 60) {
  if (!pool) return [];
  if (!(await pool.query("SELECT to_regclass('public.backup_sync_batches') AS t")).rows[0]?.t) return [];
  return (await pool.query(
    `SELECT id, kind, created_at, last_sent_at, sent_count, changes, upserts, deletes, bytes, confirmed_at, note
       FROM backup_sync_batches ORDER BY id DESC LIMIT $1`,
    [Math.max(1, Math.min(500, Number(limit) || 60))],
  )).rows;
}

// Rows per tracked table (the weekly check: Render's counts against the PC's).
export async function backupTableCounts() {
  if (!pool) throw new Error("Database is not initialized");
  const client = await pool.connect();
  try {
    const tables = (await listPublicTablesParentsFirst(client)).filter((table) => !BACKUP_UNTRACKED_TABLES.has(table));
    const counts = {};
    for (const table of tables) {
      counts[table] = Number((await client.query(`SELECT count(*)::bigint AS n FROM ${quoteIdent(table)}`)).rows[0]?.n || 0);
    }
    return counts;
  } finally {
    client.release();
  }
}

// The PC side: one batch loaded in one transaction (deletes children first,
// then the rows parents first), not logged here. Refused (nothing changed,
// "REFUSED: ...") when it would delete more than half of a table of 1000+
// rows -- counting what was deleted in the last day (`priorDeletes`,
// { table: rows }) so small batches can't empty a table either.
// Returns { tables: { table: { upserts, deletes } }, truncated, dates: the
// days of the Inkoop rows that came in }.
// allowDeletesIn: tables an admin accepted the deletes of (no guard there).
export async function applyBackupChanges(batch, { priorDeletes = {}, guard = true, allowDeletesIn = [] } = {}) {
  if (!pool) throw new Error("Database is not initialized");
  const client = await pool.connect();
  const applied = {};
  const dates = new Set();
  try {
    await client.query("BEGIN");
    await client.query("SET LOCAL backup.applying = '1'");
    const localTables = new Set((await client.query(
      "SELECT table_name FROM information_schema.tables WHERE table_schema = 'public' AND table_type = 'BASE TABLE'",
    )).rows.map((row) => row.table_name));
    const parts = (batch.tables || []).filter((part) => localTables.has(part.table));
    // Deletes, children first.
    for (const part of [...parts].reverse()) {
      if (!part.deletes?.length) continue;
      const keys = await backupKeyColumns(client, part.table);
      if (!keys.length) continue;
      if (guard && !allowDeletesIn.includes(part.table)) {
        const before = Number((await client.query(`SELECT count(*)::bigint AS n FROM ${quoteIdent(part.table)}`)).rows[0]?.n || 0);
        const prior = Number(priorDeletes[part.table] || 0);
        const total = prior + part.deletes.length;
        if (total >= 1000 && total > (before + prior) * 0.5) {
          throw new Error(`REFUSED (${part.table}): this batch would delete ${part.deletes.length} row(s) of ${part.table} (${total} in the last day, the table holds ${before}) -- not loaded, the data here is unchanged.`);
        }
      }
      const definition = keys.map((key) => `${quoteIdent(key.name)} ${key.type}`).join(", ");
      const match = keys.map((key) => `t.${quoteIdent(key.name)} = k.${quoteIdent(key.name)}`).join(" AND ");
      const result = await client.query(
        `DELETE FROM ${quoteIdent(part.table)} t USING jsonb_to_recordset($1::jsonb) AS k(${definition}) WHERE ${match}`,
        [JSON.stringify(part.deletes)],
      );
      applied[part.table] = { upserts: 0, ...(applied[part.table] || {}), deletes: result.rowCount };
    }
    // The rows as they are now on Render, parents first.
    for (const part of parts) {
      if (!part.upserts?.length) continue;
      const keys = (await backupKeyColumns(client, part.table)).map((key) => key.name);
      if (!keys.length) continue;
      const columns = (await client.query(
        "SELECT column_name FROM information_schema.columns WHERE table_schema = 'public' AND table_name = $1 AND is_generated = 'NEVER'",
        [part.table],
      )).rows.map((row) => row.column_name);
      const present = columns.filter((column) => part.upserts.some((row) => Object.prototype.hasOwnProperty.call(row, column)));
      const list = present.map(quoteIdent).join(", ");
      const updates = present.filter((column) => !keys.includes(column)).map((column) => `${quoteIdent(column)} = EXCLUDED.${quoteIdent(column)}`);
      for (let start = 0; start < part.upserts.length; start += SNAPSHOT_BATCH_ROWS) {
        const slice = part.upserts.slice(start, start + SNAPSHOT_BATCH_ROWS);
        await client.query(
          `INSERT INTO ${quoteIdent(part.table)} (${list}) SELECT ${list} FROM jsonb_populate_recordset(NULL::${quoteIdent(part.table)}, $1::jsonb)
           ON CONFLICT (${keys.map(quoteIdent).join(", ")}) DO ${updates.length ? `UPDATE SET ${updates.join(", ")}` : "NOTHING"}`,
          [JSON.stringify(slice)],
        );
      }
      applied[part.table] = { deletes: 0, ...(applied[part.table] || {}), upserts: part.upserts.length };
      if (part.table.startsWith("inkoop_")) {
        for (const row of part.upserts) {
          for (const field of ["invoice_date", "erp_date", "msg_date", "item_date", "line_date"]) {
            const day = String(row[field] || "").slice(0, 10);
            if (/^\d{4}-\d{2}-\d{2}$/.test(day)) dates.add(day);
          }
        }
      }
    }
    // Serial ids go on after the highest id now here.
    const touched = Object.keys(applied);
    if (touched.length) {
      const sequences = (await client.query(
        `SELECT table_name, column_name FROM information_schema.columns
          WHERE table_schema = 'public' AND column_default LIKE 'nextval(%' AND table_name = ANY($1::text[])`,
        [touched],
      )).rows;
      for (const { table_name: seqTable, column_name: seqColumn } of sequences) {
        await client.query(
          `SELECT setval(pg_get_serial_sequence($1, $2), GREATEST(COALESCE((SELECT MAX(${quoteIdent(seqColumn)}) FROM ${quoteIdent(seqTable)}), 0), 1))`,
          [`public.${quoteIdent(seqTable)}`, seqColumn],
        );
      }
    }
    await client.query("COMMIT");
  } catch (error) {
    await client.query("ROLLBACK").catch(() => {});
    throw error;
  } finally {
    client.release();
  }
  return { tables: applied, truncated: batch.truncated || [], dates: [...dates].sort() };
}
