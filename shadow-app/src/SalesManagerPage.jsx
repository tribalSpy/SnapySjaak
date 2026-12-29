// Sales manager (Portugal first) -- phase 1: shop visits with reports and
// follow-ups, new-account intake forms (filled in here during a visit, or by
// the shop through a one-time link: PublicIntakePage, /intake/<token>), a
// light accounts list and the settings. Server: server/sales.js.
import React, { useCallback, useEffect, useRef, useState } from "react";
import { PT_DISTRICTS, ptDistrictForPostcode, validIban, validPtNif } from "./pt-districts.js";
import { IBERIA_ISLANDS, IBERIA_OUTLINE, PT_ES_BORDER, locateCustomer, nearestArea } from "./iberia-geo.js";

const TABS = [
  ["dashboard", "Dashboard"],
  ["visits", "Visits"],
  ["followups", "Follow-ups"],
  ["intakes", "New accounts"],
  ["customers", "Customers"],
  ["accounts", "Accounts"],
  ["carriers", "Carriers"],
  ["settings", "Settings"],
];
// One copy of the big lists (customers, carriers) for all tabs: a tab shows
// the last copy at once and fetches a new one only when it is older than 30 s,
// or after a change (force). Lives as long as the page is open.
const CUSTOMERS_URL = "/api/sales/customers";
const CARRIERS_URL = "/api/sales/carriers";
const salesDataCache = new Map();
function salesCached(url) {
  return salesDataCache.get(url)?.data || null;
}
function cachedSalesJson(apiJson, url, { force = false, fresh = false } = {}) {
  const entry = salesDataCache.get(url) || {};
  if (!force && !fresh && entry.promise) return entry.promise;
  if (!force && !fresh && entry.data && Date.now() - entry.at < 30 * 1000) return Promise.resolve(entry.data);
  const promise = apiJson(fresh ? `${url}?fresh=1` : url).then(
    (data) => { salesDataCache.set(url, { data, at: Date.now(), promise: null }); return data; },
    (error) => { salesDataCache.set(url, { ...(salesDataCache.get(url) || {}), promise: null }); throw error; },
  );
  salesDataCache.set(url, { ...entry, promise });
  return promise;
}

const LEGAL_FORMS = [
  ["sociedade", "Sociedade (Lda / SA)", "Company"],
  ["unipessoal", "Sociedade Unipessoal", "Single-member company"],
  ["eni", "Empresário em nome individual", "Sole trader"],
];
const PAYMENT_METHODS = [
  ["transfer", "Transferência bancária", "Bank transfer"],
  ["card", "Cartão de débito / crédito", "Debit / credit card"],
  ["request", "Outro, a pedido", "Other, on request"],
];
const OUTCOMES = ["", "Interested", "Order placed", "Not now", "Not interested", "Follow up later"];

function localIso(date = new Date()) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}
function addDays(iso, days) {
  const date = new Date(`${iso}T12:00:00`);
  date.setDate(date.getDate() + days);
  return localIso(date);
}
function mondayOf(iso) {
  const date = new Date(`${iso}T12:00:00`);
  const shift = (date.getDay() + 6) % 7;
  return addDays(iso, -shift);
}
function niceDay(iso) {
  if (!iso) return "";
  const date = new Date(`${String(iso).slice(0, 10)}T12:00:00`);
  return date.toLocaleDateString("en-GB", { weekday: "short", day: "2-digit", month: "short" });
}
function dayOnly(value) {
  return String(value || "").slice(0, 10);
}

// ---------------------------------------------------------------------------
// The intake form (the app and the shop's public page)

const EMPTY_INTAKE = {
  data: { legal_form: "sociedade", company_name: "", trading_name: "", nif: "", address: "", postcode: "", city: "", district: "", owner: "", contact_name: "",
    contact_position: "", phone: "", mobile: "", email: "", website: "", iban: "", bic: "", payment_method: "transfer", notes: "" },
  signature_png: "",
  signed_name: "",
  signed_position: "",
  signed_date: "",
  authority_to_sign: false,
  accept_terms: false,
};

function Bi({ pt, en }) {
  return <span className="sm-bi"><span>{pt}</span><small>{en}</small></span>;
}

// A finger / mouse signature on a canvas -> PNG data URL.
function SignaturePad({ value, onChange, disabled }) {
  const canvasRef = useRef(null);
  const drawing = useRef(false);
  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const context = canvas.getContext("2d");
    context.fillStyle = "#ffffff";
    context.fillRect(0, 0, canvas.width, canvas.height);
    if (value) {
      const image = new Image();
      image.onload = () => context.drawImage(image, 0, 0, canvas.width, canvas.height);
      image.src = value;
    }
    // Drawn once per value given from outside (cleared / loaded).
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [value === ""]);
  const point = (event) => {
    const canvas = canvasRef.current;
    const rect = canvas.getBoundingClientRect();
    return [((event.clientX - rect.left) / rect.width) * canvas.width, ((event.clientY - rect.top) / rect.height) * canvas.height];
  };
  const start = (event) => {
    if (disabled) return;
    drawing.current = true;
    canvasRef.current.setPointerCapture?.(event.pointerId);
    const context = canvasRef.current.getContext("2d");
    context.strokeStyle = "#111";
    context.lineWidth = 2.5;
    context.lineCap = "round";
    context.beginPath();
    context.moveTo(...point(event));
  };
  const move = (event) => {
    if (!drawing.current) return;
    const context = canvasRef.current.getContext("2d");
    context.lineTo(...point(event));
    context.stroke();
  };
  const end = () => {
    if (!drawing.current) return;
    drawing.current = false;
    onChange(canvasRef.current.toDataURL("image/png"));
  };
  return (
    <div className="sm-signature">
      <canvas ref={canvasRef} width={600} height={180} onPointerDown={start} onPointerMove={move} onPointerUp={end} onPointerLeave={end}
        style={{ touchAction: "none", opacity: disabled ? 0.7 : 1 }} aria-label="Signature" />
      {!disabled && <button type="button" className="link-button" onClick={() => onChange("")}>Limpar / Clear</button>}
    </div>
  );
}

function intakeProblemsOf(value) {
  const data = value.data;
  const problems = [];
  if (!data.company_name) problems.push("Nome da empresa / company name");
  if (!validPtNif(data.nif)) problems.push("NIF válido / valid NIF");
  if (!data.address || !/^\d{4}-\d{3}$/.test(data.postcode) || !data.city) problems.push("Morada, código postal 0000-000, localidade / address");
  if (!data.contact_name) problems.push("Pessoa de contacto / contact person");
  if (!String(data.email).includes("@")) problems.push("Email");
  if (data.iban && !validIban(data.iban)) problems.push("IBAN válido / valid IBAN");
  if (!value.accept_terms) problems.push("Aceitar condições / accept the terms");
  if (!value.signature_png) problems.push("Assinatura / signature");
  if (!value.signed_name) problems.push("Nome de quem assina / name of who signs");
  return problems;
}

export function IntakeForm({ value, onChange, settings, readOnly = false }) {
  const data = value.data;
  const setData = (key, next) => {
    const patch = { [key]: next };
    // The district follows the postcode while it was empty or suggested.
    if (key === "postcode") {
      const suggested = ptDistrictForPostcode(next);
      if (suggested && (!data.district || data.district === ptDistrictForPostcode(data.postcode))) patch.district = suggested;
    }
    onChange({ ...value, data: { ...data, ...patch } });
  };
  const field = (key, pt, en, props = {}) => (
    <label className={props.wide ? "sm-wide" : undefined}>
      <Bi pt={pt} en={en} />
      <input value={data[key] || ""} onChange={(event) => setData(key, event.target.value)} disabled={readOnly} {...(props.input || {})} />
      {props.hint}
    </label>
  );
  const nifBad = data.nif && !validPtNif(data.nif);
  const ibanBad = data.iban && !validIban(data.iban);
  return (
    <div className="sm-intake">
      <header className="sm-intake-head">
        {settings?.logo && <img src={settings.logo} alt="" className="sm-intake-logo" />}
        <div className="sm-intake-seller">
          <strong>{settings?.seller_name}</strong>
          <span>{settings?.seller_address}</span>
          <span>{[settings?.seller_phone, settings?.seller_email].filter(Boolean).join(" · ")}</span>
          {settings?.seller_vat && <span>NIF/VAT {settings.seller_vat}</span>}
        </div>
      </header>
      <h3>Pedido de abertura de conta <small>Account application form</small></h3>

      <fieldset className="sm-fieldset">
        <legend><Bi pt="Tipo de empresa" en="Type of business" /></legend>
        <div className="sm-radio-row">
          {LEGAL_FORMS.map(([key, pt, en]) => (
            <label key={key} className="sm-radio">
              <input type="radio" name="legal_form" checked={data.legal_form === key} onChange={() => setData("legal_form", key)} disabled={readOnly} />
              <Bi pt={pt} en={en} />
            </label>
          ))}
        </div>
      </fieldset>

      <fieldset className="sm-fieldset sm-grid">
        <legend><Bi pt="Empresa" en="Business" /></legend>
        {field("company_name", "Nome da empresa", "Business name", { wide: true })}
        {field("trading_name", "Nome comercial (loja)", "Trading name (shop)", { wide: true })}
        {field("nif", "NIF", "VAT / tax number", { input: { inputMode: "numeric", maxLength: 11 }, hint: nifBad ? <small className="money-loss">NIF inválido / not valid</small> : null })}
        {field("owner", "Proprietário(s) / gerente", "Business owner(s)")}
        {field("address", "Morada", "Trading address", { wide: true })}
        {field("postcode", "Código postal", "Postcode", { input: { placeholder: "0000-000", maxLength: 8 } })}
        {field("city", "Localidade", "Town / city")}
        <label>
          <Bi pt="Distrito" en="District" />
          <select value={data.district || ""} onChange={(event) => setData("district", event.target.value)} disabled={readOnly}>
            <option value="">--</option>
            {PT_DISTRICTS.map((district) => <option key={district} value={district}>{district}</option>)}
          </select>
          {data.postcode && data.district && data.district === ptDistrictForPostcode(data.postcode) && <small className="muted">pelo código postal / from the postcode</small>}
        </label>
        {field("website", "Website", "Website")}
      </fieldset>

      <fieldset className="sm-fieldset sm-grid">
        <legend><Bi pt="Contacto" en="Contact" /></legend>
        {field("contact_name", "Pessoa de contacto", "Contact person")}
        {field("contact_position", "Cargo", "Position")}
        {field("phone", "Telefone", "Telephone", { input: { inputMode: "tel" } })}
        {field("mobile", "Telemóvel", "Mobile", { input: { inputMode: "tel" } })}
        {field("email", "Email", "Email address", { wide: true, input: { type: "email" } })}
      </fieldset>

      <fieldset className="sm-fieldset sm-grid">
        <legend><Bi pt="Banco e pagamento" en="Bank and payment" /></legend>
        {field("iban", "IBAN", "IBAN (on your bank statement)", { wide: true, hint: ibanBad ? <small className="money-loss">IBAN inválido / not valid</small> : null })}
        {field("bic", "BIC / SWIFT", "BIC code")}
        <div className="sm-wide">
          <Bi pt="Como vai pagar?" en="How will you pay?" />
          <div className="sm-radio-row">
            {PAYMENT_METHODS.map(([key, pt, en]) => (
              <label key={key} className="sm-radio">
                <input type="radio" name="payment_method" checked={data.payment_method === key} onChange={() => setData("payment_method", key)} disabled={readOnly} />
                <Bi pt={pt} en={en} />
              </label>
            ))}
          </div>
          {data.payment_method === "transfer" && settings?.bank_text && <pre className="sm-bank">{settings.bank_text}</pre>}
          <small className="muted">As condições de crédito são indicadas na carta de boas-vindas. / Credit terms will be advised in your welcome letter.</small>
        </div>
        <label className="sm-wide">
          <Bi pt="Observações" en="Notes" />
          <textarea rows={2} value={data.notes || ""} onChange={(event) => setData("notes", event.target.value)} disabled={readOnly} />
        </label>
      </fieldset>

      <fieldset className="sm-fieldset sm-grid">
        <legend><Bi pt="Assinatura" en="Signature" /></legend>
        <label className="sm-wide sm-check">
          <input type="checkbox" checked={Boolean(value.accept_terms)} onChange={(event) => onChange({ ...value, accept_terms: event.target.checked })} disabled={readOnly} />
          <span>
            Aceito as condições gerais de venda{settings?.terms_url ? <> (<a href={settings.terms_url} target="_blank" rel="noreferrer">ver</a>)</> : null}.
            <small> I accept the general terms and conditions.</small>
          </span>
        </label>
        {data.legal_form !== "eni" && (
          <label className="sm-wide sm-check">
            <input type="checkbox" checked={Boolean(value.authority_to_sign)} onChange={(event) => onChange({ ...value, authority_to_sign: event.target.checked })} disabled={readOnly} />
            <span>Confirmo que tenho poderes para assinar pela empresa. <small>I confirm I have the authority to sign for the company.</small></span>
          </label>
        )}
        <label>
          <Bi pt="Nome" en="Name" />
          <input value={value.signed_name || ""} onChange={(event) => onChange({ ...value, signed_name: event.target.value })} disabled={readOnly} />
        </label>
        <label>
          <Bi pt="Cargo" en="Position" />
          <input value={value.signed_position || ""} onChange={(event) => onChange({ ...value, signed_position: event.target.value })} disabled={readOnly} />
        </label>
        <div className="sm-wide">
          <Bi pt="Assine aqui" en="Sign here" />
          <SignaturePad value={value.signature_png} onChange={(signature) => onChange({ ...value, signature_png: signature })} disabled={readOnly} />
        </div>
      </fieldset>
    </div>
  );
}

function intakeFromRow(row) {
  if (!row) return { ...EMPTY_INTAKE, data: { ...EMPTY_INTAKE.data } };
  return {
    data: { ...EMPTY_INTAKE.data, ...(row.data || {}) },
    signature_png: row.signature_png || "",
    signed_name: row.signed_name || "",
    signed_position: row.signed_position || "",
    signed_date: dayOnly(row.signed_date),
    authority_to_sign: row.authority_to_sign === true,
    accept_terms: row.status === "submitted" || row.status === "approved",
  };
}

// The shop's page: /intake/<token>, no login.
export function PublicIntakePage({ token, apiJson }) {
  const [state, setState] = useState({ loading: true, error: "", settings: null });
  const [value, setValue] = useState(() => intakeFromRow(null));
  const [sending, setSending] = useState(false);
  const [sent, setSent] = useState(false);
  const [error, setError] = useState("");
  useEffect(() => {
    apiJson(`/api/public/sales-intake/${token}`)
      .then((payload) => {
        setState({ loading: false, error: "", settings: payload.settings });
        setValue({ ...intakeFromRow({ data: payload.data, signed_name: payload.signed_name, signed_position: payload.signed_position }), accept_terms: false });
      })
      .catch((loadError) => setState({ loading: false, error: loadError.message, settings: null }));
  }, [token, apiJson]);
  const problems = intakeProblemsOf(value);
  async function submit() {
    setSending(true);
    setError("");
    try {
      await apiJson(`/api/public/sales-intake/${token}`, { method: "POST", body: JSON.stringify({ ...value, signed_date: localIso() }) });
      setSent(true);
    } catch (submitError) {
      setError(submitError.message);
    } finally {
      setSending(false);
    }
  }
  return (
    <main className="sm-public">
      {state.loading && <div className="notice">A carregar… / Loading…</div>}
      {state.error && <div className="notice danger">{state.error}</div>}
      {sent && <div className="notice">Obrigado! O seu pedido foi enviado. / Thank you! Your application has been sent.</div>}
      {!state.loading && !state.error && !sent && (
        <>
          <IntakeForm value={value} onChange={setValue} settings={state.settings} />
          {problems.length > 0 && <div className="notice">Falta / Still needed: {problems.join(" · ")}</div>}
          {error && <div className="notice danger">{error}</div>}
          <div className="row-actions">
            <button type="button" className="primary" disabled={sending || problems.length > 0} onClick={submit}>{sending ? "A enviar…" : "Enviar / Send"}</button>
          </div>
        </>
      )}
    </main>
  );
}

// ---------------------------------------------------------------------------
function pickedToBody(picked) {
  if (picked.startsWith("a:")) return { account_id: Number(picked.slice(2)) };
  if (picked.startsWith("c:")) return { connect_code: picked.slice(2) };
  return {};
}

// ---------------------------------------------------------------------------
// The page

export default function SalesManagerPage({ apiJson, currentUser }) {
  // The dashboard is the home page: the page always opens on it (a task link
  // in the widget can open another tab).
  const [tab, setTab] = useState("dashboard");
  const chooseTab = (next) => setTab(TABS.some(([key]) => key === next) ? next : "dashboard");
  const [meta, setMeta] = useState({ settings: null, users: [] });
  const [accounts, setAccounts] = useState({ accounts: [], connect_customers: [] });
  const [error, setError] = useState("");
  const [message, setMessage] = useState("");
  const loadMeta = useCallback(() => apiJson("/api/sales/settings").then(setMeta).catch((loadError) => setError(loadError.message)), [apiJson]);
  // Accounts changed (status, new account ...): the customers copy is fetched again next time.
  const loadAccounts = useCallback(() => apiJson("/api/sales/accounts").then((payload) => {
    const cached = salesDataCache.get(CUSTOMERS_URL);
    if (cached) cached.at = 0;
    setAccounts(payload);
  }).catch((loadError) => setError(loadError.message)), [apiJson]);
  useEffect(() => { loadMeta(); loadAccounts(); }, [loadMeta, loadAccounts]);
  // Opened from a task in the widget (link: page sales, tab ...).
  useEffect(() => {
    const open = (event) => { if (event.detail?.page === "sales" && event.detail?.tab) chooseTab(event.detail.tab); };
    if (window.__appOpenLink?.page === "sales" && window.__appOpenLink?.tab) {
      chooseTab(window.__appOpenLink.tab);
      window.__appOpenLink = null;
    }
    window.addEventListener("app-open-link", open);
    return () => window.removeEventListener("app-open-link", open);
  }, []);
  const shared = { apiJson, currentUser, meta, accounts, reloadAccounts: loadAccounts, setError, setMessage };
  return (
    <section className="data-table-card sm-page">
      <div className="ik-filter-group" role="tablist" aria-label="Sales manager">
        {TABS.map(([key, label]) => (
          <button key={key} type="button" role="tab" aria-selected={tab === key} className={`ik-chip${tab === key ? " on" : ""}`} onClick={() => chooseTab(key)}>{label}</button>
        ))}
      </div>
      {error && <div className="notice danger" role="alert">{error} <button type="button" className="link-button" onClick={() => setError("")}>✕</button></div>}
      {message && <div className="notice">{message} <button type="button" className="link-button" onClick={() => setMessage("")}>✕</button></div>}
      {tab === "dashboard" && <DashboardTab {...shared} chooseTab={chooseTab} />}
      {tab === "visits" && <VisitsTab {...shared} />}
      {tab === "followups" && <FollowupsTab {...shared} />}
      {tab === "intakes" && <IntakesTab {...shared} />}
      {tab === "customers" && <CustomersTab {...shared} chooseTab={chooseTab} />}
      {tab === "accounts" && <AccountsTab {...shared} />}
      {tab === "carriers" && <CarriersTab {...shared} />}
      {tab === "settings" && <SettingsTab {...shared} onSaved={loadMeta} />}
    </section>
  );
}

// ---- Dashboard (the sales manager's home) ------------------------------------
// Per country: customers, who is buying, purchase value, accounts by status and
// the signed forms waiting for the financial control, each on a small map; and
// what is planned today / this week: visits and follow-ups (with the overdue).
// Our webshop with its demo login: opened in a new tab. Signing in there for
// you is not possible from here (another website), so the login and password
// are shown with copy buttons.
function WebshopDemo({ settings, chooseTab }) {
  const [open, setOpen] = useState(false);
  const [shown, setShown] = useState(false);
  const [copied, setCopied] = useState("");
  const url = settings.webshop_url || "";
  const copy = (value, what) => navigator.clipboard?.writeText(value).then(() => { setCopied(what); setTimeout(() => setCopied(""), 1500); });
  if (!url) {
    return <div className="sm-webshop muted">Webshop demo: set the webshop link and demo login in <button type="button" className="link-button" onClick={() => chooseTab("settings")}>Settings</button>.</div>;
  }
  return (
    <div className="sm-webshop">
      <button type="button" className="primary" onClick={() => { window.open(url, "_blank", "noopener"); setOpen(true); }}>Open webshop (demo)</button>
      {!open && <button type="button" className="link-button" onClick={() => setOpen(true)}>Show demo login</button>}
      {open && (
        <div className="sm-webshop-login">
          <span className="muted">Sign in on the webshop with:</span>
          <span>Login <code>{settings.webshop_login || "—"}</code></span>
          {settings.webshop_login && <button type="button" onClick={() => copy(settings.webshop_login, "login")}>{copied === "login" ? "Copied" : "Copy"}</button>}
          <span>Password <code>{settings.webshop_password ? (shown ? settings.webshop_password : "••••••••") : "—"}</code></span>
          {settings.webshop_password && <button type="button" className="link-button" onClick={() => setShown(!shown)}>{shown ? "Hide" : "Show"}</button>}
          {settings.webshop_password && <button type="button" onClick={() => copy(settings.webshop_password, "password")}>{copied === "password" ? "Copied" : "Copy"}</button>}
          <button type="button" className="link-button" onClick={() => setOpen(false)}>✕</button>
        </div>
      )}
    </div>
  );
}

function DashboardTab({ apiJson, currentUser, meta, setError, chooseTab }) {
  const [data, setData] = useState(() => salesCached(CUSTOMERS_URL));
  const [visits, setVisits] = useState([]);
  const [followups, setFollowups] = useState([]);
  const [span, setSpan] = useState("week");
  const [who, setWho] = useState("");
  const [showLeads, setShowLeads] = useState(true);
  const today = localIso();
  const monday = mondayOf(today);
  const sunday = addDays(monday, 6);
  useEffect(() => {
    cachedSalesJson(apiJson, CUSTOMERS_URL).then(setData).catch((loadError) => setError(loadError.message));
    apiJson("/api/sales/followups").then((payload) => setFollowups(payload.followups || [])).catch((loadError) => setError(loadError.message));
  }, [apiJson, setError]);
  useEffect(() => {
    apiJson(`/api/sales/visits?${new URLSearchParams({ from: monday, to: sunday })}`).then((payload) => setVisits(payload.visits || [])).catch((loadError) => setError(loadError.message));
  }, [apiJson, monday, sunday, setError]);

  const rows = groupCustomers((data?.customers || []).filter((customer) => !customer.is_retour), true);
  const end = span === "today" ? today : sunday;
  const start = span === "today" ? today : monday;
  const mine = (person) => !who || person === who;
  const dayVisits = visits
    .filter((visit) => visit.status !== "cancelled" && dayOnly(visit.planned_date) >= start && dayOnly(visit.planned_date) <= end && mine(visit.salesman))
    .sort((left, right) => `${dayOnly(left.planned_date)} ${left.planned_time || ""}`.localeCompare(`${dayOnly(right.planned_date)} ${right.planned_time || ""}`));
  const openFollowups = followups
    .filter((row) => !row.done && mine(row.assigned_to))
    .filter((row) => !row.due_date || dayOnly(row.due_date) <= end)
    .sort((left, right) => (dayOnly(left.due_date) || "9999").localeCompare(dayOnly(right.due_date) || "9999"));
  const waiting = rows.filter((row) => row.status === "submitted");
  const countryBox = (country) => {
    const list = rows.filter((row) => row.country === country);
    const connect = list.filter((row) => !row.account_only && row.status !== "former");
    const buying = connect.filter((row) => row.value > 0);
    const statusCount = (status) => list.filter((row) => (row.members.some((member) => member.sales?.status === status))).length;
    const leads = list.filter((row) => row.status === "lead" && row.lead && Number.isFinite(row.lead.lat));
    const formerCount = list.filter((row) => row.status === "former").length;
    return (
      <div className="sm-dash-country" key={country}>
        <div className="sm-dash-country-head">
          <h3>{COUNTRY_LABEL[country]}</h3>
          <button type="button" className="link-button" onClick={() => chooseTab("customers")}>Customers ›</button>
        </div>
        <div className="sm-kpis">
          <div><strong>{connect.length}</strong><span>customers</span></div>
          <div><strong>{buying.length}</strong><span>buying</span></div>
          <div><strong>{euro(buying.reduce((sum, row) => sum + row.value, 0))}</strong><span>purchase 12 m</span></div>
          <div><strong>{statusCount("active")}</strong><span>active accounts</span></div>
          <div><strong>{statusCount("prospect")}</strong><span>prospects</span></div>
          <div className={statusCount("submitted") ? "warn" : ""}><strong>{statusCount("submitted")}</strong><span>waiting for control</span></div>
        </div>
        <IberiaCustomerMap
          areas={[...areasOf(list).values()]}
          leads={showLeads ? list.map((row) => dotOf(row)).filter(Boolean) : []}
          frame={country} compact hint="Hover a bubble for the area" />
        <div className="sm-map-caption">
          <span><i className="sm-key buying" /> buying</span> <span><i className="sm-key pending" /> waiting for control</span> <span><i className="sm-key" /> not buying</span>
          {" "}<button type="button" className="link-button" onClick={() => chooseTab("customers")}><i className="sm-key lead" /> {leads.length} possible customers</button>
          {formerCount > 0 && <> <button type="button" className="link-button" onClick={() => chooseTab("customers")}><i className="sm-key former" /> {formerCount} former customers</button></>}
        </div>
      </div>
    );
  };
  const visitLine = (visit) => (
    <li key={`v${visit.id}`}>
      <span className="sm-dash-when">{span === "week" ? `${niceDay(visit.planned_date)} ` : ""}{visit.planned_time || ""}</span>
      <strong>{visit.account_name}</strong>
      <span className="muted">{[visit.account_city, visit.salesman, visit.purpose, visit.status === "done" ? "done" : ""].filter(Boolean).join(" · ")}</span>
    </li>
  );
  return (
    <div className="sm-tab">
      <WebshopDemo settings={meta.settings || {}} chooseTab={chooseTab} />
      <div className="sm-dash-countries">
        {countryBox("PT")}
        {countryBox("ES")}
      </div>
      <div className="sm-dash-plan">
        <div className="ik-filter-group">
          <button type="button" className={`ik-chip${span === "today" ? " on" : ""}`} onClick={() => setSpan("today")}>Today</button>
          <button type="button" className={`ik-chip${span === "week" ? " on" : ""}`} onClick={() => setSpan("week")}>This week</button>
          <label className="sm-check"><input type="checkbox" checked={showLeads} onChange={(event) => setShowLeads(event.target.checked)} /> Possible customers on the maps</label>
          <select value={who} onChange={(event) => setWho(event.target.value)} aria-label="Whose planning">
            <option value="">Everyone</option>
            {currentUser?.username && <option value={currentUser.username}>Mine</option>}
            {(meta.users || []).filter((user) => user !== currentUser?.username).map((user) => <option key={user} value={user}>{user}</option>)}
          </select>
        </div>
        <div className="sm-dash-lists">
          <div>
            <h4>Visits {span === "today" ? "today" : "this week"} <span className="muted">({dayVisits.length})</span> <button type="button" className="link-button" onClick={() => chooseTab("visits")}>Plan ›</button></h4>
            {dayVisits.length ? <ul className="sm-dash-list">{dayVisits.map(visitLine)}</ul> : <p className="muted">Nothing planned.</p>}
          </div>
          <div>
            <h4>Follow-ups due <span className="muted">({openFollowups.length})</span> <button type="button" className="link-button" onClick={() => chooseTab("followups")}>All ›</button></h4>
            {openFollowups.length ? (
              <ul className="sm-dash-list">
                {openFollowups.slice(0, 40).map((row) => {
                  const due = dayOnly(row.due_date);
                  return (
                    <li key={`f${row.id}`} className={due && due < today ? "overdue" : ""}>
                      <span className="sm-dash-when">{due ? (due < today ? `overdue ${shortDay(due)}` : niceDay(due)) : "no date"}</span>
                      <strong>{row.account_name}</strong>
                      <span className="muted">{[row.text, row.assigned_to].filter(Boolean).join(" · ")}</span>
                    </li>
                  );
                })}
              </ul>
            ) : <p className="muted">No follow-ups due.</p>}
          </div>
          <div>
            <h4>Waiting for the financial control <span className="muted">({waiting.length})</span> <button type="button" className="link-button" onClick={() => chooseTab("intakes")}>New accounts ›</button></h4>
            {waiting.length ? (
              <ul className="sm-dash-list">
                {waiting.map((row) => <li key={row.key}><strong>{row.name}</strong><span className="muted">{[row.city, COUNTRY_LABEL[row.country], row.sales?.salesman].filter(Boolean).join(" · ")}</span></li>)}
              </ul>
            ) : <p className="muted">None.</p>}
          </div>
        </div>
      </div>
    </div>
  );
}

// ---- Visits -----------------------------------------------------------------
function VisitsTab({ apiJson, currentUser, meta, accounts, reloadAccounts, setError, setMessage }) {
  const [week, setWeek] = useState(() => mondayOf(localIso()));
  const [salesman, setSalesman] = useState("");
  const [visits, setVisits] = useState([]);
  const [openId, setOpenId] = useState(0);
  const [plan, setPlan] = useState({ picks: [], planned_date: localIso(), planned_time: "", salesman: currentUser?.username || "", purpose: "" });
  const [customerData, setCustomerData] = useState(() => salesCached(CUSTOMERS_URL));
  const loadCustomers = useCallback((force = true) => cachedSalesJson(apiJson, CUSTOMERS_URL, { force }).then(setCustomerData).catch((loadError) => setError(loadError.message)), [apiJson, setError]);
  useEffect(() => { loadCustomers(false); }, [loadCustomers]);
  const load = useCallback(() => {
    const params = new URLSearchParams({ from: week, to: addDays(week, 6) });
    if (salesman) params.set("salesman", salesman);
    return apiJson(`/api/sales/visits?${params}`).then((payload) => setVisits(payload.visits || [])).catch((loadError) => setError(loadError.message));
  }, [apiJson, week, salesman, setError]);
  useEffect(() => { load(); }, [load]);
  // One visit per picked shop, the same day / salesman / purpose; in driving
  // order (from the first, each time the nearest next); with a start time,
  // each next one an hour later.
  async function planVisit(event) {
    event.preventDefault();
    const rowsByKey = new Map(groupCustomers((customerData?.customers || []).filter((customer) => !customer.is_retour), true).map((row) => [planKeyOf(row), row]));
    const picked = plan.picks.map((key) => rowsByKey.get(key) || { key, point: null, name: key });
    const ordered = visitOrder(picked);
    const addHour = (time, hours) => {
      if (!time) return "";
      const [hour, minute] = time.split(":").map(Number);
      const total = Math.min(23 * 60 + 59, hour * 60 + minute + hours * 60);
      return `${String(Math.floor(total / 60)).padStart(2, "0")}:${String(total % 60).padStart(2, "0")}`;
    };
    let made = 0;
    try {
      for (const [index, row] of ordered.entries()) {
        const key = row.members ? planKeyOf(row) : row.key;
        await apiJson("/api/sales/visits", { method: "POST", body: JSON.stringify({ ...pickedToBody(key), planned_date: plan.planned_date, planned_time: addHour(plan.planned_time, index), salesman: plan.salesman, purpose: plan.purpose }) });
        made += 1;
      }
      setMessage(made === 1 ? "Visit planned." : `${made} visits planned on ${niceDay(plan.planned_date)}, in driving order.`);
      setPlan((current) => ({ ...current, picks: [], purpose: "" }));
    } catch (saveError) {
      setError(`${made ? `${made} planned, then: ` : ""}${saveError.message}`);
    }
    await Promise.all([load(), reloadAccounts(), loadCustomers()]);
  }
  const days = Array.from({ length: 7 }, (_, index) => addDays(week, index));
  const today = localIso();
  return (
    <div className="sm-tab">
      <strong>Plan a visit</strong>
      <VisitPlanner data={customerData} visits={visits} picks={plan.picks} onPicks={(picks) => setPlan((current) => ({ ...current, picks }))} />
      <form className="sm-plan sm-plan-row" onSubmit={planVisit}>
        <input type="date" value={plan.planned_date} onChange={(event) => setPlan({ ...plan, planned_date: event.target.value })} aria-label="Date" />
        <input type="time" value={plan.planned_time} onChange={(event) => setPlan({ ...plan, planned_time: event.target.value })} aria-label="Time" />
        <select value={plan.salesman} onChange={(event) => setPlan({ ...plan, salesman: event.target.value })} aria-label="Salesman">
          {meta.users.map((user) => <option key={user} value={user}>{user}</option>)}
        </select>
        <input value={plan.purpose} onChange={(event) => setPlan({ ...plan, purpose: event.target.value })} placeholder="Purpose (new account, show offer…)" />
        <button type="submit" className="primary" disabled={!plan.picks.length || !plan.planned_date}>{plan.picks.length > 1 ? `Plan ${plan.picks.length} visits` : "Plan"}</button>
      </form>
      <div className="ik-filter-group sm-week-bar">
        <button type="button" className="ik-chip" onClick={() => setWeek(addDays(week, -7))}>‹</button>
        <strong>Week of {niceDay(week)}</strong>
        <button type="button" className="ik-chip" onClick={() => setWeek(addDays(week, 7))}>›</button>
        <button type="button" className="ik-chip" onClick={() => setWeek(mondayOf(localIso()))}>This week</button>
        <select value={salesman} onChange={(event) => setSalesman(event.target.value)} aria-label="Salesman filter">
          <option value="">All salesmen</option>
          {meta.users.map((user) => <option key={user} value={user}>{user}</option>)}
        </select>
      </div>
      <div className="sm-week">
        {days.map((day) => {
          const list = visits.filter((visit) => dayOnly(visit.planned_date) === day);
          return (
            <div key={day} className={`sm-day${day === today ? " today" : ""}`}>
              <div className="sm-day-head">{niceDay(day)}</div>
              {!list.length && <div className="muted">--</div>}
              {list.map((visit) => (
                <button key={visit.id} type="button" className={`sm-visit ${visit.status}`} onClick={() => setOpenId(openId === visit.id ? 0 : visit.id)}>
                  <strong>{visit.planned_time || "--:--"} {visit.account_name}</strong>
                  <small>{[visit.account_city, visit.salesman, visit.status !== "planned" ? visit.status : ""].filter(Boolean).join(" · ")}</small>
                </button>
              ))}
            </div>
          );
        })}
      </div>
      {openId > 0 && visits.find((visit) => visit.id === openId) && (
        <VisitEditor key={openId} visit={visits.find((visit) => visit.id === openId)} apiJson={apiJson} meta={meta} setError={setError} setMessage={setMessage}
          onSaved={() => { load(); reloadAccounts(); }} onClose={() => setOpenId(0)} />
      )}
    </div>
  );
}

// Plan a visit from the map: country, region (district / province), what
// (customers, prospects / accounts, possible customers) and a search; a
// bubble on the map picks its region, a purple dot or a row picks the shop.
// Areas with a visit in the shown week get a green ring.
const PLAN_KINDS = [["customers", "Customers"], ["accounts", "Prospects / accounts"], ["leads", "Possible customers"], ["former", "Former customers"], ["all", "All"]];
function planKeyOf(row) {
  const member = row.members[0];
  if (member.sales?.account_id) return `a:${member.sales.account_id}`;
  if (member.account_id) return `a:${member.account_id}`;
  return member.code ? `c:${member.code}` : "";
}
// The order to visit them in: from the first, each time the nearest next.
function visitOrder(rows) {
  if (rows.length < 3 || rows.some((row) => !row.point)) return rows;
  const left = rows.slice(1);
  const order = [rows[0]];
  while (left.length) {
    const last = order[order.length - 1].point;
    let best = 0;
    left.forEach((row, index) => { if (kmBetweenPoints(last, row.point) < kmBetweenPoints(last, left[best].point)) best = index; });
    order.push(left.splice(best, 1)[0]);
  }
  return order;
}
function kmBetweenPoints(a, b) {
  const rad = Math.PI / 180;
  const h = Math.sin(((b.lat - a.lat) * rad) / 2) ** 2 + Math.cos(a.lat * rad) * Math.cos(b.lat * rad) * Math.sin(((b.lon - a.lon) * rad) / 2) ** 2;
  return 6371 * 2 * Math.atan2(Math.sqrt(h), Math.sqrt(1 - h));
}
const NEAR_RADII = [5, 10, 15, 25, 50];
function VisitPlanner({ data, visits, picks, onPicks }) {
  const [country, setCountry] = useState("PT");
  const [region, setRegion] = useState("");
  const [kind, setKind] = useState("all");
  const [search, setSearch] = useState("");
  const [radius, setRadius] = useState(10);
  const all = groupCustomers((data?.customers || []).filter((customer) => !customer.is_retour), true)
    .filter((row) => !(row.status === "lost" && row.account_only));
  const byKey = new Map(all.map((row) => [planKeyOf(row), row]));
  const anchor = picks.length ? byKey.get(picks[0]) : null;
  const near = anchor?.point || null;
  const rows = all.filter((row) => near || !country || row.country === country);
  const ofKind = rows.filter((row) => (kind === "all" ? true
    : kind === "leads" ? row.status === "lead"
      : kind === "former" ? row.status === "former"
        : kind === "accounts" ? row.account_only && row.status !== "lead"
          : !row.account_only && row.status !== "former"));
  const regions = [...new Map(ofKind.filter((row) => row.place).map((row) => [row.place.key, row.place.name])).entries()].sort((left, right) => left[1].localeCompare(right[1]));
  const words = search.toLowerCase().split(/\s+/).filter(Boolean);
  const distanceOf = (row) => (near && row.point ? kmBetweenPoints(near, row.point) : null);
  // With a shop picked: only what lies within the radius of it, nearest
  // first (the picked ones stay on top); else the region / search filters.
  const list = ofKind
    .filter((row) => (near ? picks.includes(planKeyOf(row)) || (distanceOf(row) !== null && distanceOf(row) <= radius) : !region || row.place?.key === region))
    .filter((row) => words.every((word) => `${row.name} ${row.name2} ${row.codes.join(" ")} ${row.city} ${row.postcode} ${row.place?.name || ""}`.toLowerCase().includes(word)))
    .sort((left, right) => {
      if (near) {
        const pickedLeft = picks.indexOf(planKeyOf(left));
        const pickedRight = picks.indexOf(planKeyOf(right));
        if (pickedLeft !== -1 || pickedRight !== -1) return (pickedLeft === -1 ? 999 : pickedLeft) - (pickedRight === -1 ? 999 : pickedRight);
        return (distanceOf(left) ?? 999) - (distanceOf(right) ?? 999);
      }
      return right.value - left.value || left.name.localeCompare(right.name);
    });
  const visitAccounts = new Set(visits.filter((visit) => visit.status !== "cancelled").map((visit) => Number(visit.account_id)));
  const mapRows = near ? list : ofKind;
  const areaMap = areasOf(mapRows.filter((row) => !isLooseRow(row)));
  for (const row of mapRows) {
    if (row.place && row.members.some((member) => visitAccounts.has(Number(member.sales?.account_id || member.account_id))) && areaMap.has(row.place.key)) areaMap.get(row.place.key).planned = true;
  }
  const leadDots = mapRows.map((row) => dotOf(row, planKeyOf(row))).filter(Boolean);
  const pickedRows = picks.map((key) => byKey.get(key)).filter(Boolean);
  const marks = pickedRows.filter((row) => row.point).map((row, index) => ({ key: planKeyOf(row), lat: row.point.lat, lon: row.point.lon, label: String(index + 1), title: row.name }));
  const toggle = (key) => onPicks(picks.includes(key) ? picks.filter((entry) => entry !== key) : [...picks, key]);
  return (
    <div className="sm-planner">
      <div className="sm-planner-map">
        <IberiaCustomerMap areas={[...areaMap.values()]} leads={leadDots} onLead={toggle} selected={near ? "" : region} onSelect={near ? undefined : setRegion}
          frame={near ? frameAround(near, radius) : country || "all"} compact ring={near ? { ...near, km: radius } : null} marks={marks}
          hint={near ? `Within ${radius} km of ${anchor.name}: click a purple dot or a row to add it` : "Click a bubble for its region, a purple dot to pick that shop"} />
      </div>
      <div className="sm-planner-list">
        {near ? (
          <div className="ik-filter-group">
            <span className="sm-near-chip">Near <strong>{anchor.name}</strong>{anchor.point.approx ? " (≈ district centre)" : ""}</span>
            {NEAR_RADII.map((km) => <button key={km} type="button" className={`ik-chip${radius === km ? " on" : ""}`} onClick={() => setRadius(km)}>{km} km</button>)}
            <select value={kind} onChange={(event) => setKind(event.target.value)} aria-label="What">
              {PLAN_KINDS.map(([key, label]) => <option key={key} value={key}>{label}</option>)}
            </select>
            <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search name, town…" />
            <button type="button" className="link-button" onClick={() => onPicks([])}>✕ Start again</button>
          </div>
        ) : (
          <div className="ik-filter-group">
            {[["PT", "Portugal"], ["ES", "Spain"], ["", "Both"]].map(([key, label]) => (
              <button key={key || "both"} type="button" className={`ik-chip${country === key ? " on" : ""}`} onClick={() => { setCountry(key); setRegion(""); }}>{label}</button>
            ))}
            <select value={kind} onChange={(event) => { setKind(event.target.value); setRegion(""); }} aria-label="What">
              {PLAN_KINDS.map(([key, label]) => <option key={key} value={key}>{label}</option>)}
            </select>
            <select value={region} onChange={(event) => setRegion(event.target.value)} aria-label="Region">
              <option value="">All regions ({ofKind.length})</option>
              {regions.map(([key, name]) => <option key={key} value={key}>{name} ({ofKind.filter((row) => row.place?.key === key).length})</option>)}
            </select>
            <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search name, town…" />
          </div>
        )}
        <div className="sm-planner-rows" role="listbox" aria-multiselectable="true" aria-label="Customers to visit">
          {list.slice(0, 400).map((row) => {
            const key = planKeyOf(row);
            if (!key) return null;
            const at = picks.indexOf(key);
            const km = distanceOf(row);
            return (
              <button key={row.key} type="button" role="option" aria-selected={at !== -1} className={`sm-planner-row${at !== -1 ? " on" : ""}`} onClick={() => toggle(key)}>
                <span>
                  {at !== -1 && <b className="sm-planner-nr">{at + 1}</b>}
                  <strong>{row.name}</strong> <span className={`sm-status ${row.status}`}>{STATUS_LABEL[row.status] || row.status}</span>
                  {near && at !== 0 && km !== null && <span className="sm-planner-km">{km < 10 ? km.toFixed(1) : Math.round(km)} km{row.point?.approx ? " ≈" : ""}</span>}
                </span>
                <span className="muted small">
                  {[row.city, row.place?.name, row.value ? euro(row.value) : "", row.lead ? row.lead.kind : "", row.sales?.last_visit ? `visited ${shortDay(row.sales.last_visit)}` : "", row.members[0].phone || ""].filter(Boolean).join(" · ")}
                </span>
              </button>
            );
          })}
          {!list.length && <div className="muted">Nobody here with these filters{near ? " -- try a bigger radius" : ""}.</div>}
          {list.length > 400 && <div className="muted">First 400 of {list.length} -- pick a region or search.</div>}
        </div>
        {!near && !picks.length && <div className="muted small">Pick a shop: the list then shows what lies around it, to plan more visits that day.</div>}
        {pickedRows.length > 0 && !near && <div className="sm-planner-picked">Picked {pickedRows.length} (no position known for {pickedRows[0].name} -- the list cannot show what is near)</div>}
      </div>
    </div>
  );
}

function VisitEditor({ visit, apiJson, meta, setError, setMessage, onSaved, onClose }) {
  const [draft, setDraft] = useState({ planned_date: dayOnly(visit.planned_date), planned_time: visit.planned_time || "", salesman: visit.salesman || "", purpose: visit.purpose || "", report: visit.report || "", outcome: visit.outcome || "" });
  const [followup, setFollowup] = useState({ text: "", due_date: addDays(localIso(), 7), assigned_to: visit.salesman || "" });
  async function save(status) {
    try {
      await apiJson(`/api/sales/visits/${visit.id}`, { method: "PATCH", body: JSON.stringify({ ...draft, ...(status ? { status } : {}) }) });
      if (followup.text.trim()) {
        await apiJson("/api/sales/followups", { method: "POST", body: JSON.stringify({ account_id: visit.account_id, visit_id: visit.id, ...followup }) });
        setFollowup({ ...followup, text: "" });
      }
      setMessage(status === "done" ? "Visit done, report saved." : status === "cancelled" ? "Visit cancelled." : "Visit saved.");
      onSaved();
      if (status) onClose();
    } catch (saveError) {
      setError(saveError.message);
    }
  }
  return (
    <div className="sm-editor">
      <div className="sm-editor-head">
        <strong>{visit.account_name}</strong> <span className="muted">{[visit.account_city, visit.account_code].filter(Boolean).join(" · ")}</span>
        <button type="button" className="link-button" onClick={onClose}>✕</button>
      </div>
      <div className="form-grid">
        <label><span>Date</span><input type="date" value={draft.planned_date} onChange={(event) => setDraft({ ...draft, planned_date: event.target.value })} /></label>
        <label><span>Time</span><input type="time" value={draft.planned_time} onChange={(event) => setDraft({ ...draft, planned_time: event.target.value })} /></label>
        <label><span>Salesman</span>
          <select value={draft.salesman} onChange={(event) => setDraft({ ...draft, salesman: event.target.value })}>
            {meta.users.map((user) => <option key={user} value={user}>{user}</option>)}
          </select>
        </label>
        <label><span>Outcome</span>
          <select value={draft.outcome} onChange={(event) => setDraft({ ...draft, outcome: event.target.value })}>
            {OUTCOMES.map((outcome) => <option key={outcome} value={outcome}>{outcome || "--"}</option>)}
          </select>
        </label>
        <label className="sm-wide"><span>Purpose</span><input value={draft.purpose} onChange={(event) => setDraft({ ...draft, purpose: event.target.value })} /></label>
        <label className="sm-wide"><span>Visit report</span><textarea rows={5} value={draft.report} onChange={(event) => setDraft({ ...draft, report: event.target.value })} placeholder="What was discussed, what they buy now, competitors, wishes…" /></label>
      </div>
      <div className="sm-followup-add">
        <strong>Follow-up</strong>
        <input value={followup.text} onChange={(event) => setFollowup({ ...followup, text: event.target.value })} placeholder="Next step (send offer, call back…) -- optional" />
        <input type="date" value={followup.due_date} onChange={(event) => setFollowup({ ...followup, due_date: event.target.value })} aria-label="Due date" />
        <select value={followup.assigned_to} onChange={(event) => setFollowup({ ...followup, assigned_to: event.target.value })} aria-label="Assigned to">
          <option value="">nobody</option>
          {meta.users.map((user) => <option key={user} value={user}>{user}</option>)}
        </select>
      </div>
      <div className="row-actions">
        <button type="button" onClick={() => save("")}>Save</button>
        <button type="button" className="primary" onClick={() => save("done")}>✓ Visit done</button>
        {visit.status !== "cancelled" && <button type="button" onClick={() => save("cancelled")}>Cancel visit</button>}
        {visit.status !== "planned" && <button type="button" onClick={() => save("planned")}>Back to planned</button>}
      </div>
    </div>
  );
}

// ---- Follow-ups ---------------------------------------------------------------
function FollowupsTab({ apiJson, currentUser, meta, setError }) {
  const [who, setWho] = useState(currentUser?.username || "");
  const [showDone, setShowDone] = useState(false);
  const [rows, setRows] = useState([]);
  const load = useCallback(() => {
    const params = new URLSearchParams();
    if (who) params.set("assigned_to", who);
    return apiJson(`/api/sales/followups?${params}`).then((payload) => setRows(payload.followups || [])).catch((loadError) => setError(loadError.message));
  }, [apiJson, who, setError]);
  useEffect(() => { load(); }, [load]);
  async function setDone(row, done) {
    try {
      await apiJson(`/api/sales/followups/${row.id}`, { method: "PATCH", body: JSON.stringify({ done }) });
      load();
    } catch (saveError) {
      setError(saveError.message);
    }
  }
  const today = localIso();
  const shown = rows.filter((row) => showDone || !row.done);
  return (
    <div className="sm-tab">
      <div className="ik-filter-group">
        <select value={who} onChange={(event) => setWho(event.target.value)} aria-label="Assigned to">
          <option value="">Everyone</option>
          {meta.users.map((user) => <option key={user} value={user}>{user}</option>)}
        </select>
        <label className="ik-cust-check"><input type="checkbox" checked={showDone} onChange={(event) => setShowDone(event.target.checked)} /> show done</label>
        <span className="muted">{rows.filter((row) => !row.done && row.due_date && dayOnly(row.due_date) < today).length} overdue · {rows.filter((row) => !row.done).length} open</span>
      </div>
      <table className="data-table">
        <thead><tr><th aria-label="Done" /><th>Due</th><th>Customer</th><th>What</th><th>Who</th></tr></thead>
        <tbody>
          {shown.map((row) => {
            const overdue = !row.done && row.due_date && dayOnly(row.due_date) < today;
            return (
              <tr key={row.id} className={row.done ? "muted" : undefined}>
                <td><input type="checkbox" checked={row.done} onChange={(event) => setDone(row, event.target.checked)} aria-label="Done" /></td>
                <td className={overdue ? "money-loss" : undefined}>{row.due_date ? niceDay(row.due_date) : "--"}</td>
                <td>{row.account_name}{row.account_city ? <span className="muted"> · {row.account_city}</span> : null}</td>
                <td>{row.text}</td>
                <td>{row.assigned_to || "--"}</td>
              </tr>
            );
          })}
        </tbody>
      </table>
      {!shown.length && <div className="notice">No follow-ups here.</div>}
    </div>
  );
}

// ---- Intakes -------------------------------------------------------------------
function IntakesTab({ apiJson, meta, accounts, reloadAccounts, setError, setMessage }) {
  const [rows, setRows] = useState([]);
  const [open, setOpen] = useState(null);
  const [value, setValue] = useState(() => intakeFromRow(null));
  const [accountId, setAccountId] = useState("");
  const [linkInfo, setLinkInfo] = useState(null);
  const [sendTo, setSendTo] = useState("");
  const load = useCallback(() => apiJson("/api/sales/intakes").then((payload) => setRows(payload.intakes || [])).catch((loadError) => setError(loadError.message)), [apiJson, setError]);
  useEffect(() => { load(); }, [load]);
  function startNew() {
    setOpen({ id: 0, status: "draft" });
    setValue(intakeFromRow(null));
    setAccountId("");
    setLinkInfo(null);
    setSendTo("");
  }
  async function openRow(row) {
    try {
      const payload = await apiJson(`/api/sales/intakes/${row.id}`);
      setOpen(payload.intake);
      setValue(intakeFromRow(payload.intake));
      setAccountId(payload.intake.account_id ? String(payload.intake.account_id) : "");
      setLinkInfo(null);
      setSendTo(payload.intake.sent_to_email || payload.intake.data?.email || "");
    } catch (loadError) {
      setError(loadError.message);
    }
  }
  async function save(submit) {
    const body = JSON.stringify({ ...value, account_id: accountId ? Number(accountId) : null, submit, signed_date: value.signed_date || localIso() });
    try {
      const payload = open.id
        ? await apiJson(`/api/sales/intakes/${open.id}`, { method: "PATCH", body })
        : await apiJson("/api/sales/intakes", { method: "POST", body });
      setOpen(payload.intake);
      setMessage(submit
        ? `Signed and submitted -- saved in Accounts and Customers as "waiting for control" (not active yet). ${payload.emailed ? "The control address got the email." : `The control email was not sent (${payload.email_error || "unknown"}).`} Activate it here once the financial control is done.`
        : "Intake saved as draft.");
      load();
      if (submit) reloadAccounts();
      return payload.intake;
    } catch (saveError) {
      setError(saveError.message);
      return null;
    }
  }
  async function sendLink() {
    const intake = open.id ? open : await save(false);
    if (!intake) return;
    try {
      const payload = await apiJson(`/api/sales/intakes/${intake.id}/send`, { method: "POST", body: JSON.stringify({ email: sendTo }) });
      setLinkInfo(payload);
      setMessage(payload.emailed ? `Link emailed to ${sendTo}.` : payload.email_error ? `Link made, but not emailed (${payload.email_error}) -- copy it below.` : "Link made -- copy it below.");
      load();
    } catch (sendError) {
      setError(sendError.message);
    }
  }
  async function review(action) {
    const note = action === "reject" ? window.prompt("Why is it rejected? (optional)") : "";
    if (note === null) return;
    try {
      await apiJson(`/api/sales/intakes/${open.id}/${action}`, { method: "POST", body: JSON.stringify({ note }) });
      setMessage(action === "approve" ? "Activated -- the customer is active for purchases." : "Rejected -- its account is back to prospect.");
      setOpen(null);
      load();
      reloadAccounts();
    } catch (reviewError) {
      setError(reviewError.message);
    }
  }
  const editable = open && ["draft", "sent"].includes(open.status);
  const problems = open ? intakeProblemsOf(value) : [];
  return (
    <div className="sm-tab">
      {!open && (
        <>
          <div className="row-actions"><button type="button" className="primary" onClick={startNew}>+ New intake</button></div>
          <table className="data-table">
            <thead><tr><th>#</th><th>Shop</th><th>City</th><th>Status</th><th>By</th><th>Made</th><th>Submitted</th></tr></thead>
            <tbody>
              {rows.map((row) => (
                <tr key={row.id} className="clickable-row" onClick={() => openRow(row)}>
                  <td>{row.id}</td>
                  <td>{row.data?.trading_name || row.data?.company_name || row.account_name || <span className="muted">(empty)</span>}</td>
                  <td>{row.data?.city}</td>
                  <td><span className={`sm-status ${row.status}`}>{row.status}</span>{row.status === "sent" && row.sent_to_email ? <small className="muted"> to {row.sent_to_email}</small> : null}</td>
                  <td>{row.created_by}</td>
                  <td>{niceDay(row.created_at)}</td>
                  <td>{row.submitted_at ? niceDay(row.submitted_at) : ""}</td>
                </tr>
              ))}
            </tbody>
          </table>
          {!rows.length && <div className="notice">No intake forms yet.</div>}
        </>
      )}
      {open && (
        <div className="sm-intake-wrap">
          <div className="row-actions">
            <button type="button" onClick={() => setOpen(null)}>‹ Back to the list</button>
            <span className={`sm-status ${open.status}`}>{open.status}</span>
            <button type="button" onClick={() => window.print()}>Print / save as PDF</button>
          </div>
          {editable && (
            <div className="sm-link-box">
              <label><span>For account (optional)</span>
                <select value={accountId} onChange={(event) => setAccountId(event.target.value)}>
                  <option value="">-- new shop --</option>
                  {accounts.accounts.map((account) => <option key={account.id} value={account.id}>{account.name}{account.city ? ` · ${account.city}` : ""}</option>)}
                </select>
              </label>
              <label><span>Send the shop a link to fill in and sign themselves</span>
                <span className="sm-inline">
                  <input type="email" value={sendTo} onChange={(event) => setSendTo(event.target.value)} placeholder="shop@email.pt (empty: only make the link)" />
                  <button type="button" onClick={sendLink}>Send link</button>
                </span>
              </label>
              {linkInfo && (
                <div className="notice">
                  Link (valid until {niceDay(linkInfo.expires_at)}, works once): <input readOnly value={linkInfo.link} onFocus={(event) => event.target.select()} className="sm-link" />
                  <button type="button" onClick={() => navigator.clipboard?.writeText(linkInfo.link)}>Copy</button>
                </div>
              )}
            </div>
          )}
          <IntakeForm key={open.id || "new"} value={value} onChange={setValue} settings={meta.settings} readOnly={!editable} />
          {editable && problems.length > 0 && <div className="notice">To submit, still needed: {problems.join(" · ")}</div>}
          <div className="row-actions">
            {editable && <button type="button" onClick={() => save(false)}>Save draft</button>}
            {editable && <button type="button" className="primary" disabled={problems.length > 0} onClick={() => save(true)}>Signed -- submit</button>}
            {open.status === "submitted" && <span className="sm-warn">Waiting for the financial control -- the account is saved as submitted, not active.</span>}
            {open.status === "submitted" && <button type="button" className="primary" onClick={() => { if (window.confirm("Is the financial control done? The customer becomes active for purchases.")) review("approve"); }}>✓ Activate (financial control OK)</button>}
            {open.status === "submitted" && <button type="button" onClick={() => review("reject")}>Reject</button>}
            {open.status === "approved" && <span className="muted">Activated by {open.approved_by} {niceDay(open.approved_at)}</span>}
            {open.status === "rejected" && <span className="muted">Rejected by {open.approved_by}{open.review_note ? `: ${open.review_note}` : ""}</span>}
          </div>
        </div>
      )}
    </div>
  );
}

// ---- Customers (PT / ES): table + map ---------------------------------------
// Every PT / ES customer: its Connect card (uploaded here), Klant inzicht's
// purchase value of the last 12 months and the sales manager's visits and
// follow-ups. Codes of one Connect account (Rekening) are one company.
const COUNTRY_LABEL = { PT: "Portugal", ES: "Spain" };
function euro(value) {
  return `€ ${Math.round(Number(value) || 0).toLocaleString("nl-NL")}`;
}
function count(value) {
  return Math.round(Number(value) || 0).toLocaleString("nl-NL");
}
function monthLabel(month) {
  if (!month) return "";
  const [year, number] = month.split("-").map(Number);
  return new Date(Date.UTC(year, number - 1, 1)).toLocaleDateString("en-GB", { month: "short", year: "2-digit", timeZone: "UTC" });
}
function monthsOfRange(range) {
  if (!range?.from || !range?.to) return [];
  const out = [];
  let [year, month] = range.from.split("-").map(Number);
  for (let guard = 0; guard < 40; guard += 1) {
    const key = `${year}-${String(month).padStart(2, "0")}`;
    out.push(key);
    if (key >= range.to) break;
    month += 1;
    if (month > 12) { month = 1; year += 1; }
  }
  return out;
}
function shortDay(value) {
  const day = dayOnly(value);
  if (!day) return "";
  return new Date(`${day}T12:00:00`).toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "2-digit" });
}
function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ""));
    reader.onerror = () => reject(reader.error || new Error("The file could not be read"));
    reader.readAsDataURL(file);
  });
}

// Which Connect codes are one customer: a different address is a different
// customer, so only codes at the same address (street + start of the
// postcode) join, and then only when they also share the start of the code
// (5PAG01, 5PAG02 ...), the Rekening (Connect's invoice account; not a
// placeholder / collective one: fewer than 5 digits, or shared by 3+
// differently named companies -- 0, 1, 138999 ...) or the first word of the
// name (some warehouse addresses serve many companies).
const PLAIN = (value) => String(value || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
const NAME_WORD_STOP = new Set(["floristeria", "florista", "floristaria", "flores", "flor", "the", "los", "las", "casa", "jardin", "jardim", "viveros", "viveiro"]);
function companyFamilies(customers) {
  const parent = new Map();
  const find = (key) => {
    let root = key;
    while (parent.get(root) !== root) root = parent.get(root);
    let node = key;
    while (parent.get(node) !== root) { const next = parent.get(node); parent.set(node, root); node = next; }
    return root;
  };
  const join = (a, b) => { const left = find(a); const right = find(b); if (left !== right) parent.set(left < right ? right : left, left < right ? left : right); };
  const byKey = new Map();
  const link = (bucket, code) => { if (!byKey.has(bucket)) byKey.set(bucket, code); else join(byKey.get(bucket), code); };
  const firstWordOf = (customer) => PLAIN(customer.name).split(" ").find((word) => word.length >= 4 && !NAME_WORD_STOP.has(word)) || "";
  const namesPerRekening = new Map();
  for (const customer of customers) {
    if (customer.account_only || !customer.code) continue;
    parent.set(customer.code, customer.code);
    if (customer.account_number) {
      const names = namesPerRekening.get(customer.account_number) || new Set();
      names.add(firstWordOf(customer) || PLAIN(customer.name));
      namesPerRekening.set(customer.account_number, names);
    }
  }
  const realRekening = (value) => /^\d{5,}$/.test(String(value || "")) && (namesPerRekening.get(value)?.size || 0) < 3;
  for (const customer of customers) {
    if (customer.account_only || !customer.code) continue;
    const code = customer.code;
    const country = customer.country || "";
    const address = PLAIN(customer.address);
    const postcode = String(customer.postcode || "").replace(/\D/g, "").slice(0, 4);
    const firstWord = firstWordOf(customer);
    const start = code.slice(0, 4).toUpperCase();
    if (address.length < 5) continue;
    const place = `${country}|${address}|${postcode}`;
    if (realRekening(customer.account_number)) link(`A|${place}|${customer.account_number}`, code);
    if (firstWord) link(`W|${place}|${firstWord}`, code);
    if (start.length === 4) link(`S|${place}|${start}`, code);
  }
  return (code) => (parent.has(code) ? find(code) : code);
}
// One row per company (see companyFamilies) or per code.
function groupCustomers(customers, perCompany) {
  const groups = new Map();
  const familyOf = perCompany ? companyFamilies(customers) : null;
  for (const customer of customers) {
    const key = customer.account_only ? `S${customer.account_id}` : perCompany && customer.code ? `G${familyOf(customer.code)}` : `C${customer.code}`;
    const group = groups.get(key) || { key, members: [] };
    group.members.push(customer);
    groups.set(key, group);
  }
  return [...groups.values()].map(({ key, members: unsorted }) => {
    // The main code first: with a card, then the most bought, then the shortest name, then the code.
    const members = [...unsorted].sort((left, right) => (right.card ? 1 : 0) - (left.card ? 1 : 0) || (right.figures?.value || 0) - (left.figures?.value || 0)
      || String(left.name || "").length - String(right.name || "").length || String(left.code || "").localeCompare(String(right.code || "")));
    const byValue = [...members].sort((left, right) => (right.figures?.value || 0) - (left.figures?.value || 0));
    const lead = members.find((member) => member.figures?.value === byValue[0].figures?.value) || byValue[0];
    const months = {};
    const yoy = [0, 0, 0, 0];
    let hasYoy = false;
    const hgroups = new Map();
    let value = 0;
    let pieces = 0;
    for (const member of members) {
      const figures = member.figures;
      if (!figures) continue;
      value += figures.value || 0;
      pieces += figures.pieces || 0;
      for (const [month, [monthPieces, monthValue]] of Object.entries(figures.months || {})) {
        const entry = months[month] || (months[month] = [0, 0]);
        entry[0] += monthPieces;
        entry[1] += monthValue;
      }
      if (Array.isArray(figures.yoy)) { hasYoy = true; figures.yoy.forEach((amount, index) => { yoy[index] += Number(amount) || 0; }); }
      for (const [name, groupPieces, groupValue] of figures.hgroups || []) {
        const entry = hgroups.get(name) || [name, 0, 0];
        entry[1] += groupPieces;
        entry[2] += groupValue;
        hgroups.set(name, entry);
      }
    }
    const located = members.map((member) => locateCustomer(member) || (member.lead ? nearestArea(member.country, member.lead.lat, member.lead.lon) : null)).find(Boolean) || null;
    const salesOf = members.map((member) => member.sales).filter(Boolean);
    const visits = salesOf.map((entry) => dayOnly(entry.last_visit)).filter(Boolean).sort();
    const nexts = salesOf.map((entry) => dayOnly(entry.next_visit)).filter(Boolean).sort();
    const card = members.find((member) => member.card)?.card || null;
    const accountStatuses = salesOf.map((entry) => entry.status);
    // Former customer: in Connect's relation list, no card, no purchases in 12
    // months (a sales account on it -- prospect, lost ... -- wins).
    const allFormer = members.every((member) => member.former);
    const status = members.every((member) => member.account_only) && accountStatuses[0] === "lead" ? "lead"
      : accountStatuses.includes("submitted") ? "submitted"
      : allFormer ? accountStatuses.find((entry) => entry && entry !== "lead") || "former"
      : members.some((member) => !member.account_only) ? (value > 0 ? "buying" : "customer")
        : accountStatuses[0] || "prospect";
    const leadOf = members.find((member) => member.lead)?.lead || null;
    // Where it is, for distances: its own position (possible customers), its
    // town (looked up by the search), else its district / province capital.
    const exact = leadOf && Number.isFinite(leadOf.lat) ? { lat: leadOf.lat, lon: leadOf.lon, approx: false }
      : members.map((member) => member.point).find((point) => point && Number.isFinite(point.lat)) || null;
    const point = exact ? { lat: exact.lat, lon: exact.lon, approx: false } : located ? { lat: located.lat, lon: located.lon, approx: true } : null;
    return {
      status,
      point,
      lead: leadOf,
      former: allFormer ? members.find((member) => member.former)?.former || null : null,
      osm: members.find((member) => member.osm)?.osm || null,
      phone: members.map((member) => member.phone).find(Boolean) || "",
      account_only: members.every((member) => member.account_only),
      key,
      members,
      codes: members.map((member) => member.code).filter(Boolean).sort(),
      name: card?.name || lead.name,
      name2: card?.name2 || lead.name2 || "",
      country: lead.country,
      city: lead.city || members.find((member) => member.city)?.city || "",
      postcode: lead.postcode || members.find((member) => member.postcode)?.postcode || "",
      account_number: lead.account_number,
      card,
      place: located,
      value,
      pieces,
      months,
      months_bought: Object.values(months).filter(([, monthValue]) => monthValue > 0).length,
      last_month: Object.keys(months).filter((month) => months[month][1] > 0 || months[month][0] > 0).sort().pop() || "",
      yoy: hasYoy ? yoy : null,
      hgroups: [...hgroups.values()].sort((left, right) => right[2] - left[2] || right[1] - left[1]).slice(0, 4),
      sales: salesOf.length ? {
        account_ids: salesOf.map((entry) => entry.account_id),
        salesman: salesOf.map((entry) => entry.salesman).filter(Boolean)[0] || "",
        last_visit: visits[visits.length - 1] || "",
        next_visit: nexts[0] || "",
        visits: salesOf.reduce((sum, entry) => sum + (entry.visits || 0), 0),
        open_followups: salesOf.reduce((sum, entry) => sum + (entry.open_followups || 0), 0),
      } : null,
    };
  });
}
// "5PAG01 · 5PAG02 … (14 codes)" for a company with many sub-customers.
function codesLabel(codes, empty = "") {
  if (!codes.length) return empty;
  return codes.length <= 4 ? codes.join(" · ") : `${codes.slice(0, 3).join(" · ")} … (${codes.length} codes)`;
}
function yoyChange(yoy) {
  if (!yoy) return null;
  const [, , now, before] = yoy;
  if (!before && !now) return null;
  if (!before) return { label: "new", tone: "up" };
  const change = ((now - before) / before) * 100;
  return { label: `${change > 0 ? "+" : ""}${Math.round(change)}%`, tone: change >= 5 ? "up" : change <= -5 ? "down" : "flat" };
}

// Not (yet) a customer: a possible customer (OpenStreetMap) or a former one.
function isLooseRow(row) {
  return row.status === "lead" || row.status === "former";
}
// Its dot on the map (purple: possible customer; teal: former customer).
function dotOf(row, key = row.key) {
  if (row.status === "lead" && row.lead && Number.isFinite(row.lead.lat)) {
    return { key, lat: row.lead.lat, lon: row.lead.lon, name: row.name, kind: row.lead.kind, km: row.lead.km, near: row.lead.near };
  }
  if (row.status === "former" && row.point && !row.point.approx) {
    return { key, lat: row.point.lat, lon: row.point.lon, name: row.osm ? `${row.name} (now "${row.osm.name}"?)` : row.name, kind: "former customer", former: true, km: null, near: "" };
  }
  return null;
}

// The map's frame: all of Iberia, or one country (the dashboard).
const MAP_FRAMES = {
  all: { west: -9.8, east: 4.5, north: 44.0, south: 35.8 },
  PT: { west: -9.75, east: -6.0, north: 42.25, south: 36.85 },
  ES: { west: -9.5, east: 4.5, north: 44.0, south: 35.9 },
};
// Every frame is drawn 600 units wide, so bubbles, dots and lines keep their
// size whether it shows all of Iberia or 20 km around one shop.
const MAP_WIDTH_UNITS = 600;
const MAP_COS = Math.cos((40 * Math.PI) / 180);
// A frame around a point: the radius plus a margin each way.
function frameAround(point, km) {
  const lat = (km * 1.5) / 111;
  const lon = lat / Math.cos((point.lat * Math.PI) / 180);
  return { west: point.lon - lon, east: point.lon + lon, north: point.lat + lat, south: point.lat - lat };
}
function mapProjector(frame) {
  const scale = MAP_WIDTH_UNITS / ((frame.east - frame.west) * MAP_COS);
  const project = (lat, lon) => [(lon - frame.west) * MAP_COS * scale, (frame.north - lat) * scale];
  return {
    project,
    scale,
    width: MAP_WIDTH_UNITS,
    height: (frame.north - frame.south) * scale,
    ring: (ring, close = true) => ring.map(([lat, lon], index) => `${index ? "L" : "M"}${project(lat, lon).map((value) => value.toFixed(1)).join(" ")}`).join(" ") + (close ? " Z" : ""),
    inside: (lat, lon) => lon >= frame.west && lon <= frame.east && lat >= frame.south && lat <= frame.north,
  };
}

// Areas: { key, name, country, lat, lon, value, count, buying, pending, prospects, names }.
// Blue = bought in the period, amber ring = a signed form waiting for the
// financial control, grey = no purchases yet (prospects, quiet customers).
function IberiaCustomerMap({ areas, leads = [], onLead, selected, onSelect, frame = "all", compact = false, hint = "Click a bubble to filter the table.", ring = null, marks = [], depots = [], onDepot, lines = [] }) {
  const [hover, setHover] = useState(null);
  const map = mapProjector(typeof frame === "object" && frame ? frame : MAP_FRAMES[frame] || MAP_FRAMES.all);
  const scaleUp = 1;
  const onMap = areas.filter((area) => map.inside(area.lat, area.lon));
  const offMap = areas.filter((area) => !onMap.includes(area));
  const max = Math.max(1, ...onMap.map((area) => area.value));
  const radius = (area) => (5 + Math.sqrt(area.value / max) * 24) * scaleUp;
  const shown = hover ? areas.find((area) => area.key === hover) : null;
  const describe = (area) => [
    `${area.count} customer${area.count === 1 ? "" : "s"}`,
    area.value ? euro(area.value) : "",
    area.pending ? `${area.pending} waiting for control` : "",
    area.prospects ? `${area.prospects} prospect${area.prospects === 1 ? "" : "s"}` : "",
  ].filter(Boolean).join(" · ");
  const svg = (
    <svg viewBox={`0 0 ${map.width.toFixed(0)} ${map.height.toFixed(0)}`} role="img" aria-label="Customers per district (Portugal) and province (Spain), sized by purchase value">
      <path d={map.ring(IBERIA_OUTLINE)} className="sm-map-land" />
      {IBERIA_ISLANDS.map((ring, index) => <path key={index} d={map.ring(ring)} className="sm-map-land" />)}
      <path d={map.ring(PT_ES_BORDER, false)} className="sm-map-border" />
      {ring && map.inside(ring.lat, ring.lon) && (
        <circle cx={map.project(ring.lat, ring.lon)[0]} cy={map.project(ring.lat, ring.lon)[1]} r={(ring.km / 111) * map.scale} className="sm-map-ring" />
      )}
      {lines.map((line) => <path key={line.key} d={map.ring(line.points, false)} className="sm-map-route" />)}
      {leads.filter((lead) => map.inside(lead.lat, lead.lon)).map((lead) => {
        const [x, y] = map.project(lead.lat, lead.lon);
        return (
          <circle key={lead.key} cx={x} cy={y} r={compact ? 2.6 : 3.4} className={`sm-map-lead${lead.former ? " former" : ""}`} onClick={() => onLead?.(lead.key)}>
            <title>{`${lead.name} · ${lead.kind || "shop"}${lead.km !== null && lead.km !== undefined ? ` · ${lead.km} km from ${lead.near}` : ""}`}</title>
          </circle>
        );
      })}
      {[...onMap].sort((left, right) => right.value - left.value).map((area) => {
        const [x, y] = map.project(area.lat, area.lon);
        const r = radius(area);
        const isOn = selected === area.key;
        return (
          <g key={area.key} className={`sm-map-dot${area.buying ? " buying" : ""}${area.pending ? " pending" : ""}${area.planned ? " planned" : ""}${isOn ? " on" : ""}`}
            onMouseEnter={() => setHover(area.key)} onMouseLeave={() => setHover(null)} onClick={() => onSelect?.(isOn ? "" : area.key)}>
            <circle cx={x} cy={y} r={r + 6 * scaleUp} style={{ fill: "transparent", stroke: "none" }} />
            <circle cx={x} cy={y} r={r} className="sm-map-bubble" />
            {r >= 10 * scaleUp && <text x={x} y={y + 4 * scaleUp} textAnchor="middle" style={{ fontSize: `${11 * scaleUp}px` }}>{area.count}</text>}
            <title>{`${area.name}: ${describe(area)}`}</title>
          </g>
        );
      })}
      {depots.filter((depot) => map.inside(depot.lat, depot.lon)).map((depot) => {
        const [x, y] = map.project(depot.lat, depot.lon);
        const size = depot.on ? 7 : 5;
        return (
          <g key={depot.key} className={`sm-map-depot${depot.on ? " on" : ""}${depot.dim ? " dim" : ""}`} onClick={() => onDepot?.(depot.id)}>
            <rect x={x - size} y={y - size} width={size * 2} height={size * 2} transform={`rotate(45 ${x.toFixed(1)} ${y.toFixed(1)})`} />
            <title>{depot.title}</title>
          </g>
        );
      })}
      {marks.filter((mark) => map.inside(mark.lat, mark.lon)).map((mark) => {
        const [x, y] = map.project(mark.lat, mark.lon);
        return (
          <g key={mark.key} className="sm-map-mark">
            <circle cx={x} cy={y} r={7 * scaleUp + 2} />
            <text x={x} y={y + 3.5} textAnchor="middle">{mark.label}</text>
            <title>{mark.title}</title>
          </g>
        );
      })}
    </svg>
  );
  if (compact) {
    return (
      <div className="sm-map compact">
        {svg}
        <div className="sm-map-caption">{shown ? <><strong>{shown.name}</strong> · {describe(shown)}</> : <span className="muted">{hint}</span>}</div>
      </div>
    );
  }
  return (
    <div className="sm-map">
      {svg}
      <div className="sm-map-side">
        <div className="sm-map-legend">
          <span><i className="sm-key buying" /> bought in the period</span>
          <span><i className="sm-key pending" /> signed form, waiting for the financial control</span>
          <span><i className="sm-key" /> no purchases yet</span>
          {leads.some((lead) => !lead.former) && <span><i className="sm-key lead" /> possible customer ({leads.filter((lead) => !lead.former).length}, OpenStreetMap)</span>}
          {leads.some((lead) => lead.former) && <span><i className="sm-key former" /> former customer ({leads.filter((lead) => lead.former).length})</span>}
          {depots.length > 0 && <span><i className="sm-key depot" /> carrier base (click: that carrier){lines.length > 0 ? " · dashed: its way home from the border" : ""}</span>}
          <span className="muted">Size = purchase value. {hint}</span>
        </div>
        {shown ? (
          <div className="sm-map-info">
            <strong>{shown.name}</strong> <span className="muted">{COUNTRY_LABEL[shown.country]}</span>
            <div>{describe(shown)}</div>
            <ul>{shown.names.slice(0, 8).map((name) => <li key={name}>{name}</li>)}</ul>
          </div>
        ) : (
          <div className="sm-map-areas">
            {[...areas].sort((left, right) => right.value - left.value || right.count - left.count).slice(0, 12).map((area) => (
              <button type="button" key={area.key} className={`link-button${selected === area.key ? " on" : ""}`} onClick={() => onSelect?.(selected === area.key ? "" : area.key)}>
                {area.name} <span className="muted">{area.count} · {euro(area.value)}</span>
              </button>
            ))}
          </div>
        )}
        {offMap.length > 0 && <div className="muted">Not on the map: {offMap.map((area) => `${area.name} (${area.count})`).join(", ")}</div>}
      </div>
    </div>
  );
}
// Rows (grouped customers) -> map areas.
function areasOf(rows) {
  const areaMap = new Map();
  for (const row of rows) {
    if (!row.place || isLooseRow(row)) continue;
    const entry = areaMap.get(row.place.key) || { ...row.place, value: 0, count: 0, buying: false, pending: 0, prospects: 0, names: [] };
    entry.value += row.value;
    entry.count += 1;
    entry.buying = entry.buying || row.value > 0;
    if (row.status === "submitted") entry.pending += 1;
    if (row.status === "prospect") entry.prospects += 1;
    entry.names.push(row.name);
    areaMap.set(row.place.key, entry);
  }
  return areaMap;
}

function MonthBars({ months, range }) {
  const keys = monthsOfRange(range);
  const max = Math.max(1, ...keys.map((key) => months[key]?.[1] || 0));
  return (
    <div className="sm-bars" role="img" aria-label="Purchase value per month">
      {keys.map((key) => {
        const [pieces, value] = months[key] || [0, 0];
        return (
          <div key={key} className="sm-bar" title={`${monthLabel(key)}: ${euro(value)} · ${count(pieces)} pcs`}>
            <div className="sm-bar-track"><div className="sm-bar-fill" style={{ height: `${value > 0 ? Math.max(3, (value / max) * 100) : 0}%` }} /></div>
            <span>{monthLabel(key).slice(0, 3)}</span>
          </div>
        );
      })}
    </div>
  );
}

function CustomerDetail({ row, range, lastYear, onMakeAccount, onSetStatus, onNotSame, onOpenAccounts, onClose, transport = null }) {
  const change = yoyChange(row.yoy);
  return (
    <div className="sm-cust-detail">
      <div className="sm-cust-head">
        <div>
          <h3>{row.name}</h3>
          {row.name2 && <div className="muted">{row.name2}</div>}
          <div className="muted" title={row.codes.join(" · ")}>{codesLabel(row.codes, "No Connect code yet")}{row.account_number ? ` · Rekening ${row.account_number}` : ""} · {COUNTRY_LABEL[row.country]} · <span className={`sm-status ${row.status}`}>{STATUS_LABEL[row.status] || row.status}</span></div>
          {row.status === "submitted" && <div className="sm-warn">Signed form in -- not active for purchases until the financial control is done and it is activated in New accounts.</div>}
        </div>
        <button type="button" className="link-button" onClick={onClose}>✕</button>
      </div>
      <div className="sm-cust-grid">
        <div>
          <h4>Purchase value per month</h4>
          <MonthBars months={row.months} range={range} />
          <div className="sm-cust-figures">
            <span><strong>{euro(row.value)}</strong> · {count(row.pieces)} pcs · {row.months_bought}/{monthsOfRange(range).length} months</span>
            {row.yoy && (
              <span>Sales list: {euro(row.yoy[2])} vs {euro(row.yoy[3])} last year{lastYear ? ` (${shortDay(lastYear.from)} – ${shortDay(lastYear.to)})` : ""}
                {change && <b className={`sm-change ${change.tone}`}> {change.label}</b>}
              </span>
            )}
          </div>
          {row.hgroups.length > 0 && (
            <>
              <h4>Top groups</h4>
              <table className="data-table compact">
                <tbody>{row.hgroups.map(([name, pieces, value]) => <tr key={name}><td>{name}</td><td className="num">{count(pieces)} pcs</td><td className="num">{euro(value)}</td></tr>)}</tbody>
              </table>
            </>
          )}
        </div>
        <div>
          <h4>{row.former ? "Former customer" : "Connect card"}</h4>
          {row.former ? (
            <dl className="sm-card">
              <dt>Remark</dt><dd><span className="sm-status former">old customer</span> in Connect's relation list, no purchases in the last 12 months{row.former.marked ? " · marked * in Connect" : ""}. The details can be out of date (new name, new owner).</dd>
              <dt>Address</dt><dd>{row.members[0].address}<br />{row.postcode} {row.city}{row.former.address2 ? <><br /><span className="muted">also: {row.former.address2} {row.former.postcode2}</span></> : null}</dd>
              <dt>Area</dt><dd>{row.place ? row.place.name : "not found"}{row.point && !row.point.approx ? "" : " (town not placed yet)"}</dd>
              <dt>Phone</dt><dd>{row.former.phone_lost ? <span className="sm-warn">lost in Excel</span> : [row.former.phone, row.former.phone2].filter(Boolean).join(" · ") || "—"}</dd>
              {row.former.country_name && <><dt>Country (Connect)</dt><dd>{row.former.country_name}</dd></>}
              {row.osm && (
                <>
                  <dt>Now (OpenStreetMap)</dt>
                  <dd>
                    Maybe the same shop as <strong>{row.osm.name}</strong>{row.osm.kind ? ` (${row.osm.kind})` : ""} <span className="muted">-- {row.osm.how}</span>
                    {row.osm.phone && <div>Phone {row.osm.phone}</div>}
                    {row.osm.website && <div><a href={/^https?:/i.test(row.osm.website) ? row.osm.website : `https://${row.osm.website}`} target="_blank" rel="noreferrer">{row.osm.website}</a></div>}
                    {Number.isFinite(row.osm.lat) && <a href={`https://www.google.com/maps/search/?api=1&query=${row.osm.lat},${row.osm.lon}`} target="_blank" rel="noreferrer">Google Maps ↗</a>}
                    {" "}<button type="button" className="link-button" onClick={() => onNotSame(row)}>Not the same shop</button>
                  </dd>
                </>
              )}
            </dl>
          ) : row.card ? (
            <dl className="sm-card">
              <dt>Address</dt><dd>{row.card.address}<br />{row.card.postcode} {row.card.city}</dd>
              {(row.card.address2 || row.card.city2) && <><dt>Other address</dt><dd>{row.card.address2}<br />{row.card.postcode2} {row.card.city2}</dd></>}
              <dt>Area</dt><dd>{row.place ? `${row.place.name}${row.place.how === "place" ? " (from the place name)" : ""}` : "not found"}</dd>
              <dt>Phone</dt><dd>{row.card.phone_broken ? <span className="sm-warn" title="The file went through Excel: the digits are lost. Export the cards again without opening them in Excel.">lost in Excel ({row.card.phone})</span> : row.card.phone || "—"}</dd>
              {row.card.contacts?.length > 0 && <><dt>Contacts</dt><dd>{row.card.contacts.map((contact) => [contact.name, contact.role, contact.phone].filter(Boolean).join(" · ")).join("; ")}</dd></>}
              <dt>Language</dt><dd>{row.card.language || "—"}</dd>
              <dt>Credit limit</dt><dd>{row.card.credit_limit ? euro(row.card.credit_limit) : "—"}</dd>
              <dt>Payment term</dt><dd>{row.card.payment_term || "—"}{row.card.currency ? ` · ${row.card.currency}` : ""}</dd>
              {row.card.notes?.length > 0 && <><dt>Remarks</dt><dd>{row.card.notes.join(" ")}</dd></>}
            </dl>
          ) : row.lead ? (
            <dl className="sm-card">
              <dt>Kind</dt><dd>{row.lead.kind || "shop"} <span className="muted">(OpenStreetMap)</span></dd>
              <dt>Address</dt><dd>{[row.members[0].address, `${row.postcode} ${row.city}`.trim()].filter(Boolean).join(", ") || "not in OpenStreetMap"}{" "}
                {Number.isFinite(row.lead.lat) && <a href={`https://www.google.com/maps/search/?api=1&query=${row.lead.lat},${row.lead.lon}`} target="_blank" rel="noreferrer">Google Maps ↗</a>}</dd>
              <dt>Area</dt><dd>{row.place ? row.place.name : "—"}</dd>
              <dt>Near</dt><dd>{row.lead.near}{row.lead.km !== null ? ` · ${row.lead.km} km` : ""}</dd>
              {row.members[0].phone && <><dt>Phone</dt><dd>{row.members[0].phone}</dd></>}
              {row.members[0].email && <><dt>Email</dt><dd>{row.members[0].email}</dd></>}
              {row.lead.website && <><dt>Website</dt><dd><a href={/^https?:/i.test(row.lead.website) ? row.lead.website : `https://${row.lead.website}`} target="_blank" rel="noreferrer">{row.lead.website}</a></dd></>}
              {row.lead.notes && <><dt>Notes</dt><dd>{row.lead.notes}</dd></>}
            </dl>
          ) : row.account_only ? (
            <dl className="sm-card">
              <dt>Address</dt><dd>{row.members[0].address}<br />{row.postcode} {row.city}</dd>
              <dt>Area</dt><dd>{row.place ? row.place.name : "not found"}</dd>
              {row.members[0].phone && <><dt>Phone</dt><dd>{row.members[0].phone}</dd></>}
              {row.members[0].email && <><dt>Email</dt><dd>{row.members[0].email}</dd></>}
              {row.name2 && <><dt>Contact</dt><dd>{row.name2}</dd></>}
            </dl>
          ) : <p className="muted">No Connect card uploaded for this customer yet.</p>}
          <h4>Sales</h4>
          {row.sales ? (
            <p>
              {row.sales.visits} visit{row.sales.visits === 1 ? "" : "s"}{row.sales.last_visit ? `, last ${shortDay(row.sales.last_visit)}` : ""}
              {row.sales.next_visit ? ` · next ${shortDay(row.sales.next_visit)}` : ""}
              {row.sales.open_followups ? ` · ${row.sales.open_followups} open follow-up${row.sales.open_followups === 1 ? "" : "s"}` : ""}
              {row.sales.salesman ? ` · ${row.sales.salesman}` : ""}
              {" "}<button type="button" className="link-button" onClick={onOpenAccounts}>Open in Accounts</button>
              {(row.status === "lead" || row.status === "former") && (
                <span className="row-actions">
                  <button type="button" className="primary" onClick={() => onSetStatus(row, "prospect")}>Make prospect</button>
                  <button type="button" onClick={() => onSetStatus(row, "lost")}>Not interesting</button>
                </span>
              )}
            </p>
          ) : (
            <p className="muted">No sales account yet. {row.codes[0] && <button type="button" className={row.former ? "primary" : ""} onClick={() => onMakeAccount(row.codes[0])}>{row.former ? "Make prospect" : "Make account"}</button>}</p>
          )}
          {transport && (
            <>
              <h4>Transport</h4>
              {transport}
            </>
          )}
        </div>
      </div>
    </div>
  );
}

// Find possible customers: florists / garden centres / plant shops within a
// radius of our customers' towns, from OpenStreetMap (runs on the server;
// they are saved as accounts with status "possible customer").
const LEAD_KIND_OPTIONS = [["florist", "Florists"], ["garden_centre", "Garden centres / plant shops"]];
function LeadFinder({ apiJson, setError, setMessage, onClose, onDone }) {
  const [radius, setRadius] = useState(30);
  const [kinds, setKinds] = useState(["florist", "garden_centre"]);
  const [countries, setCountries] = useState(["PT", "ES"]);
  const [around, setAround] = useState("customers");
  const [status, setStatus] = useState(null);
  const [importing, setImporting] = useState(false);
  const fileRef = useRef(null);
  const wasRunning = useRef(false);
  const handlers = useRef({ setError, setMessage, onDone });
  handlers.current = { setError, setMessage, onDone };
  const poll = useCallback(() => apiJson("/api/sales/leads/search").then((payload) => {
    const { setError, setMessage, onDone } = handlers.current;
    setStatus(payload);
    if (wasRunning.current && !payload.job?.running) {
      wasRunning.current = false;
      const job = payload.job || {};
      if (job.error) setError(`Search stopped: ${job.error}`);
      else setMessage(`Possible customers: ${job.added} new, ${job.updated} already known (updated), around ${job.centres} places.${job.problems?.length ? ` Not everything worked: ${job.problems.slice(0, 4).join("; ")}` : ""}`);
      onDone();
    }
    if (payload.job?.running) wasRunning.current = true;
    return payload;
  }).catch((loadError) => handlers.current.setError(loadError.message)), [apiJson]);
  useEffect(() => { poll(); }, [poll]);
  useEffect(() => {
    if (!status?.job?.running) return undefined;
    const timer = setInterval(poll, 3000);
    return () => clearInterval(timer);
  }, [status?.job?.running, poll]);
  const toggle = (list, setList, key) => setList(list.includes(key) ? list.filter((entry) => entry !== key) : [...list, key]);
  async function start() {
    try {
      const payload = await apiJson("/api/sales/leads/search", { method: "POST", body: JSON.stringify({ radius_km: Number(radius), kinds, countries, around }) });
      wasRunning.current = true;
      setStatus((current) => ({ ...(current || {}), job: payload.job }));
    } catch (startError) {
      setError(startError.message);
    }
  }
  // A file made outside the app with the same search (OpenStreetMap turns
  // the server away when it is busy).
  async function uploadPrepared(event) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    setImporting(true);
    try {
      const result = await apiJson("/api/sales/leads/import", { method: "POST", body: JSON.stringify({ file_name: file.name, file_base64: await fileToBase64(file) }) });
      setMessage(`Possible customers from ${file.name}: ${result.added} new, ${result.updated} already known (updated), ${result.skipped} left out (already a customer / account)${result.invalid ? `, ${result.invalid} not readable` : ""}.`);
      await poll();
      onDone();
    } catch (importError) {
      setError(importError.message);
    } finally {
      setImporting(false);
    }
  }
  const job = status?.job;
  const running = Boolean(job?.running);
  return (
    <div className="sm-cust-detail">
      <div className="sm-cust-head">
        <div>
          <h3>Find possible customers</h3>
          <div className="muted">Shops near the towns of our customers (or of our former customers), from OpenStreetMap. Saved as accounts with status "possible customer" -- make one a prospect and plan a visit. Found again later, nothing you changed is overwritten.</div>
        </div>
        <button type="button" className="link-button" onClick={onClose}>✕</button>
      </div>
      <div className="sm-plan">
        <label className="sm-check">Around <select value={around} onChange={(event) => setAround(event.target.value)} disabled={running}>
          <option value="customers">our customers</option>
          <option value="former">former customers</option>
          <option value="both">customers + former customers</option>
        </select></label>
        <label className="sm-check">Radius <input type="number" min={2} max={50} value={radius} onChange={(event) => setRadius(event.target.value)} style={{ width: 70 }} disabled={running} /> km</label>
        {LEAD_KIND_OPTIONS.map(([key, label]) => (
          <label key={key} className="sm-check"><input type="checkbox" checked={kinds.includes(key)} onChange={() => toggle(kinds, setKinds, key)} disabled={running} /> {label}</label>
        ))}
        {["PT", "ES"].map((key) => (
          <label key={key} className="sm-check"><input type="checkbox" checked={countries.includes(key)} onChange={() => toggle(countries, setCountries, key)} disabled={running} /> {COUNTRY_LABEL[key]}</label>
        ))}
        <button type="button" className="primary" onClick={start} disabled={running || importing || !kinds.length || !countries.length}>{running ? "Searching…" : "Search"}</button>
        <span className="muted">or</span>
        <button type="button" onClick={() => fileRef.current?.click()} disabled={running || importing}>{importing ? "Loading…" : "Upload prepared file"}</button>
        <input ref={fileRef} type="file" accept=".json,application/json" hidden onChange={uploadPrepared} />
      </div>
      {job && (job.running || job.finished_at) && (
        <div className="muted">
          {job.step}{job.running ? "…" : ""}
          {job.towns ? ` · towns ${job.towns_done}/${job.towns}` : ""}
          {job.centres ? ` · searched ${job.centres_done}/${job.centres}` : ""}
          {job.found ? ` · ${job.found} shops found` : ""}
          {!job.running && job.finished_at ? ` · last run ${shortDay(job.finished_at)} by ${job.by}: ${job.added} new, ${job.updated} updated` : ""}
        </div>
      )}
      {status?.leads && <div className="muted">In the database now: {Object.entries(status.leads).map(([key, amount]) => `${amount} ${COUNTRY_LABEL[key] || key}`).join(", ") || "none"}. Data © OpenStreetMap contributors.</div>}
    </div>
  );
}

const STATUS_LABEL = { former: "former customer", lead: "possible customer", buying: "buying", customer: "customer", submitted: "waiting for control", prospect: "prospect", active: "active", lost: "lost" };
const CUSTOMER_SORTS = {
  name: (row) => row.name.toLowerCase(),
  status: (row) => ["submitted", "buying", "customer", "active", "prospect", "lead", "former", "lost"].indexOf(row.status),
  area: (row) => `${row.country}${row.place?.name || "~"}`,
  value: (row) => row.value,
  pieces: (row) => row.pieces,
  change: (row) => (row.yoy ? (row.yoy[3] ? (row.yoy[2] - row.yoy[3]) / row.yoy[3] : 9) : -9),
  months: (row) => row.months_bought,
  last: (row) => row.last_month,
  visit: (row) => row.sales?.last_visit || "",
};

function CustomersTab({ apiJson, setError, setMessage, reloadAccounts, chooseTab }) {
  const [data, setData] = useState(() => salesCached(CUSTOMERS_URL));
  const [loading, setLoading] = useState(false);
  const [country, setCountry] = useState("");
  const [search, setSearch] = useState("");
  const [onlyBuying, setOnlyBuying] = useState(false);
  const [perCompany, setPerCompany] = useState(true);
  const [area, setArea] = useState("");
  const [sort, setSort] = useState({ key: "value", dir: -1 });
  const [openKey, setOpenKey] = useState("");
  const [uploading, setUploading] = useState(false);
  // Customers + accounts / possible customers (OpenStreetMap) / everything.
  const [show, setShow] = useState("customers");
  const [leadsOnMap, setLeadsOnMap] = useState(true);
  const [formerOnMap, setFormerOnMap] = useState(false);
  const [finder, setFinder] = useState(null);
  const [carrierData, setCarrierData] = useState(() => salesCached(CARRIERS_URL));
  const loadCarriers = useCallback((force = true) => cachedSalesJson(apiJson, CARRIERS_URL, { force }).then(setCarrierData).catch(() => setCarrierData({ carriers: [], links: [] })), [apiJson]);
  useEffect(() => { loadCarriers(false); }, [loadCarriers]);
  const fileRef = useRef(null);
  const load = useCallback((fresh = false, force = true) => {
    setLoading(true);
    return cachedSalesJson(apiJson, CUSTOMERS_URL, { fresh, force })
      .then(setData)
      .catch((loadError) => setError(loadError.message))
      .finally(() => setLoading(false));
  }, [apiJson, setError]);
  useEffect(() => { load(false, false); }, [load]);

  async function upload(event) {
    const files = [...(event.target.files || [])];
    event.target.value = "";
    if (!files.length) return;
    setUploading(true);
    const lines = [];
    try {
      for (const file of files) {
        const result = await apiJson("/api/sales/customers/import", { method: "POST", body: JSON.stringify({ file_name: file.name, file_base64: await fileToBase64(file) }) });
        const countries = Object.entries(result.by_country || {}).map(([key, amount]) => `${amount} ${key}`).join(", ");
        if (result.kind === "relations") {
          lines.push(`${file.name}: relation list, ${result.relations} customer codes of ${result.accounts} companies (${countries}; ${result.added} new, ${result.updated} updated). Those without a card and without purchases in 12 months show as former customers; their towns are looked up on the map in the background.`
            + (result.broken_phones ? ` ${result.broken_phones} phone numbers were lost in Excel.` : ""));
          continue;
        }
        lines.push(`${file.name}: ${result.cards} cards (${countries}; ${result.added} new, ${result.updated} updated)`
          + (result.skipped?.length ? ` · skipped, other country: ${result.skipped.join(", ")}` : "")
          + (result.broken_phones ? ` · ${result.broken_phones} phone numbers were lost in Excel (export again without opening in Excel)` : ""));
      }
      setMessage(lines.join(" — "));
      await load();
    } catch (uploadError) {
      setError(uploadError.message);
    } finally {
      setUploading(false);
    }
  }
  async function makeAccount(code) {
    try {
      const result = await apiJson("/api/sales/accounts", { method: "POST", body: JSON.stringify({ connect_code: code }) });
      setMessage(`Account made for ${code}${result?.account?.status === "prospect" ? " (as a prospect -- a former customer)" : ""}.`);
      reloadAccounts();
      await load();
    } catch (saveError) {
      setError(saveError.message);
    }
  }

  async function notSameShop(row) {
    try {
      for (const code of row.codes) await apiJson("/api/sales/former/not-same", { method: "POST", body: JSON.stringify({ code, account_id: row.osm.account_id }) });
      setMessage(`${row.name} and "${row.osm.name}" are now kept apart.`);
      await load();
    } catch (saveError) {
      setError(saveError.message);
    }
  }
  async function setAccountStatus(row, status) {
    try {
      await apiJson(`/api/sales/accounts/${row.sales?.account_ids?.[0] || row.members[0].account_id}`, { method: "PATCH", body: JSON.stringify({ status }) });
      setMessage(status === "prospect" ? `${row.name} is now a prospect -- plan a visit in Visits.` : `${row.name} marked as not interesting.`);
      reloadAccounts();
      await load();
    } catch (saveError) {
      setError(saveError.message);
    }
  }

  const customers = data?.customers || [];
  const grouped = groupCustomers(customers.filter((customer) => !customer.is_retour), perCompany);
  const words = search.toLowerCase().split(/\s+/).filter(Boolean);
  const inCountry = grouped.filter((row) => !country || row.country === country);
  const leadRows = inCountry.filter((row) => row.status === "lead" && row.lead);
  const formerRows = inCountry.filter((row) => row.status === "former");
  const leadDots = [
    ...(show === "leads" || show === "all" || (show === "customers" && leadsOnMap) ? leadRows : []),
    ...(show === "former" || show === "all" || (show === "customers" && formerOnMap) ? formerRows : []),
  ].map((row) => dotOf(row)).filter(Boolean);
  const base = inCountry
    .filter((row) => (show === "all" ? true : show === "leads" ? row.status === "lead" : show === "former" ? row.status === "former"
      : !isLooseRow(row) && row.members.every((member) => member.sales?.status !== "lost" || !member.account_only)))
    .filter((row) => !onlyBuying || row.value > 0)
    .filter((row) => words.every((word) => `${row.name} ${row.name2} ${row.codes.join(" ")} ${row.city} ${row.postcode} ${row.place?.name || ""}`.toLowerCase().includes(word)));
  // The map shows what the other filters leave; a clicked area then filters the table.
  const areaMap = areasOf(base);
  const areas = [...areaMap.values()];
  const sortValue = CUSTOMER_SORTS[sort.key] || CUSTOMER_SORTS.value;
  const list = base
    .filter((row) => !area || row.place?.key === area)
    .sort((left, right) => {
      const a = sortValue(left);
      const b = sortValue(right);
      return (a < b ? -1 : a > b ? 1 : 0) * sort.dir || right.value - left.value;
    });
  const unplaced = base.filter((row) => !row.place).length;
  const noCard = base.filter((row) => !row.card).length;
  const totals = list.reduce((sum, row) => ({ value: sum.value + row.value, pieces: sum.pieces + row.pieces }), { value: 0, pieces: 0 });
  const open = list.find((row) => row.key === openKey) || grouped.find((row) => row.key === openKey) || null;
  const header = (key, label, className = "") => (
    <th className={`${className} sortable`} aria-sort={sort.key === key ? (sort.dir > 0 ? "ascending" : "descending") : "none"}>
      <button type="button" className="link-button" onClick={() => setSort(sort.key === key ? { key, dir: -sort.dir } : { key, dir: key === "name" || key === "area" ? 1 : -1 })}>
        {label}{sort.key === key ? (sort.dir > 0 ? " ▲" : " ▼") : ""}
      </button>
    </th>
  );
  return (
    <div className="sm-tab">
      <div className="ik-filter-group">
        {["", "PT", "ES"].map((key) => (
          <button key={key || "all"} type="button" className={`ik-chip${country === key ? " on" : ""}`} onClick={() => { setCountry(key); setArea(""); }}>{key ? COUNTRY_LABEL[key] : "PT + ES"}</button>
        ))}
        <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search name, code, city, postcode, area…" />
        <select value={show} onChange={(event) => { setShow(event.target.value); setArea(""); }} aria-label="Show">
          <option value="customers">Customers + accounts</option>
          <option value="leads">Possible customers ({leadRows.length})</option>
          <option value="former">Former customers ({formerRows.length})</option>
          <option value="all">All</option>
        </select>
        <select value={area} onChange={(event) => setArea(event.target.value)} aria-label="Region">
          <option value="">All regions</option>
          {[...new Map(base.filter((row) => row.place).map((row) => [row.place.key, `${row.place.name}${country ? "" : ` (${row.country})`}`])).entries()]
            .sort((left, right) => left[1].localeCompare(right[1]))
            .map(([key, name]) => <option key={key} value={key}>{name} ({base.filter((row) => row.place?.key === key).length})</option>)}
        </select>
        {show === "customers" && leadRows.length > 0 && <label className="sm-check"><input type="checkbox" checked={leadsOnMap} onChange={(event) => setLeadsOnMap(event.target.checked)} /> Possible customers on the map</label>}
        {show === "customers" && formerRows.length > 0 && <label className="sm-check"><input type="checkbox" checked={formerOnMap} onChange={(event) => setFormerOnMap(event.target.checked)} /> Former customers on the map</label>}
        <button type="button" onClick={() => setFinder({})}>Find possible customers</button>
        <label className="sm-check"><input type="checkbox" checked={onlyBuying} onChange={(event) => setOnlyBuying(event.target.checked)} /> Only buying</label>
        <label className="sm-check"><input type="checkbox" checked={perCompany} onChange={(event) => setPerCompany(event.target.checked)} /> One row per company (same Rekening, sub-customers: same code start / address)</label>
        <button type="button" onClick={() => fileRef.current?.click()} disabled={uploading}>{uploading ? "Uploading…" : "Upload Connect cards / relation list"}</button>
        <input ref={fileRef} type="file" accept=".csv,.txt" multiple hidden onChange={upload} />
        <button type="button" className="link-button" onClick={() => load(true)} disabled={loading}>{loading ? "Loading…" : "Refresh figures"}</button>
      </div>
      <div className="muted">
        {data?.range ? `Purchase value = Klant inzicht, ${monthLabel(data.range.from)} – ${monthLabel(data.range.to)}${data.figures_made_at ? ` (worked out ${new Date(data.figures_made_at).toLocaleString("nl-NL", { day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" })})` : ""}. ` : ""}
        {data ? `${data.cards} Connect cards uploaded. ` : ""}
        {noCard ? `${noCard} without a card. ` : ""}
        {unplaced ? `${unplaced} without a place on the map. ` : ""}
        {data?.figures_error ? `Klant inzicht figures failed: ${data.figures_error} ` : ""}
        {data?.former_geo?.running ? `Placing former customers' towns on the map: ${data.former_geo.done} / ${data.former_geo.towns} (Refresh figures to see more). ` : ""}
      </div>
      {data && !customers.length && <div className="notice">No PT / ES customers yet. Upload Connect's customer cards (klantkaart print, CSV) for Portugal and Spain.</div>}
      {finder && <LeadFinder apiJson={apiJson} setError={setError} setMessage={setMessage} onClose={() => setFinder(null)} onDone={() => { load(); reloadAccounts(); setShow("leads"); }} />}
      {(areas.length > 0 || leadDots.length > 0) && <IberiaCustomerMap areas={show === "leads" ? [] : areas} leads={leadDots} onLead={(key) => setOpenKey(key)} selected={area} onSelect={setArea} />}
      {area && <div className="notice">Showing {areaMap.get(area)?.name || area} only. <button type="button" className="link-button" onClick={() => setArea("")}>Show all</button></div>}
      {open && <CustomerDetail key={open.key} row={open} range={data?.range} lastYear={data?.last_year} onMakeAccount={makeAccount} onSetStatus={setAccountStatus} onNotSame={notSameShop} onOpenAccounts={() => chooseTab("accounts")} onClose={() => setOpenKey("")}
        transport={<CustomerCarriers row={open} carrierData={carrierData} allRows={grouped.filter((row) => !isLooseRow(row))} apiJson={apiJson} setError={setError} onChanged={loadCarriers} />} />}
      <div className="table-scroll">
        <table className="data-table sm-cust-table">
          <thead>
            <tr>
              {header("name", "Customer")}
              {header("status", "Status")}
              {header("area", "Place")}
              {header("value", "Purchase €", "num")}
              {header("pieces", "Pieces", "num")}
              {header("change", "vs last year", "num")}
              {header("months", "Months", "num")}
              {header("last", "Last bought")}
              <th>Top groups</th>
              <th>Credit · term</th>
              {header("visit", "Sales")}
            </tr>
          </thead>
          <tbody>
            {list.map((row) => {
              const change = yoyChange(row.yoy);
              return (
                <tr key={row.key} className={`clickable-row${openKey === row.key ? " selected-row" : ""}`} onClick={() => setOpenKey(openKey === row.key ? "" : row.key)}>
                  <td>
                    <strong>{row.name}</strong>
                    <div className="muted small" title={row.codes.join(" · ")}>{codesLabel(row.codes, "no Connect code yet")}</div>
                  </td>
                  <td><span className={`sm-status ${row.status}`}>{STATUS_LABEL[row.status] || row.status}</span></td>
                  <td>
                    {row.city}{row.postcode ? ` ${row.postcode}` : ""}
                    <div className="muted small">{row.place ? `${row.place.name}, ${row.country}` : row.country}{row.lead ? ` · ${row.lead.kind}${row.lead.km !== null ? `, ${row.lead.km} km from ${row.lead.near}` : ""}` : ""}</div>
                  </td>
                  <td className="num">{row.value ? euro(row.value) : "—"}</td>
                  <td className="num">{row.pieces ? count(row.pieces) : "—"}</td>
                  <td className="num">{change ? <span className={`sm-change ${change.tone}`}>{change.label}</span> : ""}</td>
                  <td className="num">{row.months_bought || ""}</td>
                  <td>{monthLabel(row.last_month)}</td>
                  <td className="small">{row.hgroups.slice(0, 3).map(([name]) => name).join(", ")}</td>
                  <td className="small">{row.card ? [row.card.credit_limit ? euro(row.card.credit_limit) : "", row.card.payment_term].filter(Boolean).join(" · ") : ""}</td>
                  <td className="small">
                    {row.sales ? [row.sales.last_visit ? `visited ${shortDay(row.sales.last_visit)}` : "no visit yet", row.sales.next_visit ? `next ${shortDay(row.sales.next_visit)}` : "", row.sales.open_followups ? `${row.sales.open_followups} open` : ""].filter(Boolean).join(" · ") : <span className="muted">no account</span>}
                  </td>
                </tr>
              );
            })}
          </tbody>
          {list.length > 0 && (
            <tfoot>
              <tr><td colSpan={3}>{list.length} {perCompany ? "companies" : "customers"}</td><td className="num">{euro(totals.value)}</td><td className="num">{count(totals.pieces)}</td><td colSpan={6} /></tr>
            </tfoot>
          )}
        </table>
      </div>
    </div>
  );
}

// ---- Carriers --------------------------------------------------------------------
// Which transport company delivers which customer, and a guess for the ones
// without one. A carrier loads in Holland and drives home to its base in
// Portugal / Spain; it delivers what lies on that way (or close to it). So
// the guess is the detour: border (Irun or La Jonquera, whichever it would
// use) -> customer -> base, minus border -> base, in straight-line km. A
// carrier that already delivers customers close by is the strongest guess;
// flower / plant specialists get a small head start.
const DUTCH_AUCTION = { lat: 52.26, lon: 4.76 };
const IBERIA_ENTRIES = [{ name: "Irun", lat: 43.338, lon: -1.789 }, { name: "La Jonquera", lat: 42.419, lon: 2.874 }];
const CARRIER_NEARBY_KM = 40;
const CARRIER_TAG_LABEL = { flowers: "flowers", plants: "plants", reefer: "reefer", groupage: "groupage", "full loads": "full loads", express: "express" };
function carrierBases(carrier) {
  return [{ town: carrier.hq_town, lat: carrier.lat, lon: carrier.lon }, ...(carrier.bases || [])].filter((base) => Number.isFinite(base.lat) && Number.isFinite(base.lon));
}
function viaKm(entry, base) {
  return kmBetweenPoints(DUTCH_AUCTION, entry) + kmBetweenPoints(entry, base);
}
function entryFor(base) {
  return IBERIA_ENTRIES.reduce((best, entry) => (viaKm(entry, base) < viaKm(best, base) ? entry : best));
}
// The borders it would come in by: the shortest, and the other when that is
// at most 10% longer (Murcia / Valencia: both; Lisbon: only Irun).
function entriesFor(base) {
  const shortest = viaKm(entryFor(base), base);
  return IBERIA_ENTRIES.filter((entry) => viaKm(entry, base) <= shortest * 1.1);
}
// The smallest detour over its bases and both borders; a shop close to a base
// counts with its distance from there (it also delivers around home).
function carrierDetour(carrier, point) {
  let best = null;
  for (const base of carrierBases(carrier)) {
    const fromBase = kmBetweenPoints(point, base);
    for (const entry of entriesFor(base)) {
      const detour = kmBetweenPoints(entry, point) + fromBase - kmBetweenPoints(entry, base);
      const nearBase = fromBase < detour;
      const km = Math.max(0, Math.round(nearBase ? fromBase : detour));
      if (!best || km < best.km) best = { km, base, entry, nearBase, fromBase: Math.round(fromBase) };
    }
  }
  return best;
}
// A customer row's keys (Connect codes and sales accounts) and the key a new link gets.
function customerKeysOf(row) {
  const keys = new Set();
  for (const member of row.members) {
    if (member.code) keys.add(`c:${String(member.code).toUpperCase()}`);
    if (member.account_id) keys.add(`a:${member.account_id}`);
    if (member.sales?.account_id) keys.add(`a:${member.sales.account_id}`);
  }
  return [...keys];
}
function linkKeyOf(row) {
  const member = row.members.find((entry) => entry.code) || row.members[0];
  if (member?.code) return `c:${String(member.code).toUpperCase()}`;
  const accountId = member?.account_id || member?.sales?.account_id;
  return accountId ? `a:${accountId}` : "";
}
function carrierLinksOf(row, linksByKey) {
  const seen = new Map();
  for (const key of customerKeysOf(row)) for (const link of linksByKey.get(key) || []) if (!seen.has(link.carrier_id)) seen.set(link.carrier_id, link);
  return [...seen.values()].sort((left, right) => (left.role === "main" ? 0 : 1) - (right.role === "main" ? 0 : 1));
}
function linksByKeyOf(links) {
  const map = new Map();
  for (const link of links) map.set(link.customer_key, [...(map.get(link.customer_key) || []), link]);
  return map;
}
// A carrier based outside Portugal / Spain (Getru, NL): it drives down from
// Holland and back, so it can deliver anywhere -- a guess after the ones on
// their way home, unless it already delivers customers close by.
function isForeignCarrier(carrier) {
  return carrier.country !== "PT" && carrier.country !== "ES";
}
// served: [{ key, point, carrierIds }] = customers that already have a carrier.
function predictCarriers(row, carriers, served) {
  if (!row.point) return [];
  return carriers.filter((carrier) => carrier.active).map((carrier) => {
    const route = isForeignCarrier(carrier)
      ? { km: 120, foreign: true, base: { town: carrier.hq_town }, entry: null, nearBase: false, fromBase: null }
      : carrierDetour(carrier, row.point);
    if (!route) return null;
    const nearby = served.filter((other) => other.key !== row.key && other.carrierIds.has(carrier.id) && kmBetweenPoints(other.point, row.point) <= CARRIER_NEARBY_KM).length;
    const flowers = carrier.tags.includes("flowers") || carrier.tags.includes("plants");
    return { carrier, route, nearby, flowers, score: route.km - (flowers ? 30 : 0) - Math.min(nearby, 3) * 60 };
  }).filter((guess) => guess && (guess.nearby > 0 || guess.route.km <= 200)).sort((left, right) => left.score - right.score);
}
function guessLabel(guess) {
  if (guess.nearby) return { tone: "high", text: `delivers ${guess.nearby} customer${guess.nearby === 1 ? "" : "s"} within ${CARRIER_NEARBY_KM} km` };
  if (guess.route.foreign) return { tone: "low", text: `from ${guess.carrier.hq_town || "abroad"}, delivers all over` };
  const tone = guess.route.km <= 25 ? "high" : guess.route.km <= 75 ? "mid" : "low";
  if (guess.route.nearBase) return { tone, text: `${guess.route.fromBase} km from its base` };
  if (guess.route.km <= 25) return { tone, text: "on its way home" };
  return { tone, text: `≈${guess.route.km} km off its way home` };
}
function guessTitle(guess) {
  if (guess.route.foreign) return `${guess.carrier.name}: based in ${guess.carrier.hq_town || guess.carrier.country}, drives down from Holland and delivers all over Portugal / Spain${guess.nearby ? `; already delivers ${guess.nearby} of our customers within ${CARRIER_NEARBY_KM} km` : ""}`;
  return `${guess.carrier.name}: ${guess.route.nearBase ? `around its base ${guess.route.base.town}` : `${guess.route.entry.name} → ${guess.route.base.town}, detour ≈${guess.route.km} km (straight line)`}, ${guess.route.fromBase} km from its base`
    + `${guess.nearby ? `; already delivers ${guess.nearby} of our customers within ${CARRIER_NEARBY_KM} km` : ""}${guess.flowers ? "; flower / plant specialist" : ""}`;
}
function servedOf(rows, linksByKey) {
  return rows.filter((row) => row.point).map((row) => ({ key: row.key, point: row.point, carrierIds: new Set(carrierLinksOf(row, linksByKey).map((link) => link.carrier_id)) })).filter((entry) => entry.carrierIds.size);
}
function CarrierContact({ carrier }) {
  const bits = [carrier.contact, carrier.phone && <a key="p" href={`tel:${carrier.phone.replace(/\s+/g, "")}`}>{carrier.phone}</a>, carrier.email && <a key="e" href={`mailto:${carrier.email}`}>{carrier.email}</a>].filter(Boolean);
  if (!bits.length) return <span className="muted">no contact yet</span>;
  return <>{bits.map((bit, index) => <React.Fragment key={index}>{index ? " · " : ""}{bit}</React.Fragment>)}</>;
}
async function saveCarrierLink(apiJson, row, carrierId, role = "main") {
  const customerKey = linkKeyOf(row);
  if (!customerKey) throw new Error("This customer has no Connect code or account to link to");
  await apiJson("/api/sales/carriers/links", { method: "POST", body: JSON.stringify({ customer_key: customerKey, carrier_id: carrierId, role }) });
}
async function removeCarrierLink(apiJson, link) {
  await apiJson("/api/sales/carriers/links", { method: "DELETE", body: JSON.stringify({ customer_key: link.customer_key, carrier_id: link.carrier_id }) });
}

// The Transport block of a customer (Customers tab and Carriers tab).
function CustomerCarriers({ row, carrierData, allRows, apiJson, setError, onChanged }) {
  const [adding, setAdding] = useState("");
  const [busy, setBusy] = useState(false);
  if (!carrierData) return <p className="muted">Loading carriers…</p>;
  const carriers = carrierData.carriers || [];
  const byId = new Map(carriers.map((carrier) => [carrier.id, carrier]));
  const linksByKey = linksByKeyOf(carrierData.links || []);
  const links = carrierLinksOf(row, linksByKey);
  const guesses = predictCarriers(row, carriers, servedOf(allRows, linksByKey)).filter((guess) => !links.some((link) => link.carrier_id === guess.carrier.id)).slice(0, 3);
  const run = async (work) => {
    setBusy(true);
    try { await work(); await onChanged(); } catch (saveError) { setError(saveError.message); } finally { setBusy(false); }
  };
  return (
    <div className="sm-transport">
      {links.length ? (
        <ul className="sm-carrier-links">
          {links.map((link) => {
            const carrier = byId.get(link.carrier_id);
            if (!carrier) return null;
            return (
              <li key={link.carrier_id}>
                <strong>{carrier.name}</strong> <span className="muted">{link.role === "backup" ? "backup" : "main"} · {carrier.hq_town}</span>
                <div className="small"><CarrierContact carrier={carrier} /></div>
                <span className="row-actions">
                  <button type="button" className="link-button" disabled={busy} onClick={() => run(() => saveCarrierLink(apiJson, row, carrier.id, link.role === "main" ? "backup" : "main"))}>{link.role === "main" ? "make backup" : "make main"}</button>
                  <button type="button" className="link-button" disabled={busy} onClick={() => run(() => removeCarrierLink(apiJson, link))}>unlink</button>
                </span>
              </li>
            );
          })}
        </ul>
      ) : <p className="muted">No carrier linked yet.</p>}
      {guesses.length > 0 && (
        <div className="sm-guesses">
          <span className="muted small">{links.length ? "Also on the way:" : "Likely:"}</span>
          {guesses.map((guess) => {
            const label = guessLabel(guess);
            return (
              <button type="button" key={guess.carrier.id} className={`sm-guess ${label.tone}`} title={`${guessTitle(guess)} -- click to link`} disabled={busy}
                onClick={() => run(() => saveCarrierLink(apiJson, row, guess.carrier.id, links.some((link) => link.role === "main") ? "backup" : "main"))}>
                + {guess.carrier.name} <span>{label.text}</span>
              </button>
            );
          })}
        </div>
      )}
      {!row.point && <p className="muted small">No position for this customer, so no guess.</p>}
      <div className="sm-plan-row">
        <select value={adding} onChange={(event) => setAdding(event.target.value)} aria-label="Carrier">
          <option value="">Link another carrier…</option>
          {carriers.filter((carrier) => carrier.active && !links.some((link) => link.carrier_id === carrier.id)).map((carrier) => <option key={carrier.id} value={carrier.id}>{carrier.name} ({carrier.hq_town}, {carrier.country})</option>)}
        </select>
        <button type="button" disabled={!adding || busy} onClick={() => run(async () => { await saveCarrierLink(apiJson, row, Number(adding), links.some((link) => link.role === "main") ? "backup" : "main"); setAdding(""); })}>Link</button>
      </div>
    </div>
  );
}

const EMPTY_CARRIER = { name: "", country: "PT", hq_town: "", hq_region: "", tags: [], description: "", website: "", phone: "", email: "", contact: "", notes: "", active: true, bases: [] };
function CarrierEditor({ carrier, prefill = null, tags, apiJson, setError, setMessage, onSaved, onClose }) {
  const [form, setForm] = useState(() => ({
    ...EMPTY_CARRIER, ...(carrier || prefill || {}),
    bases_text: (carrier?.bases || []).map((base) => base.town).join(", "),
    codes_text: ((carrier || prefill)?.connect_codes || []).join(", "),
    position: carrier && Number.isFinite(carrier.lat) ? `${carrier.lat.toFixed(4)}, ${carrier.lon.toFixed(4)}` : "",
  }));
  const [saving, setSaving] = useState(false);
  const set = (key) => (event) => setForm({ ...form, [key]: event.target.type === "checkbox" ? event.target.checked : event.target.value });
  async function save() {
    const body = {
      name: form.name, country: form.country, hq_town: form.hq_town, hq_region: form.hq_region, tags: form.tags, description: form.description,
      website: form.website, phone: form.phone, email: form.email, contact: form.contact, notes: form.notes, active: form.active,
      connect_codes: form.codes_text,
      bases: form.bases_text.split(/[,;\n]/).map((town) => town.trim()).filter(Boolean).map((town) => (carrier?.bases || []).find((base) => base.town === town) || { town }),
    };
    const oldPosition = carrier && Number.isFinite(carrier.lat) ? `${carrier.lat.toFixed(4)}, ${carrier.lon.toFixed(4)}` : "";
    const position = form.position.trim();
    if (position !== oldPosition) {
      const numbers = position.split(/[,\s]+/).map(Number).filter((value) => Number.isFinite(value));
      if (position && numbers.length === 2) { body.lat = numbers[0]; body.lon = numbers[1]; }
      else if (!position) { body.lat = null; body.lon = null; }
      else { setError("Position: give it as lat, lon (e.g. 39.4036, -9.1386), or leave it empty to look the town up"); return; }
    }
    setSaving(true);
    try {
      const result = carrier
        ? await apiJson(`/api/sales/carriers/${carrier.id}`, { method: "PATCH", body: JSON.stringify(body) })
        : await apiJson("/api/sales/carriers", { method: "POST", body: JSON.stringify(body) });
      setMessage(`${result.carrier.name} saved${Number.isFinite(result.carrier.lat) ? "" : " -- its town was not found on the map, give the position by hand"}.`);
      onSaved(result.carrier);
    } catch (saveError) {
      setError(saveError.message);
    } finally {
      setSaving(false);
    }
  }
  return (
    <div className="sm-cust-detail sm-carrier-form">
      <div className="sm-cust-head">
        <h3>{carrier ? carrier.name : "New carrier"}</h3>
        <button type="button" className="link-button" onClick={onClose}>✕</button>
      </div>
      <div className="sm-form-grid">
        <label>Name<input value={form.name} onChange={set("name")} /></label>
        <label>Country<select value={form.country} onChange={set("country")}><option value="PT">Portugal</option><option value="ES">Spain</option><option value="NL">Netherlands</option><option value="">other</option></select></label>
        <label>Head office (town)<input value={form.hq_town} onChange={set("hq_town")} placeholder="e.g. Caldas da Rainha" /></label>
        <label>District / province<input value={form.hq_region} onChange={set("hq_region")} /></label>
        <label>Position (lat, lon)<input value={form.position} onChange={set("position")} placeholder="empty = looked up from the town" /></label>
        <label>Other bases (towns, comma between)<input value={form.bases_text} onChange={set("bases_text")} placeholder="e.g. Madrid, Sevilla" /></label>
        <label>Contact person<input value={form.contact} onChange={set("contact")} /></label>
        <label>Phone<input value={form.phone} onChange={set("phone")} /></label>
        <label>Email<input value={form.email} onChange={set("email")} /></label>
        <label>Website<input value={form.website} onChange={set("website")} /></label>
        <label>Its Connect customer codes<input value={form.codes_text} onChange={set("codes_text")} placeholder="left out of the customer lists" /></label>
      </div>
      <div className="ik-filter-group">
        {(tags || []).map((tag) => (
          <label key={tag} className="sm-check"><input type="checkbox" checked={form.tags.includes(tag)} onChange={(event) => setForm({ ...form, tags: event.target.checked ? [...form.tags, tag] : form.tags.filter((entry) => entry !== tag) })} /> {CARRIER_TAG_LABEL[tag] || tag}</label>
        ))}
        <label className="sm-check"><input type="checkbox" checked={form.active} onChange={set("active")} /> Active (inactive = not guessed, not offered)</label>
      </div>
      <label className="sm-wide">What they do<textarea rows={2} value={form.description} onChange={set("description")} /></label>
      <label className="sm-wide">Notes (days they load, prices, cut-off …)<textarea rows={2} value={form.notes} onChange={set("notes")} /></label>
      <div className="row-actions">
        <button type="button" className="primary" onClick={save} disabled={saving || !form.name.trim()}>{saving ? "Saving…" : "Save carrier"}</button>
        <button type="button" onClick={onClose}>Cancel</button>
      </div>
    </div>
  );
}

// ---- Quote requests to the carriers -----------------------------------------------
// Per carrier the towns of our current customers (with a Connect code, not
// prospects / possible / former) that lie on its way home or are already
// linked to it, and a draft email asking for its transport prices to those
// towns -- in Portuguese, Spanish or English. Opened in the user's own mail
// program or copied; nothing is sent from here.
const QUOTE_LANGUAGES = { pt: "Português", es: "Español", en: "English" };
function titleTown(value) {
  return String(value || "").toLowerCase().replace(/(^|[\s(/-])(\p{L})/gu, (all, before, letter) => `${before}${letter.toUpperCase()}`).replace(/\s+/g, " ").trim();
}
function quoteTowns(entries, carrier) {
  const towns = new Map();
  for (const { row, links, guesses } of entries) {
    if (row.account_only || isLooseRow(row)) continue;
    const linked = links.some((link) => link.carrier_id === carrier.id);
    const onWay = guesses.slice(0, 3).some((guess) => guess.carrier.id === carrier.id);
    if (!linked && !onWay) continue;
    const town = titleTown(row.city) || row.place?.name || "?";
    const code = String(row.postcode || "").replace(/\s+/g, "").slice(0, row.country === "PT" ? 4 : 5);
    const key = `${row.country}|${PLAIN(town)}`;
    const entry = towns.get(key) || { town, code, region: row.place?.name || "", country: row.country, customers: 0, linked: 0 };
    entry.customers += 1;
    if (linked) entry.linked += 1;
    if (!entry.code && code) entry.code = code;
    towns.set(key, entry);
  }
  return [...towns.values()].sort((left, right) => left.country.localeCompare(right.country) || left.region.localeCompare(right.region) || left.town.localeCompare(right.town));
}
function quoteEmail({ language, carrier, towns, settings, user }) {
  const seller = settings?.seller_name || "Sjaak van der Vijver B.V.";
  const address = settings?.seller_address || "Jupiter 322, 2675 LW Honselersdijk, Netherlands";
  const signature = [user?.display_name || user?.name || user?.username || "", seller, [settings?.seller_phone, settings?.seller_email].filter(Boolean).join(" · ")].filter(Boolean).join("\n");
  const countries = [...new Set(towns.map((town) => town.country))];
  const lines = towns.map((town) => {
    const where = [town.code, town.region && PLAIN(town.region) !== PLAIN(town.town) ? town.region : ""].filter(Boolean).join(", ");
    const count = { pt: `${town.customers} cliente${town.customers === 1 ? "" : "s"}`, es: `${town.customers} cliente${town.customers === 1 ? "" : "s"}`, en: `${town.customers} customer${town.customers === 1 ? "" : "s"}` }[language];
    return `- ${town.town}${where ? ` (${where})` : ""} -- ${count}`;
  }).join("\n");
  if (language === "pt") {
    const land = countries.length > 1 ? "Portugal e Espanha" : countries[0] === "ES" ? "Espanha" : "Portugal";
    return {
      subject: `Pedido de cotação: transporte de flores e plantas Holanda -> ${land}`,
      body: `Bom dia,\n\nSomos a ${seller}, exportador de flores e plantas em ${address} (Westland, Holanda). Fornecemos floristas e centros de jardinagem em ${land} e procuramos transporte regular para os nossos clientes.\n\nGostaríamos de receber a vossa melhor cotação para o transporte desde Honselersdijk para as seguintes localidades, onde temos clientes:\n\n${lines}\n\nPor favor indiquem:\n- preço por carro CC (Danish trolley), por palete e por caixa;\n- dias de carga na Holanda, dias de entrega e tempo de trânsito;\n- hora limite de carga (cut-off);\n- se o transporte é em temperatura controlada;\n- taxas adicionais (combustível, portagens, entrega ao cliente, mínimo por entrega);\n- quantidade mínima por envio e condições de devolução dos carros CC vazios.\n\nObrigado desde já. Com os melhores cumprimentos,\n\n${signature}`,
    };
  }
  if (language === "es") {
    const land = countries.length > 1 ? "España y Portugal" : countries[0] === "PT" ? "Portugal" : "España";
    return {
      subject: `Solicitud de presupuesto: transporte de flores y plantas Holanda -> ${land}`,
      body: `Buenos días,\n\nSomos ${seller}, exportador de flores y plantas en ${address} (Westland, Holanda). Suministramos a floristerías y centros de jardinería en ${land} y buscamos transporte regular para nuestros clientes.\n\nNos gustaría recibir su mejor presupuesto para el transporte desde Honselersdijk a las siguientes localidades, donde tenemos clientes:\n\n${lines}\n\nPor favor, indíquennos:\n- precio por carro CC (Danish trolley), por palé y por caja;\n- días de carga en Holanda, días de entrega y tiempo de tránsito;\n- hora límite de carga (cut-off);\n- si el transporte es a temperatura controlada;\n- recargos (combustible, peajes, entrega al cliente, mínimo por entrega);\n- cantidad mínima por envío y condiciones para la devolución de los carros CC vacíos.\n\nMuchas gracias de antemano. Un cordial saludo,\n\n${signature}`,
    };
  }
  const land = countries.length > 1 ? "Portugal and Spain" : countries[0] === "ES" ? "Spain" : "Portugal";
  return {
    subject: `Quote request: transport of flowers and plants Holland -> ${land}`,
    body: `Good morning,\n\nWe are ${seller}, an exporter of flowers and plants at ${address} (Westland, Holland). We supply florists and garden centres in ${land} and are looking for regular transport to our customers.\n\nWe would like to receive your best quote for transport from Honselersdijk to the following towns, where we have customers:\n\n${lines}\n\nPlease let us know:\n- the price per CC trolley (Danish trolley), per pallet and per box;\n- loading days in Holland, delivery days and transit time;\n- the loading cut-off time;\n- whether the transport is temperature-controlled;\n- surcharges (fuel, tolls, delivery to the customer, minimum per delivery);\n- the minimum per shipment and how empty CC trolleys are returned.\n\nThank you in advance. Kind regards,\n\n${signature}`,
  };
}
function QuoteRequestCard({ carrier, towns, settings, user, setMessage }) {
  const [language, setLanguage] = useState(carrier.country === "PT" ? "pt" : carrier.country === "ES" ? "es" : "en");
  const [draft, setDraft] = useState(null);
  const generated = quoteEmail({ language, carrier, towns, settings, user });
  const mail = draft || generated;
  const mailto = `mailto:${encodeURIComponent(carrier.email || "")}?subject=${encodeURIComponent(mail.subject)}&body=${encodeURIComponent(mail.body)}`;
  return (
    <div className="sm-cust-detail sm-quote">
      <div className="sm-cust-head">
        <div>
          <h4>{carrier.name} <span className="muted small">{carrier.hq_town}, {carrier.country} · {towns.length} town{towns.length === 1 ? "" : "s"} · {towns.reduce((sum, town) => sum + town.customers, 0)} customers</span></h4>
          <div className="small">{carrier.email ? <>To: <a href={`mailto:${carrier.email}`}>{carrier.email}</a></> : <span className="sm-warn">No email yet -- add it with "edit" (or use the contact form on their website)</span>}{carrier.phone ? ` · ${carrier.phone}` : ""}{carrier.website ? <> · <a href={/^https?:/i.test(carrier.website) ? carrier.website : `https://${carrier.website}`} target="_blank" rel="noreferrer">website</a></> : null}</div>
        </div>
        <select value={language} onChange={(event) => { setLanguage(event.target.value); setDraft(null); }} aria-label="Language">
          {Object.entries(QUOTE_LANGUAGES).map(([key, label]) => <option key={key} value={key}>{label}</option>)}
        </select>
      </div>
      <input value={mail.subject} onChange={(event) => setDraft({ ...mail, subject: event.target.value })} aria-label="Subject" />
      <textarea rows={14} value={mail.body} onChange={(event) => setDraft({ ...mail, body: event.target.value })} aria-label="Email text" />
      <div className="row-actions">
        <a className="button-link primary" href={mailto}>Open in email</a>
        <button type="button" onClick={() => navigator.clipboard?.writeText(`${mail.subject}\n\n${mail.body}`).then(() => setMessage(`Quote request for ${carrier.name} copied.`))}>Copy</button>
        {draft && <button type="button" className="link-button" onClick={() => setDraft(null)}>Back to the generated text</button>}
      </div>
    </div>
  );
}
function QuoteRequests({ entries, carriers, settings, user, setMessage, onClose }) {
  const [onlyWithEmail, setOnlyWithEmail] = useState(false);
  const list = carriers.filter((carrier) => carrier.active).map((carrier) => ({ carrier, towns: quoteTowns(entries, carrier) }))
    .filter((item) => item.towns.length && (!onlyWithEmail || item.carrier.email))
    .sort((left, right) => right.towns.length - left.towns.length || left.carrier.name.localeCompare(right.carrier.name));
  return (
    <div className="sm-quotes">
      <div className="sm-cust-head">
        <div>
          <h3>Quote requests</h3>
          <p className="muted small">Per carrier the towns of our current customers that lie on its way home (top-3 guess) or are linked to it. Check the text, then "Open in email" (your own mail program) or Copy -- nothing is sent from here.</p>
        </div>
        <button type="button" className="link-button" onClick={onClose}>✕</button>
      </div>
      <label className="sm-check"><input type="checkbox" checked={onlyWithEmail} onChange={(event) => setOnlyWithEmail(event.target.checked)} /> Only carriers with an email</label>
      {!list.length && <p className="muted">No carrier passes our customers' towns (or the customers have no position yet).</p>}
      {list.map(({ carrier, towns }) => <QuoteRequestCard key={carrier.id} carrier={carrier} towns={towns} settings={settings} user={user} setMessage={setMessage} />)}
    </div>
  );
}

function CarriersTab({ apiJson, setError, setMessage, meta, currentUser }) {
  const [carrierData, setCarrierData] = useState(() => salesCached(CARRIERS_URL));
  const [customerData, setCustomerData] = useState(() => salesCached(CUSTOMERS_URL));
  const [country, setCountry] = useState("");
  const [search, setSearch] = useState("");
  const [openId, setOpenId] = useState(0);
  const [editing, setEditing] = useState(null);
  const [showInactive, setShowInactive] = useState(false);
  const [customerFilter, setCustomerFilter] = useState("open");
  const [area, setArea] = useState("");
  const [openCustomer, setOpenCustomer] = useState("");
  const [busy, setBusy] = useState(false);
  const [filePicks, setFilePicks] = useState({});
  const [quotes, setQuotes] = useState(false);
  const loadCarriers = useCallback((force = true) => cachedSalesJson(apiJson, CARRIERS_URL, { force }).then(setCarrierData).catch((loadError) => setError(loadError.message)), [apiJson, setError]);
  const loadCustomers = useCallback((force = true) => cachedSalesJson(apiJson, CUSTOMERS_URL, { force }).then(setCustomerData).catch((loadError) => setError(loadError.message)), [apiJson, setError]);
  useEffect(() => { loadCarriers(false); loadCustomers(false); }, [loadCarriers, loadCustomers]);

  const carriers = carrierData?.carriers || [];
  const linksByKey = linksByKeyOf(carrierData?.links || []);
  const allRows = groupCustomers((customerData?.customers || []).filter((customer) => !customer.is_retour), true)
    .filter((row) => !isLooseRow(row) && !(row.account_only && row.members.every((member) => member.sales?.status === "lost")));
  const served = servedOf(allRows, linksByKey);
  const rows = allRows.filter((row) => !country || row.country === country).map((row) => {
    const links = carrierLinksOf(row, linksByKey);
    return { row, links, guesses: predictCarriers(row, carriers, served).filter((guess) => !links.some((link) => link.carrier_id === guess.carrier.id)) };
  });
  const words = search.toLowerCase().split(/\s+/).filter(Boolean);
  const openCarrier = carriers.find((carrier) => carrier.id === openId) || null;
  const carrierList = carriers
    .filter((carrier) => showInactive || carrier.active)
    .filter((carrier) => !country || carrier.country === country || isForeignCarrier(carrier))
    .filter((carrier) => words.every((word) => `${carrier.name} ${carrier.hq_town} ${carrier.hq_region} ${carrier.tags.join(" ")} ${carrier.description}`.toLowerCase().includes(word)));
  const stats = new Map(carriers.map((carrier) => [carrier.id, { linked: 0, first: 0 }]));
  for (const entry of rows) {
    for (const link of entry.links) if (stats.has(link.carrier_id)) stats.get(link.carrier_id).linked += 1;
    if (!entry.links.length && entry.guesses[0]) stats.get(entry.guesses[0].carrier.id).first += 1;
  }
  const customerRows = rows
    .filter((entry) => (customerFilter === "open" ? !entry.links.length : customerFilter === "linked" ? entry.links.length > 0 : true))
    .filter((entry) => !openCarrier || entry.links.some((link) => link.carrier_id === openCarrier.id) || entry.guesses.slice(0, 3).some((guess) => guess.carrier.id === openCarrier.id))
    .filter((entry) => !area || entry.row.place?.key === area)
    .filter((entry) => !words.length || openCarrier || words.every((word) => `${entry.row.name} ${entry.row.codes.join(" ")} ${entry.row.city} ${entry.row.place?.name || ""}`.toLowerCase().includes(word)))
    .sort((left, right) => right.row.value - left.row.value || left.row.name.localeCompare(right.row.name));
  const areaMap = areasOf(rows.map((entry) => entry.row));
  const depots = carriers.filter((carrier) => carrier.active || carrier.id === openId).flatMap((carrier) => carrierBases(carrier).map((base, index) => ({
    key: `${carrier.id}-${index}`, id: carrier.id, lat: base.lat, lon: base.lon, on: carrier.id === openId, dim: Boolean(openId) && carrier.id !== openId,
    title: `${carrier.name} · ${base.town}${index ? " (base)" : " (head office)"}`,
  })));
  const lines = openCarrier && !isForeignCarrier(openCarrier) ? carrierBases(openCarrier).map((base, index) => {
    const entry = entryFor(base);
    return { key: `r${index}`, points: [[entry.lat, entry.lon], [base.lat, base.lon]] };
  }) : [];
  const run = async (work) => {
    setBusy(true);
    try { await work(); await loadCarriers(); } catch (saveError) { setError(saveError.message); } finally { setBusy(false); }
  };
  const openRow = rows.find((entry) => entry.row.key === openCustomer)?.row || null;
  // Transport companies that are in Connect as customers (left out of the lists).
  const carrierCustomers = (customerData?.carrier_customers || []).filter((entry) => !country || entry.country === country);
  const setCodes = (carrier, codes) => apiJson(`/api/sales/carriers/${carrier.id}`, { method: "PATCH", body: JSON.stringify({ connect_codes: codes }) });
  const runBoth = async (work) => {
    setBusy(true);
    try { await work(); await Promise.all([loadCarriers(), loadCustomers()]); } catch (saveError) { setError(saveError.message); } finally { setBusy(false); }
  };
  return (
    <div className="sm-tab">
      <div className="ik-filter-group">
        {["", "PT", "ES"].map((key) => (
          <button key={key || "all"} type="button" className={`ik-chip${country === key ? " on" : ""}`} onClick={() => { setCountry(key); setArea(""); }}>{key ? COUNTRY_LABEL[key] : "PT + ES"}</button>
        ))}
        <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search carrier, town, customer…" />
        <label className="sm-check"><input type="checkbox" checked={showInactive} onChange={(event) => setShowInactive(event.target.checked)} /> Show inactive</label>
        <button type="button" onClick={() => { setEditing({}); setOpenId(0); }}>Add carrier</button>
        <button type="button" className="primary" onClick={() => setQuotes(!quotes)} disabled={!customerData}>Quote requests</button>
      </div>
      {quotes && <QuoteRequests entries={rows} carriers={carriers} settings={meta?.settings} user={currentUser} setMessage={setMessage} onClose={() => setQuotes(false)} />}
      <p className="muted small">
        A carrier loads in Holland and drives home to its base; it is fair to assume it delivers the customers on that way. The guess = the detour from the border
        (Irun / La Jonquera) via the customer to its base, in straight-line km; a carrier that already delivers customers within {CARRIER_NEARBY_KM} km comes first, flower / plant specialists get a small head start.
      </p>
      {carriers.length > 0 && (
        <IberiaCustomerMap areas={[...areaMap.values()]} selected={area} onSelect={setArea} frame={country || "all"} depots={depots} lines={lines}
          onDepot={(carrierId) => { setOpenId(openId === carrierId ? 0 : carrierId); setEditing(null); }}
          hint="Click a bubble to filter the customers, a diamond to pick that carrier." />
      )}
      {editing && <CarrierEditor key={editing.id || `new${editing.connect_codes?.[0] || ""}`} carrier={editing.id ? editing : null} prefill={editing.id ? null : editing} tags={carrierData?.tags} apiJson={apiJson} setError={setError} setMessage={setMessage}
        onSaved={(saved) => { setEditing(null); setOpenId(saved.id); loadCarriers(); loadCustomers(); }} onClose={() => setEditing(null)} />}
      <div className="table-scroll">
        <table className="data-table">
          <thead>
            <tr><th>Carrier</th><th>Base</th><th>Kind</th><th className="num">Customers</th><th className="num">First guess for</th><th>Contact</th><th /></tr>
          </thead>
          <tbody>
            {carrierList.map((carrier) => (
              <tr key={carrier.id} className={`clickable-row${openId === carrier.id ? " selected-row" : ""}${carrier.active ? "" : " muted"}`} onClick={() => setOpenId(openId === carrier.id ? 0 : carrier.id)}>
                <td><strong>{carrier.name}</strong>{!carrier.active && " (inactive)"}<div className="muted small">{carrier.description}</div></td>
                <td>{carrier.hq_town}<div className="muted small">{[carrier.hq_region, carrier.country].filter(Boolean).join(", ")}{carrier.bases.length ? ` · also ${carrier.bases.map((base) => base.town).join(", ")}` : ""}{Number.isFinite(carrier.lat) ? "" : " · not on the map"}{carrier.connect_codes.length ? ` · Connect ${carrier.connect_codes.join(", ")}` : ""}</div></td>
                <td className="small">{carrier.tags.map((tag) => CARRIER_TAG_LABEL[tag] || tag).join(", ")}</td>
                <td className="num">{stats.get(carrier.id)?.linked || ""}</td>
                <td className="num">{stats.get(carrier.id)?.first || ""}</td>
                <td className="small"><CarrierContact carrier={carrier} /></td>
                <td><button type="button" className="link-button" onClick={(event) => { event.stopPropagation(); setEditing(carrier); }}>edit</button></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {carrierCustomers.length > 0 && (
        <>
          <h3>Transport companies in Connect <span className="muted small">left out of Customers, Visits and the Dashboard</span></h3>
          <div className="table-scroll">
            <table className="data-table compact">
              <thead><tr><th>Connect customer</th><th>Place</th><th>Carrier</th><th /></tr></thead>
              <tbody>
                {carrierCustomers.map((entry) => {
                  const carrier = carriers.find((item) => item.id === entry.carrier_id) || null;
                  const pick = filePicks[entry.code] ?? (entry.carrier_id || "");
                  return (
                    <tr key={entry.code}>
                      <td><strong>{entry.name}</strong><div className="muted small">{entry.code} · {COUNTRY_LABEL[entry.country] || entry.country}{entry.how === "name" ? " · by its name" : ""}</div></td>
                      <td>{entry.city} {entry.postcode}</td>
                      <td>
                        {entry.how === "filed" && carrier ? <strong>{carrier.name}</strong> : (
                          <select value={pick} onChange={(event) => setFilePicks({ ...filePicks, [entry.code]: event.target.value ? Number(event.target.value) : "" })} aria-label="Carrier">
                            <option value="">Which carrier?</option>
                            {carriers.map((item) => <option key={item.id} value={item.id}>{item.name} ({item.hq_town})</option>)}
                          </select>
                        )}
                      </td>
                      <td className="row-actions">
                        {entry.how === "filed" && carrier ? (
                          <button type="button" className="link-button" disabled={busy} onClick={() => runBoth(() => setCodes(carrier, carrier.connect_codes.filter((code) => code !== entry.code)))}>take off</button>
                        ) : (
                          <>
                            <button type="button" disabled={busy || !pick} onClick={() => runBoth(() => { const target = carriers.find((item) => item.id === pick); return setCodes(target, [...target.connect_codes, entry.code]); })}>File under it</button>
                            <button type="button" disabled={busy} onClick={() => { setOpenId(0); setEditing({ name: entry.name, country: ["PT", "ES"].includes(entry.country) ? entry.country : "PT", hq_town: entry.city, phone: entry.phone || "", connect_codes: [entry.code], tags: [], bases: [], active: true }); }}>New carrier</button>
                            <button type="button" className="link-button" disabled={busy} onClick={() => runBoth(() => apiJson("/api/sales/carriers/not-carrier", { method: "POST", body: JSON.stringify({ code: entry.code }) }))}>not a transport company</button>
                          </>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </>
      )}

      <h3>Customers and their carrier</h3>
      <div className="ik-filter-group">
        {[["open", `Without a carrier (${rows.filter((entry) => !entry.links.length).length})`], ["linked", `With a carrier (${rows.filter((entry) => entry.links.length).length})`], ["all", "All"]].map(([key, label]) => (
          <button key={key} type="button" className={`ik-chip${customerFilter === key ? " on" : ""}`} onClick={() => setCustomerFilter(key)}>{label}</button>
        ))}
        {openCarrier && <span className="notice">Only {openCarrier.name}: its customers and where it is a top-3 guess. <button type="button" className="link-button" onClick={() => setOpenId(0)}>Show all</button></span>}
        {area && <span className="notice">{areaMap.get(area)?.name || area} only. <button type="button" className="link-button" onClick={() => setArea("")}>Show all</button></span>}
      </div>
      {!customerData && <p className="muted">Loading customers…</p>}
      {openRow && (
        <div className="sm-cust-detail">
          <div className="sm-cust-head">
            <h3>{openRow.name} <span className="muted small">{openRow.city} · {openRow.place?.name || ""}</span></h3>
            <button type="button" className="link-button" onClick={() => setOpenCustomer("")}>✕</button>
          </div>
          <CustomerCarriers row={openRow} carrierData={carrierData} allRows={allRows} apiJson={apiJson} setError={setError} onChanged={loadCarriers} />
        </div>
      )}
      <div className="table-scroll">
        <table className="data-table">
          <thead><tr><th>Customer</th><th>Place</th><th className="num">Purchase €</th><th>Carrier</th><th>Likely carrier (click to link)</th></tr></thead>
          <tbody>
            {customerRows.map(({ row, links, guesses }) => (
              <tr key={row.key} className={openCustomer === row.key ? "selected-row" : ""}>
                <td><button type="button" className="link-button" onClick={() => setOpenCustomer(openCustomer === row.key ? "" : row.key)}><strong>{row.name}</strong></button>
                  <div className="muted small" title={row.codes.join(" · ")}>{codesLabel(row.codes, STATUS_LABEL[row.status] || row.status)}</div></td>
                <td>{row.city}<div className="muted small">{row.place ? `${row.place.name}, ${row.country}` : row.country}{row.point?.approx ? " ≈" : ""}</div></td>
                <td className="num">{row.value ? euro(row.value) : "—"}</td>
                <td className="small">
                  {links.map((link) => {
                    const carrier = carriers.find((entry) => entry.id === link.carrier_id);
                    return carrier ? <div key={link.carrier_id}><strong>{carrier.name}</strong>{link.role === "backup" ? " (backup)" : ""} <CarrierContact carrier={carrier} /></div> : null;
                  })}
                </td>
                <td>
                  <div className="sm-guesses">
                    {guesses.slice(0, 3).map((guess) => {
                      const label = guessLabel(guess);
                      return (
                        <button type="button" key={guess.carrier.id} className={`sm-guess ${label.tone}`} title={`${guessTitle(guess)} -- click to link`} disabled={busy}
                          onClick={() => run(() => saveCarrierLink(apiJson, row, guess.carrier.id, links.some((link) => link.role === "main") ? "backup" : "main"))}>
                          + {guess.carrier.name} <span>{label.text}</span>
                        </button>
                      );
                    })}
                    {!row.point && <span className="muted small">no position</span>}
                    {row.point && !guesses.length && <span className="muted small">no carrier on its way</span>}
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---- Accounts ------------------------------------------------------------------
function AccountsTab({ apiJson, accounts, reloadAccounts, setError, setMessage, meta }) {
  const [search, setSearch] = useState("");
  // Possible customers (OpenStreetMap) can be hundreds: hidden unless asked.
  const [status, setStatus] = useState("!lead");
  const [openId, setOpenId] = useState(0);
  const [detail, setDetail] = useState(null);
  const [adding, setAdding] = useState(false);
  const [draft, setDraft] = useState({ name: "", city: "", postcode: "", phone: "", email: "", contact_name: "" });
  useEffect(() => {
    if (!openId) { setDetail(null); return; }
    apiJson(`/api/sales/accounts/${openId}`).then(setDetail).catch((loadError) => setError(loadError.message));
  }, [openId, apiJson, setError]);
  const words = search.toLowerCase().split(/\s+/).filter(Boolean);
  const list = accounts.accounts
    .filter((account) => !status || (status === "!lead" ? account.status !== "lead" : account.status === status))
    .filter((account) => words.every((word) => `${account.name} ${account.city} ${account.connect_code} ${account.district}`.toLowerCase().includes(word)));
  async function add(event) {
    event.preventDefault();
    try {
      await apiJson("/api/sales/accounts", { method: "POST", body: JSON.stringify({ ...draft, status: "prospect", district: ptDistrictForPostcode(draft.postcode) }) });
      setAdding(false);
      setDraft({ name: "", city: "", postcode: "", phone: "", email: "", contact_name: "" });
      setMessage("Prospect added.");
      reloadAccounts();
    } catch (saveError) {
      setError(saveError.message);
    }
  }
  async function saveAccount(patch) {
    try {
      await apiJson(`/api/sales/accounts/${openId}`, { method: "PATCH", body: JSON.stringify(patch) });
      setMessage("Account saved.");
      reloadAccounts();
      setDetail(await apiJson(`/api/sales/accounts/${openId}`));
    } catch (saveError) {
      setError(saveError.message);
    }
  }
  return (
    <div className="sm-tab">
      <div className="ik-filter-group">
        <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search name, city, code, district…" />
        <select value={status} onChange={(event) => setStatus(event.target.value)} aria-label="Status">
          <option value="!lead">All but possible customers</option>
          <option value="">All</option>
          {(meta.statuses?.account || []).map((entry) => <option key={entry} value={entry}>{entry === "lead" ? "possible customer" : entry}</option>)}
        </select>
        <button type="button" onClick={() => setAdding(!adding)}>+ Prospect</button>
        <span className="muted">{accounts.accounts.length} accounts · {accounts.connect_customers.length} PT / ES Connect customers not used yet (they get an account when you plan a visit)</span>
      </div>
      {adding && (
        <form className="sm-plan" onSubmit={add}>
          <input value={draft.name} onChange={(event) => setDraft({ ...draft, name: event.target.value })} placeholder="Shop name" required />
          <input value={draft.city} onChange={(event) => setDraft({ ...draft, city: event.target.value })} placeholder="City" />
          <input value={draft.postcode} onChange={(event) => setDraft({ ...draft, postcode: event.target.value })} placeholder="0000-000" />
          <input value={draft.contact_name} onChange={(event) => setDraft({ ...draft, contact_name: event.target.value })} placeholder="Contact" />
          <input value={draft.phone} onChange={(event) => setDraft({ ...draft, phone: event.target.value })} placeholder="Phone" />
          <input value={draft.email} onChange={(event) => setDraft({ ...draft, email: event.target.value })} placeholder="Email" />
          <button type="submit" className="primary">Add</button>
        </form>
      )}
      <table className="data-table">
        <thead><tr><th>Name</th><th>Status</th><th>City</th><th>District</th><th>Connect</th><th>Last visit</th><th>Next visit</th><th>Open follow-ups</th></tr></thead>
        <tbody>
          {list.map((account) => (
            <tr key={account.id} className={`clickable-row${openId === account.id ? " selected-row" : ""}`} onClick={() => setOpenId(openId === account.id ? 0 : account.id)}>
              <td><strong>{account.name}</strong></td>
              <td><span className={`sm-status ${account.status}`}>{account.status}</span></td>
              <td>{account.city}</td>
              <td>{account.district}</td>
              <td>{account.connect_code}</td>
              <td>{account.last_visit ? niceDay(account.last_visit) : ""}</td>
              <td>{account.next_visit ? niceDay(account.next_visit) : ""}</td>
              <td>{account.open_followups || ""}</td>
            </tr>
          ))}
        </tbody>
      </table>
      {detail?.account && <AccountDetail key={detail.account.id} detail={detail} meta={meta} onSave={saveAccount} onClose={() => setOpenId(0)} />}
    </div>
  );
}

function AccountDetail({ detail, meta, onSave, onClose }) {
  const [draft, setDraft] = useState(detail.account);
  const set = (key, value) => setDraft((current) => ({ ...current, ...{ [key]: value }, ...(key === "postcode" && ptDistrictForPostcode(value) && (!current.district || current.district === ptDistrictForPostcode(current.postcode)) ? { district: ptDistrictForPostcode(value) } : {}) }));
  const input = (key, label, props = {}) => <label className={props.wide ? "sm-wide" : undefined}><span>{label}</span><input value={draft[key] || ""} onChange={(event) => set(key, event.target.value)} /></label>;
  return (
    <div className="sm-editor">
      <div className="sm-editor-head"><strong>{detail.account.name}</strong><button type="button" className="link-button" onClick={onClose}>✕</button></div>
      <div className="form-grid">
        {input("name", "Name")}
        <label><span>Status</span>
          <select value={draft.status} onChange={(event) => set("status", event.target.value)}>
            {(meta.statuses?.account || []).map((entry) => <option key={entry} value={entry}>{entry}</option>)}
          </select>
        </label>
        {input("connect_code", "Connect code")}
        {input("nif", "NIF")}
        {input("address", "Address", { wide: true })}
        {input("postcode", "Postcode")}
        {input("city", "City")}
        <label><span>District</span>
          <select value={draft.district || ""} onChange={(event) => set("district", event.target.value)}>
            <option value="">--</option>
            {PT_DISTRICTS.map((district) => <option key={district} value={district}>{district}</option>)}
          </select>
        </label>
        {input("contact_name", "Contact")}
        {input("contact_position", "Position")}
        {input("phone", "Phone")}
        {input("mobile", "Mobile")}
        {input("email", "Email")}
        {input("website", "Website")}
        <label><span>Salesman</span>
          <select value={draft.salesman || ""} onChange={(event) => set("salesman", event.target.value)}>
            <option value="">--</option>
            {meta.users.map((user) => <option key={user} value={user}>{user}</option>)}
          </select>
        </label>
        <label className="sm-wide"><span>Notes</span><textarea rows={3} value={draft.notes || ""} onChange={(event) => set("notes", event.target.value)} /></label>
      </div>
      <div className="row-actions"><button type="button" className="primary" onClick={() => onSave(draft)}>Save account</button></div>
      <div className="sm-history">
        <div>
          <strong>Visits</strong>
          {detail.visits.map((visit) => (
            <div key={visit.id} className="sm-history-row">
              <span>{niceDay(visit.planned_date)} {visit.planned_time}</span> <span className={`sm-status ${visit.status}`}>{visit.status}</span> {visit.salesman}
              {visit.outcome ? <strong> · {visit.outcome}</strong> : null}
              {visit.report ? <div className="muted">{visit.report}</div> : null}
            </div>
          ))}
          {!detail.visits.length && <div className="muted">None yet.</div>}
        </div>
        <div>
          <strong>Follow-ups</strong>
          {detail.followups.map((row) => <div key={row.id} className={`sm-history-row${row.done ? " muted" : ""}`}>{row.done ? "✓ " : ""}{row.due_date ? niceDay(row.due_date) : "--"} · {row.text} <span className="muted">{row.assigned_to}</span></div>)}
          {!detail.followups.length && <div className="muted">None yet.</div>}
          <strong>Intake forms</strong>
          {detail.intakes.map((row) => <div key={row.id} className="sm-history-row">#{row.id} <span className={`sm-status ${row.status}`}>{row.status}</span> {niceDay(row.created_at)}</div>)}
          {!detail.intakes.length && <div className="muted">None yet.</div>}
        </div>
      </div>
    </div>
  );
}

// ---- Settings ------------------------------------------------------------------
function SettingsTab({ apiJson, meta, setError, setMessage, onSaved }) {
  const [draft, setDraft] = useState(meta.settings || {});
  useEffect(() => { setDraft(meta.settings || {}); }, [meta.settings]);
  async function save() {
    try {
      await apiJson("/api/sales/settings", { method: "PUT", body: JSON.stringify(draft) });
      setMessage("Settings saved.");
      onSaved();
    } catch (saveError) {
      setError(saveError.message);
    }
  }
  const input = (key, label, placeholder = "") => <label><span>{label}</span><input value={draft[key] || ""} onChange={(event) => setDraft({ ...draft, [key]: event.target.value })} placeholder={placeholder} /></label>;
  return (
    <div className="sm-tab">
      <div className="notice">What the shop sees on top of the intake form, and who hears when a shop sends one. The logo is the same file as on the UKdocs invoices (in the app's public folder).</div>
      <div className="form-grid">
        {input("seller_name", "Seller (company)")}
        {input("seller_address", "Address")}
        {input("seller_phone", "Phone")}
        {input("seller_email", "Email")}
        {input("seller_vat", "VAT number")}
        {input("logo", "Logo", "/logosjaak.png")}
        {input("terms_url", "Link to the general terms", "https://…")}
        {input("control_emails", "Financial control: gets every signed form to process (emails, comma separated)", "support@…")}
        {input("notify_emails", "Also notify when a form is signed (emails, comma separated)")}
        {input("webshop_url", "Our webshop (link for the Dashboard button)", "https://…")}
        {input("webshop_login", "Webshop demo login")}
        <label><span>Webshop demo password</span><input type="password" autoComplete="new-password" value={draft.webshop_password || ""} onChange={(event) => setDraft({ ...draft, webshop_password: event.target.value })} /></label>
        <label className="sm-wide"><span>Bank details shown for a bank transfer</span><textarea rows={3} value={draft.bank_text || ""} onChange={(event) => setDraft({ ...draft, bank_text: event.target.value })} placeholder={"IBAN …\nBIC …"} /></label>
      </div>
      <div className="row-actions"><button type="button" className="primary" onClick={save}>Save settings</button></div>
    </div>
  );
}
