// Sales manager (Portugal first) -- phase 1: shop visits with reports and
// follow-ups, new-account intake forms (filled in here during a visit, or by
// the shop through a one-time link: PublicIntakePage, /intake/<token>), a
// light accounts list and the settings. Server: server/sales.js.
import React, { useCallback, useEffect, useRef, useState } from "react";
import { PT_DISTRICTS, ptDistrictForPostcode, validIban, validPtNif } from "./pt-districts.js";

const TABS = [
  ["visits", "Visits"],
  ["followups", "Follow-ups"],
  ["intakes", "New accounts"],
  ["accounts", "Accounts"],
  ["settings", "Settings"],
];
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
// Customer picker: accounts + PT Connect customers without an account yet.

function CustomerPicker({ accounts, connectCustomers, value, onChange }) {
  const [search, setSearch] = useState("");
  const words = search.toLowerCase().split(/\s+/).filter(Boolean);
  const matches = (textValue) => words.every((word) => textValue.toLowerCase().includes(word));
  const options = [
    ...accounts.map((account) => ({ key: `a:${account.id}`, label: `${account.name}${account.city ? ` · ${account.city}` : ""}${account.connect_code ? ` (${account.connect_code})` : ` -- ${account.status}`}` })),
    ...connectCustomers.map((customer) => ({ key: `c:${customer.code}`, label: `${customer.name || customer.code}${customer.city ? ` · ${customer.city}` : ""} (${customer.code})` })),
  ].filter((option) => !words.length || matches(option.label)).slice(0, 300);
  return (
    <span className="sm-picker">
      <input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search customer…" />
      <select value={value} onChange={(event) => onChange(event.target.value)} size={Math.min(6, Math.max(2, options.length))}>
        {options.map((option) => <option key={option.key} value={option.key}>{option.label}</option>)}
      </select>
    </span>
  );
}
function pickedToBody(picked) {
  if (picked.startsWith("a:")) return { account_id: Number(picked.slice(2)) };
  if (picked.startsWith("c:")) return { connect_code: picked.slice(2) };
  return {};
}

// ---------------------------------------------------------------------------
// The page

export default function SalesManagerPage({ apiJson, currentUser }) {
  const [tab, setTab] = useState(() => {
    try { const kept = window.localStorage.getItem("sales-tab"); return TABS.some(([key]) => key === kept) ? kept : "visits"; } catch { return "visits"; }
  });
  const chooseTab = (next) => {
    setTab(next);
    try { window.localStorage.setItem("sales-tab", next); } catch { /* not kept */ }
  };
  const [meta, setMeta] = useState({ settings: null, users: [] });
  const [accounts, setAccounts] = useState({ accounts: [], connect_customers: [] });
  const [error, setError] = useState("");
  const [message, setMessage] = useState("");
  const loadMeta = useCallback(() => apiJson("/api/sales/settings").then(setMeta).catch((loadError) => setError(loadError.message)), [apiJson]);
  const loadAccounts = useCallback(() => apiJson("/api/sales/accounts").then(setAccounts).catch((loadError) => setError(loadError.message)), [apiJson]);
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
      {tab === "visits" && <VisitsTab {...shared} />}
      {tab === "followups" && <FollowupsTab {...shared} />}
      {tab === "intakes" && <IntakesTab {...shared} />}
      {tab === "accounts" && <AccountsTab {...shared} />}
      {tab === "settings" && <SettingsTab {...shared} onSaved={loadMeta} />}
    </section>
  );
}

// ---- Visits -----------------------------------------------------------------
function VisitsTab({ apiJson, currentUser, meta, accounts, reloadAccounts, setError, setMessage }) {
  const [week, setWeek] = useState(() => mondayOf(localIso()));
  const [salesman, setSalesman] = useState("");
  const [visits, setVisits] = useState([]);
  const [openId, setOpenId] = useState(0);
  const [plan, setPlan] = useState({ picked: "", planned_date: localIso(), planned_time: "", salesman: currentUser?.username || "", purpose: "" });
  const load = useCallback(() => {
    const params = new URLSearchParams({ from: week, to: addDays(week, 6) });
    if (salesman) params.set("salesman", salesman);
    return apiJson(`/api/sales/visits?${params}`).then((payload) => setVisits(payload.visits || [])).catch((loadError) => setError(loadError.message));
  }, [apiJson, week, salesman, setError]);
  useEffect(() => { load(); }, [load]);
  async function planVisit(event) {
    event.preventDefault();
    try {
      await apiJson("/api/sales/visits", { method: "POST", body: JSON.stringify({ ...pickedToBody(plan.picked), planned_date: plan.planned_date, planned_time: plan.planned_time, salesman: plan.salesman, purpose: plan.purpose }) });
      setMessage("Visit planned.");
      setPlan((current) => ({ ...current, picked: "", purpose: "" }));
      await Promise.all([load(), reloadAccounts()]);
    } catch (saveError) {
      setError(saveError.message);
    }
  }
  const days = Array.from({ length: 7 }, (_, index) => addDays(week, index));
  const today = localIso();
  return (
    <div className="sm-tab">
      <form className="sm-plan" onSubmit={planVisit}>
        <strong>Plan a visit</strong>
        <CustomerPicker accounts={accounts.accounts} connectCustomers={accounts.connect_customers} value={plan.picked} onChange={(picked) => setPlan({ ...plan, picked })} />
        <input type="date" value={plan.planned_date} onChange={(event) => setPlan({ ...plan, planned_date: event.target.value })} aria-label="Date" />
        <input type="time" value={plan.planned_time} onChange={(event) => setPlan({ ...plan, planned_time: event.target.value })} aria-label="Time" />
        <select value={plan.salesman} onChange={(event) => setPlan({ ...plan, salesman: event.target.value })} aria-label="Salesman">
          {meta.users.map((user) => <option key={user} value={user}>{user}</option>)}
        </select>
        <input value={plan.purpose} onChange={(event) => setPlan({ ...plan, purpose: event.target.value })} placeholder="Purpose (new account, show offer…)" />
        <button type="submit" className="primary" disabled={!plan.picked || !plan.planned_date}>Plan</button>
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
      setMessage(submit ? "Intake signed and submitted -- approve it to make the account." : "Intake saved as draft.");
      load();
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
      setMessage(action === "approve" ? "Approved -- the account is in Accounts." : "Rejected.");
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
            {open.status === "submitted" && <button type="button" className="primary" onClick={() => review("approve")}>✓ Approve (make the account)</button>}
            {open.status === "submitted" && <button type="button" onClick={() => review("reject")}>Reject</button>}
            {open.status === "approved" && <span className="muted">Approved by {open.approved_by} {niceDay(open.approved_at)}</span>}
            {open.status === "rejected" && <span className="muted">Rejected by {open.approved_by}{open.review_note ? `: ${open.review_note}` : ""}</span>}
          </div>
        </div>
      )}
    </div>
  );
}

// ---- Accounts ------------------------------------------------------------------
function AccountsTab({ apiJson, accounts, reloadAccounts, setError, setMessage, meta }) {
  const [search, setSearch] = useState("");
  const [status, setStatus] = useState("");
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
    .filter((account) => !status || account.status === status)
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
          <option value="">All</option>
          {(meta.statuses?.account || []).map((entry) => <option key={entry} value={entry}>{entry}</option>)}
        </select>
        <button type="button" onClick={() => setAdding(!adding)}>+ Prospect</button>
        <span className="muted">{accounts.accounts.length} accounts · {accounts.connect_customers.length} PT Connect customers not used yet (they get an account when you plan a visit)</span>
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
        {input("notify_emails", "Notify when a shop submits (emails, comma separated)")}
        <label className="sm-wide"><span>Bank details shown for a bank transfer</span><textarea rows={3} value={draft.bank_text || ""} onChange={(event) => setDraft({ ...draft, bank_text: event.target.value })} placeholder={"IBAN …\nBIC …"} /></label>
      </div>
      <div className="row-actions"><button type="button" className="primary" onClick={save}>Save settings</button></div>
    </div>
  );
}
