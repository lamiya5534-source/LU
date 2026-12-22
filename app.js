import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import {
  getAuth, onAuthStateChanged, GoogleAuthProvider, signInWithPopup, signInWithRedirect,
  getRedirectResult, sendSignInLinkToEmail, isSignInWithEmailLink, signInWithEmailLink, signOut
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager, doc, collection,
  onSnapshot, getDoc, setDoc, updateDoc, deleteField, writeBatch, FieldPath, getDocs
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";
import { firebaseConfig, ALLOWED_DOMAINS } from "./firebase-config.js";

/* =====================================================================
   Helpers
   ===================================================================== */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const nf0 = new Intl.NumberFormat("ru-RU", { maximumFractionDigits: 0 });
const nf2 = new Intl.NumberFormat("ru-RU", { maximumFractionDigits: 2 });
const fmt = (n) => nf0.format(Math.round(Number(n) || 0)) + " ₽";
const fmtN = (n) => (Math.round(Number(n) || 0) === 0 ? "–" : nf0.format(Math.round(n)));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const pad = (n) => String(n).padStart(2, "0");
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const mkOf = (d) => d.slice(0, 7);
const MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"];
const MONTHS_S = ["Янв", "Фев", "Мар", "Апр", "Май", "Июн", "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек"];
const monthLabel = (mk) => `${MONTHS[Number(mk.slice(5, 7)) - 1]} ${mk.slice(0, 4)}`;
const addMonths = (mk, n) => { let y = Number(mk.slice(0, 4)), m = Number(mk.slice(5, 7)) - 1 + n; y += Math.floor(m / 12); m = ((m % 12) + 12) % 12; return `${y}-${pad(m + 1)}`; };
const daysIn = (mk) => new Date(Number(mk.slice(0, 4)), Number(mk.slice(5, 7)), 0).getDate();
const dayLabel = (d) => { const dt = new Date(d + "T00:00:00"); return dt.toLocaleDateString("ru-RU", { weekday: "short", day: "numeric", month: "long" }); };
const parseNum = (v) => { const n = Number(String(v ?? "").replace(/\s/g, "").replace(",", ".")); return isFinite(n) ? n : NaN; };

const ACC_TYPES = { cash: "Наличные", debit: "Дебетовая карта", credit: "Кредитная карта", save: "Накопительный счёт", deposit: "Вклад" };
const KIND = { out: "Расход", in: "Доход", tr: "Перевод" };
const ALL_DOMAINS = Object.values(ALLOWED_DOMAINS).flat();
const domainOf = (email) => (email || "").toLowerCase().trim().split("@")[1] || "";
const emailAllowed = (email) => ALL_DOMAINS.includes(domainOf(email));

function toast(msg, ms = 2200) {
  const t = $("#toast"); t.textContent = msg; t.classList.remove("hidden");
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.add("hidden"), ms);
}
function showScreen(id) { $$(".screen").forEach((s) => s.classList.toggle("hidden", s.id !== id)); }

/* =====================================================================
   State
   ===================================================================== */
const S = {
  user: null, prof: null, months: {}, ready: { prof: false, months: false },
  page: "dash", month: mkOf(today()), year: Number(today().slice(0, 4)),
  jf: { cat: "", q: "" }, pendingRender: false, unsub: [], demo: false,
};

function defaultProfile(email) {
  const inc = ["Зарплата", "Премия / бонус", "Подработка", "Проценты по вкладам", "Подарки (доход)", "Прочие доходы"];
  const exp = ["Продукты", "Кафе и рестораны", "Транспорт / такси", "Жильё и коммуналка", "Связь и интернет",
    "Здоровье и аптека", "Красота", "Одежда и обувь", "Дом и быт", "Развлечения и хобби", "Образование и книги",
    "Подписки", "Подарки другим", "Путешествия", "Кредиты (проценты)", "Прочее"];
  return {
    email, createdAt: Date.now(), version: 1,
    cats: [...inc.map((n) => ({ id: uid(), name: n, type: "in" })), ...exp.map((n) => ({ id: uid(), name: n, type: "out" }))],
    accs: [
      { id: uid(), name: "Наличные", type: "cash", start: 0 },
      { id: uid(), name: "Дебетовая карта", type: "debit", start: 0 },
      { id: uid(), name: "Кредитная карта", type: "credit", start: 0, limit: 0 },
      { id: uid(), name: "Накопительный счёт", type: "save", start: 0 },
    ],
    plan: {}, goals: [], targets: {},
  };
}

/* =====================================================================
   Calculations (same logic as the Excel workbook)
   ===================================================================== */
const P = () => S.prof;
const catById = (id) => P().cats.find((c) => c.id === id);
const accById = (id) => P().accs.find((a) => a.id === id);
const cats = (type) => P().cats.filter((c) => c.type === type);
const opsOf = (mk) => Object.values(S.months[mk]?.ops || {});
const allOps = () => Object.values(S.months).flatMap((m) => Object.values(m.ops || {}));
const sum = (arr) => arr.reduce((s, o) => s + (Number(o.a) || 0), 0);

// План наследуется: значение месяца = последнее явно введённое значение на этот месяц или раньше.
function planVal(key, mk) {
  const p = P().plan?.[key]; if (!p) return 0;
  let best = null;
  for (const k in p) if (k <= mk && (best === null || k > best)) best = k;
  return best ? Number(p[best]) || 0 : 0;
}
const planExplicit = (key, mk) => P().plan?.[key]?.[mk];
const planType = (mk, type) => cats(type).reduce((s, c) => s + planVal(c.id, mk), 0);
const factCat = (mk, cid) => sum(opsOf(mk).filter((o) => o.k !== "tr" && o.c === cid));
const factKind = (mk, k) => sum(opsOf(mk).filter((o) => o.k === k));
const goalAccIds = () => new Set(P().goals.map((g) => g.acc).filter(Boolean));
function savedIn(mk) { const ids = goalAccIds(); return sum(opsOf(mk).filter((o) => o.k === "tr" && ids.has(o.to))); }
function balance(a) {
  let b = Number(a.start) || 0;
  for (const o of allOps()) {
    if (o.k === "in" && o.acc === a.id) b += o.a;
    else if (o.k === "out" && o.acc === a.id) b -= o.a;
    else if (o.k === "tr") { if (o.acc === a.id) b -= o.a; if (o.to === a.id) b += o.a; }
  }
  return b;
}
function daysLeft(mk) {
  const t = today(), tm = mkOf(t);
  if (mk < tm) return 0;
  if (mk > tm) return daysIn(mk);
  return daysIn(mk) - Number(t.slice(8, 10)) + 1;
}
function moneyTotals() {
  let own = 0, debt = 0;
  for (const a of P().accs) { const b = balance(a); if (a.type === "credit") debt += Math.max(0, -b); else own += b; }
  return { own, debt, net: own - debt };
}
const yearMonths = (y) => Array.from({ length: 12 }, (_, i) => `${y}-${pad(i + 1)}`);
const yearSum = (y, f) => yearMonths(y).reduce((s, mk) => s + f(mk), 0);

/* =====================================================================
   Data layer (Firestore; demo mode on localhost keeps data in memory)
   ===================================================================== */
let app, auth, db;
const userRef = () => doc(db, "users", S.user.uid);
const monthRef = (mk) => doc(db, "users", S.user.uid, "months", mk);
const onErr = (e) => { console.error(e); toast(e?.code === "permission-denied" ? "Нет доступа к данным (проверьте правила Firestore)" : "Ошибка сохранения: " + (e?.message || e), 4000); };

const DB = {
  saveOp(op, oldMk) {
    const mk = mkOf(op.d);
    if (S.demo) {
      if (oldMk && S.months[oldMk]) delete S.months[oldMk].ops[op.id];
      (S.months[mk] ||= { ops: {} }).ops[op.id] = op; return scheduleRender();
    }
    if (oldMk && oldMk !== mk) {
      const b = writeBatch(db);
      b.update(monthRef(oldMk), new FieldPath("ops", op.id), deleteField());
      b.set(monthRef(mk), { ops: { [op.id]: op } }, { merge: true });
      b.commit().catch(onErr);
    } else if (oldMk) {
      updateDoc(monthRef(mk), new FieldPath("ops", op.id), op).catch(onErr);
    } else {
      setDoc(monthRef(mk), { ops: { [op.id]: op } }, { merge: true }).catch(onErr);
    }
  },
  deleteOp(op) {
    const mk = mkOf(op.d);
    if (S.demo) { delete S.months[mk].ops[op.id]; return scheduleRender(); }
    updateDoc(monthRef(mk), new FieldPath("ops", op.id), deleteField()).catch(onErr);
  },
  updateProf(patch) {
    if (S.demo) { Object.assign(S.prof, patch); return scheduleRender(); }
    updateDoc(userRef(), patch).catch(onErr);
  },
  setPlan(key, mk, value) {
    if (S.demo) {
      S.prof.plan[key] ||= {};
      if (value === null) delete S.prof.plan[key][mk]; else S.prof.plan[key][mk] = value;
      return scheduleRender();
    }
    updateDoc(userRef(), new FieldPath("plan", key, mk), value === null ? deleteField() : value).catch(onErr);
  },
  async replaceAll(prof, months) {
    if (S.demo) { S.prof = prof; S.months = months; return scheduleRender(); }
    const existing = await getDocs(collection(db, "users", S.user.uid, "months"));
    let b = writeBatch(db), n = 0;
    const flush = async () => { await b.commit(); b = writeBatch(db); n = 0; };
    b.set(userRef(), prof); n++;
    for (const d of existing.docs) if (!months[d.id]) { b.delete(d.ref); if (++n >= 400) await flush(); }
    for (const [mk, m] of Object.entries(months)) { b.set(monthRef(mk), m); if (++n >= 400) await flush(); }
    await b.commit();
  },
};

/* =====================================================================
   Auth
   ===================================================================== */
let selectedProvider = null;

function authMsg(text, isError = false) {
  const m = $("#auth-msg"); m.innerHTML = text; m.classList.remove("hidden"); m.classList.toggle("error", isError);
}

function setupAuthUI() {
  $$(".provider-btn").forEach((btn) => btn.addEventListener("click", () => {
    const p = btn.dataset.provider;
    $$(".provider-btn").forEach((b) => b.classList.toggle("active", b === btn));
    $("#auth-msg").classList.add("hidden");
    if (p === "google") { $("#email-link-form").classList.add("hidden"); return googleSignIn(); }
    selectedProvider = p;
    const f = $("#email-link-form"); f.classList.remove("hidden");
    $("#email-link-label").textContent = p === "yandex" ? "Ваша почта Яндекса" : "Ваша почта Mail.ru";
    const inp = $("#email-link-input");
    inp.placeholder = p === "yandex" ? "name@yandex.ru" : "name@mail.ru";
    btn.after(f); inp.focus();
  }));
  $("#email-link-form").addEventListener("submit", async (e) => {
    e.preventDefault();
    const email = $("#email-link-input").value.trim().toLowerCase();
    const allowed = ALLOWED_DOMAINS[selectedProvider] || [];
    if (!allowed.includes(domainOf(email))) {
      return authMsg(`Для этой кнопки подходит адрес на ${allowed.map((d) => "@" + d).join(", ")}.`, true);
    }
    if (S.demo) return startApp({ uid: "demo", email });
    try {
      await sendSignInLinkToEmail(auth, email, { url: location.origin + location.pathname, handleCodeInApp: true });
      localStorage.setItem("emailForSignIn", email);
      authMsg(`Письмо со ссылкой отправлено на <b>${esc(email)}</b>.<br>Откройте его и нажмите на ссылку. Если письма нет — проверьте папку «Спам».`);
    } catch (err) { authMsg(authError(err), true); }
  });
}

async function googleSignIn() {
  if (S.demo) return startApp({ uid: "demo", email: "demo@gmail.com" });
  const provider = new GoogleAuthProvider();
  provider.setCustomParameters({ prompt: "select_account" });
  try { await signInWithPopup(auth, provider); }
  catch (err) {
    if (["auth/popup-blocked", "auth/operation-not-supported-in-this-environment", "auth/cancelled-popup-request"].includes(err.code)) {
      return signInWithRedirect(auth, provider);
    }
    if (err.code !== "auth/popup-closed-by-user") authMsg(authError(err), true);
  }
}

function authError(err) {
  const map = {
    "auth/operation-not-allowed": "Этот способ входа ещё не включён в настройках Firebase.",
    "auth/unauthorized-domain": "Адрес сайта не добавлен в разрешённые домены Firebase.",
    "auth/unauthorized-continue-uri": "Адрес сайта не добавлен в разрешённые домены Firebase.",
    "auth/invalid-email": "Неверный адрес почты.",
    "auth/invalid-action-code": "Ссылка устарела или уже использована. Запросите новую.",
    "auth/network-request-failed": "Нет связи с интернетом.",
    "auth/too-many-requests": "Слишком много попыток. Попробуйте позже.",
  };
  return map[err?.code] || "Не удалось войти: " + esc(err?.message || err);
}

async function completeEmailLink() {
  if (!isSignInWithEmailLink(auth, location.href)) return;
  let email = localStorage.getItem("emailForSignIn");
  if (!email) email = prompt("Подтвердите адрес почты, на который пришла ссылка:");
  if (!email) return;
  try {
    await signInWithEmailLink(auth, email.trim().toLowerCase(), location.href);
    localStorage.removeItem("emailForSignIn");
  } catch (err) { showScreen("screen-auth"); authMsg(authError(err), true); }
  history.replaceState(null, "", location.pathname);
}

async function initFirebase() {
  app = initializeApp(firebaseConfig);
  auth = getAuth(app);
  auth.languageCode = "ru";
  try { db = initializeFirestore(app, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) }); }
  catch { db = initializeFirestore(app, {}); }
  getRedirectResult(auth).catch((err) => { showScreen("screen-auth"); authMsg(authError(err), true); });
  await completeEmailLink();
  onAuthStateChanged(auth, async (user) => {
    if (!user) { stopApp(); showScreen("screen-auth"); return; }
    if (!emailAllowed(user.email)) {
      await signOut(auth);
      showScreen("screen-auth");
      authMsg(`Адрес <b>${esc(user.email || "")}</b> не подходит. Вход только с почтой Gmail, Яндекс или Mail.ru.`, true);
      return;
    }
    startApp(user);
  });
}

/* =====================================================================
   App lifecycle
   ===================================================================== */
async function startApp(user) {
  S.user = user; showScreen("screen-loading");
  if (S.demo) {
    S.prof = demoProfile(user.email); S.months = demoMonths(S.prof);
    S.ready = { prof: true, months: true }; return enterApp();
  }
  try {
    const snap = await getDoc(userRef());
    if (!snap.exists()) await setDoc(userRef(), defaultProfile(user.email));
  } catch (e) {
    if (e.code !== "unavailable") { onErr(e); showScreen("screen-auth"); authMsg("Не удалось открыть данные: " + esc(e.message), true); return; }
  }
  S.unsub.push(onSnapshot(userRef(), { includeMetadataChanges: true }, (snap) => {
    if (!snap.exists()) return;
    S.prof = normalizeProf(snap.data()); S.ready.prof = true;
    setSync(snap.metadata.hasPendingWrites); afterSnapshot();
  }, onErr));
  S.unsub.push(onSnapshot(collection(db, "users", user.uid, "months"), { includeMetadataChanges: true }, (qs) => {
    const m = {}; qs.forEach((d) => (m[d.id] = d.data())); S.months = m; S.ready.months = true;
    setSync(qs.metadata.hasPendingWrites); afterSnapshot();
  }, onErr));
}
function normalizeProf(p) {
  p.cats ||= []; p.accs ||= []; p.plan ||= {}; p.goals ||= []; p.targets ||= {}; return p;
}
let entered = false;
function afterSnapshot() {
  if (!S.ready.prof || !S.ready.months) return;
  if (!entered) enterApp(); else scheduleRender();
}
function enterApp() {
  entered = true; showScreen("screen-app");
  $("#side-user").textContent = S.user.email || "";
  renderNav(); render();
}
function stopApp() { S.unsub.forEach((u) => u()); S.unsub = []; entered = false; S.ready = { prof: false, months: false }; }
function setSync(pending) {
  const el = $("#sync-state"); if (!el) return;
  el.textContent = !navigator.onLine ? "● офлайн — сохранится позже" : pending ? "● сохраняется…" : "✓ сохранено";
  el.style.color = !navigator.onLine ? "var(--gold)" : pending ? "var(--soft)" : "var(--teal)";
}
window.addEventListener("online", () => setSync(false));
window.addEventListener("offline", () => setSync(true));

function inputFocused() {
  const ae = document.activeElement;
  return ae && ["INPUT", "SELECT", "TEXTAREA"].includes(ae.tagName) && $("#page").contains(ae);
}
function scheduleRender() { if (inputFocused()) { S.pendingRender = true; return; } render(); }
document.addEventListener("focusout", () => setTimeout(() => {
  if (S.pendingRender && !inputFocused()) { S.pendingRender = false; render(); }
}, 60));

/* =====================================================================
   Navigation
   ===================================================================== */
const PAGES = [
  { id: "dash", label: "Обзор", ic: "📊" },
  { id: "journal", label: "Журнал", ic: "📝" },
  { id: "plan", label: "План", ic: "🗓️" },
  { id: "goals", label: "Цели", ic: "🎯" },
  { id: "accounts", label: "Счета", ic: "💳" },
  { id: "fact", label: "Факт за год", ic: "📈" },
  { id: "settings", label: "Настройки", ic: "⚙️" },
];
const BOTTOM = ["dash", "journal", "plan", "goals"];
function renderNav() {
  $("#side-nav").innerHTML = PAGES.map((p) => `<button data-nav="${p.id}"><span>${p.ic}</span>${p.label}</button>`).join("");
  $("#bottom-nav").innerHTML = BOTTOM.map((id) => { const p = PAGES.find((x) => x.id === id); return `<button data-nav="${id}"><span class="ic">${p.ic}</span>${p.label}</button>`; }).join("")
    + `<button data-action="more"><span class="ic">☰</span>Ещё</button>`;
}
function go(page) { S.page = page; window.scrollTo(0, 0); render(); }

/* =====================================================================
   Render
   ===================================================================== */
function render() {
  if (!S.prof) return;
  const page = PAGES.find((p) => p.id === S.page);
  $("#page-title").textContent = page.label;
  $$("[data-nav]").forEach((b) => b.classList.toggle("active", b.dataset.nav === S.page));
  const moreActive = !BOTTOM.includes(S.page);
  const more = $('#bottom-nav [data-action="more"]'); if (more) more.classList.toggle("active", moreActive);
  const R = { dash: renderDash, journal: renderJournal, plan: renderPlan, goals: renderGoals, accounts: renderAccounts, fact: renderFact, settings: renderSettings };
  $("#page").innerHTML = R[S.page]();
}

function monthNav(extra = "") {
  return `<div class="month-nav">
    <button class="icon-btn" data-action="month" data-d="-1" aria-label="Предыдущий месяц">‹</button>
    <div class="m-label">${monthLabel(S.month)}</div>
    <button class="icon-btn" data-action="month" data-d="1" aria-label="Следующий месяц">›</button>
    ${S.month !== mkOf(today()) ? `<button class="btn sm ghost" data-action="month-today">Сегодня</button>` : ""}
    <div class="spacer"></div>${extra}</div>`;
}
function yearNav() {
  return `<div class="month-nav">
    <button class="icon-btn" data-action="year" data-d="-1">‹</button>
    <div class="m-label">${S.year} год</div>
    <button class="icon-btn" data-action="year" data-d="1">›</button></div>`;
}
const kpi = (tone, label, value, sub) => `<div class="kpi tone-${tone}"><div class="k-label">${label}</div><div class="k-value num">${value}</div><div class="k-sub">${sub}</div></div>`;

/* ---------------- Dashboard ---------------- */
function renderDash() {
  const mk = S.month;
  const inc = factKind(mk, "in"), exp = factKind(mk, "out");
  const incP = planType(mk, "in"), expP = planType(mk, "out");
  const sav = savedIn(mk), savP = planVal("_save", mk);
  const dl = daysLeft(mk), left = expP - exp;
  const perDay = dl ? Math.max(0, left) / dl : 0;
  const money = moneyTotals();
  const y = mk.slice(0, 4);
  const savYear = yearSum(y, savedIn);
  const tgtSave = Number(P().targets?.[y]?.save) || 0;

  const rows = cats("out").map((c) => {
    const lim = planVal(c.id, mk), sp = factCat(mk, c.id);
    return { c, lim, sp };
  }).filter((r) => r.lim > 0 || r.sp > 0);

  const limitRows = rows.map(({ c, lim, sp }) => {
    const pct = lim > 0 ? sp / lim : sp > 0 ? 1 : 0;
    const rem = lim - sp;
    let badge, cls = "";
    if (lim === 0) { badge = `<span class="badge b-bad">нет лимита</span>`; cls = "over"; }
    else if (sp > lim) { badge = `<span class="badge b-bad">перерасход</span>`; cls = "over"; }
    else if (pct >= 0.8) { badge = `<span class="badge b-warn">почти всё</span>`; cls = "warn"; }
    else badge = `<span class="badge b-ok">в рамках</span>`;
    return `<div class="limit-row" data-action="open-cat" data-id="${c.id}">
      <div class="limit-top"><span class="limit-name">${esc(c.name)}</span><span class="limit-fig num">${fmtN(sp)} из ${fmtN(lim)}</span></div>
      <div class="bar ${cls}"><div style="width:${Math.min(100, pct * 100).toFixed(0)}%"></div></div>
      <div class="limit-bottom"><span>${badge}</span><span class="${rem < 0 ? "neg" : "muted"}">${rem < 0 ? "превышение " + fmt(-rem) : "осталось " + fmt(rem)}${dl && rem > 0 ? ` · ${fmt(rem / dl)}/день` : ""}</span></div>
    </div>`;
  }).join("");

  const noPlan = expP === 0 && incP === 0;
  const accRows = P().accs.map((a) => { const b = balance(a); return `<div class="list-row"><div>${esc(a.name)}<div class="sub">${ACC_TYPES[a.type] || ""}</div></div><div class="num ${b < 0 ? "neg" : ""}"><b>${fmt(b)}</b></div></div>`; }).join("") || `<div class="muted">Счетов пока нет</div>`;
  const goalRows = P().goals.map((g) => {
    const a = accById(g.acc), have = a ? balance(a) : 0, pct = g.amount ? Math.min(1, have / g.amount) : 0;
    return `<div class="limit-row" data-nav="goals"><div class="limit-top"><span class="limit-name">${esc(g.name)}</span><span class="limit-fig num">${fmtN(have)} из ${fmtN(g.amount)}</span></div>
      <div class="bar"><div style="width:${(pct * 100).toFixed(0)}%;background:var(--gold)"></div></div></div>`;
  }).join("") || `<div class="muted small">Целей пока нет. <a href="#" data-nav="goals">Добавить</a></div>`;

  return `${monthNav()}
  ${noPlan ? `<div class="panel"><h3>С чего начать</h3><ol class="steps">
    <li><a href="#" data-nav="accounts">Счета</a> — впишите текущие остатки на картах и наличных.</li>
    <li><a href="#" data-nav="plan">План</a> — доходы и лимиты расходов на месяц (5–10 минут).</li>
    <li>Каждый день добавляйте траты кнопкой <b>+</b>.</li></ol></div>` : ""}
  <div class="kpis">
    ${kpi("teal", "Доходы", fmt(inc), "план " + fmt(incP))}
    ${kpi("terra", "Расходы", fmt(exp), "лимит " + fmt(expP))}
    ${kpi("primary", "Остаток лимитов", fmt(left), expP ? Math.max(0, Math.round((1 - exp / expP) * 100)) + "% свободно" : "лимиты не заданы")}
    ${kpi("gold", "Отложено на цели", fmt(sav), "план " + fmt(savP))}
    ${kpi("soft", "Можно тратить в день", fmt(perDay), dl ? `ещё ${dl} дн. в месяце` : "месяц закрыт")}
    ${kpi("soft", "Баланс месяца", fmt(inc - exp - sav), "доход − расход − отложено")}
    ${kpi("soft", "Деньги на счетах", fmt(money.own), money.debt ? "долг по кредиткам " + fmt(money.debt) : "без долгов")}
    ${kpi("soft", "Отложено за " + y, fmt(savYear), tgtSave ? "цель " + fmt(tgtSave) : "цель не задана")}
  </div>
  <div class="grid2">
    <div class="panel"><h3>Лимиты по категориям <span class="small muted">${fmtN(exp)} из ${fmtN(expP)}</span></h3>
      ${limitRows || `<div class="empty"><b>Лимиты не заданы</b>Задайте их на странице «План».</div>`}
    </div>
    <div>
      <div class="panel"><h3>Счета <a class="btn sm ghost" href="#" data-nav="accounts">все</a></h3>${accRows}</div>
      <div class="panel"><h3>Цели накоплений</h3>${goalRows}</div>
    </div>
  </div>`;
}

/* ---------------- Journal ---------------- */
function renderJournal() {
  let ops = opsOf(S.month);
  if (S.jf.cat) ops = ops.filter((o) => (S.jf.cat === "_tr" ? o.k === "tr" : o.c === S.jf.cat));
  if (S.jf.q) { const q = S.jf.q.toLowerCase(); ops = ops.filter((o) => (o.n || "").toLowerCase().includes(q) || (catById(o.c)?.name || "").toLowerCase().includes(q) || String(o.a).includes(q)); }
  ops.sort((a, b) => (b.d + (b.t || 0)).localeCompare(a.d + (a.t || 0)) || (b.t || 0) - (a.t || 0));
  const byDay = {};
  ops.forEach((o) => (byDay[o.d] ||= []).push(o));
  const catOpts = `<option value="">Все категории</option><option value="_tr" ${S.jf.cat === "_tr" ? "selected" : ""}>Переводы</option>` +
    P().cats.map((c) => `<option value="${c.id}" ${S.jf.cat === c.id ? "selected" : ""}>${esc(c.name)}</option>`).join("");
  const list = Object.keys(byDay).sort().reverse().map((d) => {
    const dayOut = sum(byDay[d].filter((o) => o.k === "out"));
    return `<div class="day-head"><span>${dayLabel(d)}</span><span>${dayOut ? "−" + fmt(dayOut) : ""}</span></div>` +
      byDay[d].map(opRow).join("");
  }).join("");
  return `${monthNav()}
  <div class="kpis k3" style="grid-template-columns:repeat(3,1fr)">
    ${kpi("teal", "Доходы", fmt(factKind(S.month, "in")), "")}
    ${kpi("terra", "Расходы", fmt(factKind(S.month, "out")), "")}
    ${kpi("gold", "Переводы", fmt(factKind(S.month, "tr")), "")}
  </div>
  <div class="filters"><select id="jf-cat">${catOpts}</select><input id="jf-q" type="search" placeholder="Поиск по комментарию" value="${esc(S.jf.q)}"></div>
  ${list || `<div class="empty"><b>Операций нет</b>Нажмите «+», чтобы добавить первую.</div>`}`;
}
function opRow(o) {
  const c = catById(o.c), a = accById(o.acc), to = accById(o.to);
  const color = o.k === "in" ? "var(--teal)" : o.k === "tr" ? "var(--gold)" : "var(--terra)";
  const title = o.k === "tr" ? "Перевод" : c ? c.name : "Без категории";
  const sub = o.k === "tr" ? `${esc(a?.name || "?")} → ${esc(to?.name || "?")}` : esc(a?.name || "");
  const sign = o.k === "in" ? "+" : o.k === "out" ? "−" : "";
  return `<div class="op" data-action="edit-op" data-id="${o.id}" data-mk="${mkOf(o.d)}">
    <div class="op-dot" style="background:${color}">${o.k === "tr" ? "⇄" : esc(title.slice(0, 1))}</div>
    <div class="op-main"><div class="op-cat">${esc(title)}</div><div class="op-sub">${sub}${o.n ? " · " + esc(o.n) : ""}</div></div>
    <div class="op-amt num" style="color:${color}">${sign}${nf2.format(o.a)} ₽</div></div>`;
}

/* ---------------- Operation modal ---------------- */
function openOpModal(existing, preset = {}) {
  const lastAcc = localStorage.getItem("lastAcc");
  const st = existing ? { ...existing } : {
    id: uid(), k: preset.k || "out", c: preset.c || "", a: "", acc: P().accs.some((x) => x.id === lastAcc) ? lastAcc : P().accs[0]?.id || "",
    to: "", d: S.month === mkOf(today()) ? today() : `${S.month}-01`, n: "",
  };
  const oldMk = existing ? mkOf(existing.d) : null;
  if (!P().accs.length) { toast("Сначала добавьте счёт"); return go("accounts"); }

  const draw = () => {
    const chips = st.k === "tr" ? "" : `<div class="field"><span>Категория</span><div class="chips">${cats(st.k).map((c) => `<button type="button" class="chip ${st.c === c.id ? "on" : ""}" data-c="${c.id}">${esc(c.name)}</button>`).join("") || `<span class="muted small">Нет категорий — добавьте в «Настройках»</span>`}</div></div>`;
    const accOpts = (sel, excl) => P().accs.filter((a) => a.id !== excl).map((a) => `<option value="${a.id}" ${a.id === sel ? "selected" : ""}>${esc(a.name)}</option>`).join("");
    $("#modal-body").innerHTML = `<form id="op-form" autocomplete="off">
      <div class="seg">${["out", "in", "tr"].map((k) => `<button type="button" data-k="${k}" class="${st.k === k ? "on" : ""}">${KIND[k]}</button>`).join("")}</div>
      <label class="field"><input class="amount-input" id="op-a" inputmode="decimal" placeholder="0 ₽" value="${st.a === "" ? "" : esc(st.a)}"></label>
      ${chips}
      <div class="row2">
        <label class="field"><span>${st.k === "tr" ? "Откуда" : st.k === "in" ? "На счёт" : "Со счёта"}</span><select id="op-acc">${accOpts(st.acc)}</select></label>
        ${st.k === "tr" ? `<label class="field"><span>Куда</span><select id="op-to"><option value="">— выберите —</option>${accOpts(st.to, st.acc)}</select></label>`
        : `<label class="field"><span>Дата</span><input type="date" id="op-d" value="${st.d}"></label>`}
      </div>
      ${st.k === "tr" ? `<label class="field"><span>Дата</span><input type="date" id="op-d" value="${st.d}"></label>` : ""}
      <label class="field"><span>Комментарий (необязательно)</span><input id="op-n" value="${esc(st.n)}" maxlength="120"></label>
      <div class="actions">
        <button type="submit" class="btn primary">Сохранить</button>
        ${existing ? `<button type="button" class="btn danger" id="op-del">Удалить</button>` : `<button type="button" class="btn" id="op-more">Сохранить и ещё</button>`}
      </div></form>`;
    const f = $("#op-form");
    const sync = () => { st.a = $("#op-a").value; st.acc = $("#op-acc").value; st.d = $("#op-d").value; st.n = $("#op-n").value; if ($("#op-to")) st.to = $("#op-to").value; };
    $$(".seg button", f).forEach((b) => b.onclick = () => { sync(); if (st.k !== b.dataset.k) { st.k = b.dataset.k; st.c = ""; } draw(); });
    $$(".chip", f).forEach((b) => b.onclick = () => { st.c = b.dataset.c; $$(".chip", f).forEach((x) => x.classList.toggle("on", x === b)); });
    $("#op-acc").onchange = () => { sync(); if (st.k === "tr") draw(); };
    const save = (again) => {
      sync();
      const amount = parseNum(st.a);
      if (!(amount > 0)) return toast("Введите сумму");
      if (st.k !== "tr" && !st.c) return toast("Выберите категорию");
      if (!st.acc) return toast("Выберите счёт");
      if (st.k === "tr" && (!st.to || st.to === st.acc)) return toast("Выберите счёт «Куда»");
      if (!/^\d{4}-\d{2}-\d{2}$/.test(st.d)) return toast("Укажите дату");
      const op = { id: st.id, k: st.k, a: Math.round(amount * 100) / 100, acc: st.acc, d: st.d, n: st.n.trim(), t: existing?.t || Date.now() };
      if (st.k === "tr") op.to = st.to; else op.c = st.c;
      DB.saveOp(op, oldMk);
      localStorage.setItem("lastAcc", st.acc);
      toast(existing ? "Изменено" : "Добавлено");
      if (again) { Object.assign(st, { id: uid(), a: "", n: "" }); draw(); $("#op-a").focus(); }
      else closeModal();
    };
    f.onsubmit = (e) => { e.preventDefault(); save(false); };
    if ($("#op-more")) $("#op-more").onclick = () => save(true);
    if ($("#op-del")) $("#op-del").onclick = () => { if (confirm("Удалить операцию?")) { DB.deleteOp(existing); closeModal(); toast("Удалено"); } };
  };
  openModal(existing ? "Операция" : "Новая операция", "");
  draw();
  if (!existing) setTimeout(() => $("#op-a")?.focus(), 80);
}

/* ---------------- Plan ---------------- */
function renderPlan() {
  const mk = S.month, prev = addMonths(mk, -1);
  const incP = planType(mk, "in"), expP = planType(mk, "out"), savP = planVal("_save", mk);
  const free = incP - expP - savP;
  const inp = (key) => {
    const ex = planExplicit(key, mk), inh = planVal(key, addMonths(mk, -1));
    const has = ex !== undefined && ex !== null;
    return `<input class="plan-inp ${has ? "" : "inherited"}" data-plan="${key}" inputmode="decimal" value="${has ? ex : ""}" placeholder="${inh ? nf0.format(inh) : "—"}" title="${has ? "Введено вручную. Очистите поле, чтобы взять значение прошлого месяца" : "Перенесено с прошлого месяца"}">`;
  };
  const rowsFor = (type) => cats(type).map((c) => `<tr><td>${esc(c.name)}</td><td class="num muted">${fmtN(factCat(prev, c.id))}</td><td>${inp(c.id)}</td></tr>`).join("");
  return `${monthNav()}
  <div class="panel">
    <h3>Итоги месяца</h3>
    <table class="tbl">
      <tr><td>Доходы (план)</td><td class="num pos"><b>${fmt(incP)}</b></td></tr>
      <tr><td>Расходы — сумма лимитов</td><td class="num neg"><b>${fmt(expP)}</b></td></tr>
      <tr><td>Отложить на цели</td><td>${inp("_save")}</td></tr>
      <tr class="total"><td>Свободный остаток</td><td class="num ${free < 0 ? "neg" : ""}">${fmt(free)}</td></tr>
    </table>
    ${free < 0 ? `<p class="small neg">Запланировано больше, чем доход — уменьшите лимиты или сумму «отложить».</p>` : ""}
    <p class="hint">Серые курсивные цифры перенесены с прошлого месяца — менять их не нужно. Впишите число только там, где сумма меняется: оно перейдёт и в следующие месяцы. Пустое поле — снова взять прошлый месяц.</p>
  </div>
  <div class="panel scroll-x">
    <table class="tbl">
      <tr><th>Категория</th><th>Факт ${MONTHS_S[Number(prev.slice(5, 7)) - 1].toLowerCase()}</th><th>План</th></tr>
      <tr class="sec inc"><td colspan="3">Доходы</td></tr>${rowsFor("in")}
      <tr class="sec exp"><td colspan="3">Расходы — лимиты</td></tr>${rowsFor("out")}
    </table>
  </div>`;
}

/* ---------------- Fact (year) ---------------- */
function renderFact() {
  const y = S.year, ms = yearMonths(y);
  const cell = (v) => `<td class="num">${fmtN(v)}</td>`;
  const row = (label, f, planF, cls = "", invert = false) => {
    const vals = ms.map(f), tot = vals.reduce((a, b) => a + b, 0), pl = planF ? ms.reduce((s, mk) => s + planF(mk), 0) : null;
    const pct = pl ? tot / pl : null;
    const pc = pct === null ? "" : `<span class="${invert ? (pct > 1 ? "neg" : "") : ""}">${Math.round(pct * 100)}%</span>`;
    return `<tr class="${cls}"><td>${label}</td>${vals.map(cell).join("")}<td class="num"><b>${fmtN(tot)}</b></td><td class="num muted">${pl === null ? "" : fmtN(pl)}</td><td class="num">${pc}</td></tr>`;
  };
  const head = `<tr><th></th>${MONTHS_S.map((m) => `<th>${m}</th>`).join("")}<th>Год</th><th>План</th><th>%</th></tr>`;
  return `${yearNav()}
  <div class="panel scroll-x"><table class="tbl fact-tbl">${head}
    ${row("Доходы", (mk) => factKind(mk, "in"), (mk) => planType(mk, "in"), "total")}
    ${row("Расходы", (mk) => factKind(mk, "out"), (mk) => planType(mk, "out"), "total", true)}
    ${row("Отложено на цели", savedIn, (mk) => planVal("_save", mk), "total")}
    ${row("Остаток", (mk) => factKind(mk, "in") - factKind(mk, "out") - savedIn(mk), null, "total")}
    <tr class="sec inc"><td>Доходы</td><td colspan="15"></td></tr>
    ${cats("in").map((c) => row(esc(c.name), (mk) => factCat(mk, c.id), (mk) => planVal(c.id, mk))).join("")}
    <tr class="sec exp"><td>Расходы</td><td colspan="15"></td></tr>
    ${cats("out").map((c) => row(esc(c.name), (mk) => factCat(mk, c.id), (mk) => planVal(c.id, mk), "", true)).join("")}
  </table></div>
  <div class="actions"><button class="btn" data-action="export-csv">Скачать журнал (CSV для Excel)</button></div>`;
}

/* ---------------- Goals ---------------- */
function renderGoals() {
  const y = String(S.year), t = P().targets?.[y] || {};
  const incY = yearSum(y, (mk) => factKind(mk, "in")), expY = yearSum(y, (mk) => factKind(mk, "out")), savY = yearSum(y, savedIn);
  const rate = incY ? savY / incY : 0;
  const trow = (key, label, fact, isPct, invert) => {
    const tgt = Number(t[key]) || 0;
    const pct = tgt ? fact / tgt : 0;
    const cls = invert ? (pct > 1 ? "over" : pct > 0.8 ? "warn" : "") : "";
    return `<div class="limit-row" style="cursor:default">
      <div class="limit-top"><span class="limit-name">${label}</span>
        <input class="plan-inp" data-target="${key}" inputmode="decimal" value="${t[key] === undefined ? "" : isPct ? Math.round(t[key] * 100) : t[key]}" placeholder="${isPct ? "%" : "цель"}"></div>
      <div class="bar ${cls}"><div style="width:${Math.min(100, pct * 100).toFixed(0)}%;${invert ? "" : "background:var(--teal)"}"></div></div>
      <div class="limit-bottom"><span class="muted">факт: <b class="num">${isPct ? Math.round(fact * 100) + "%" : fmt(fact)}</b></span><span class="muted">${tgt ? Math.round(pct * 100) + "%" : ""}</span></div></div>`;
  };
  const goals = P().goals.map((g) => {
    const a = accById(g.acc), have = a ? balance(a) : 0, rem = Math.max(0, (g.amount || 0) - have);
    const pct = g.amount ? Math.min(1, have / g.amount) : 0;
    let months = "";
    if (g.deadline) { const n = (Number(g.deadline.slice(0, 4)) - new Date().getFullYear()) * 12 + Number(g.deadline.slice(5, 7)) - (new Date().getMonth() + 1) + 1; months = Math.max(1, n); }
    const status = rem === 0 ? `<span class="badge b-ok">достигнута</span>` : g.deadline && g.deadline < today() ? `<span class="badge b-bad">срок прошёл</span>` : "";
    return `<div class="card save" data-action="edit-goal" data-id="${g.id}">
      <div class="c-title">${esc(g.name)} ${status}</div>
      <div class="c-type">${a ? "счёт: " + esc(a.name) : "счёт не выбран"}${g.deadline ? " · до " + new Date(g.deadline + "T00:00").toLocaleDateString("ru-RU") : ""}</div>
      <div class="c-amt num">${fmt(have)} <span class="small muted">из ${fmt(g.amount)}</span></div>
      <div class="bar"><div style="width:${(pct * 100).toFixed(0)}%;background:var(--gold)"></div></div>
      <div class="c-sub"><span>осталось ${fmt(rem)}</span><span>${months && rem ? "≈ " + fmt(rem / months) + " / мес" : ""}</span></div></div>`;
  }).join("");
  return `${yearNav()}
  <div class="grid2">
    <div class="panel"><h3>Ориентиры на ${y} год</h3>
      ${trow("income", "Доход за год — не меньше", incY)}
      ${trow("expense", "Расходы за год — не больше", expY, false, true)}
      ${trow("save", "Отложить на цели за год", savY)}
      ${trow("rate", "Норма сбережений, % дохода", rate, true)}
    </div>
    <div class="panel"><h3>Как работают цели</h3><p class="hint" style="margin:0">У каждой цели — свой счёт (можно «виртуальный конверт» на странице «Счета»). Деньги на цель = <b>перевод</b> на этот счёт. Накоплено = баланс счёта. Сумма «≈ в месяц» считается до срока цели.</p></div>
  </div>
  <h3 style="color:var(--primary);margin:6px 0 10px">Цели накоплений</h3>
  <div class="cards">${goals}<button class="card add-card" data-action="edit-goal">+ Добавить цель</button></div>`;
}
function openGoalModal(id) {
  const g = id ? P().goals.find((x) => x.id === id) : { id: uid(), name: "", amount: "", deadline: "", acc: "" };
  const accOpts = `<option value="">— выберите —</option>` + P().accs.map((a) => `<option value="${a.id}" ${a.id === g.acc ? "selected" : ""}>${esc(a.name)}</option>`).join("");
  openModal(id ? "Цель" : "Новая цель", `<form id="goal-form">
    <label class="field"><span>Название</span><input id="g-name" value="${esc(g.name)}" required maxlength="60" placeholder="Подушка безопасности"></label>
    <div class="row2"><label class="field"><span>Сумма цели, ₽</span><input id="g-amount" inputmode="decimal" value="${g.amount}" required></label>
    <label class="field"><span>Срок</span><input type="date" id="g-deadline" value="${g.deadline || ""}"></label></div>
    <label class="field"><span>Счёт накопления</span><select id="g-acc">${accOpts}</select></label>
    <p class="hint">Нет подходящего счёта? Создайте его на странице «Счета» (тип «Накопительный счёт»).</p>
    <div class="actions"><button class="btn primary" type="submit">Сохранить</button>${id ? `<button type="button" class="btn danger" id="g-del">Удалить</button>` : ""}</div></form>`);
  $("#goal-form").onsubmit = (e) => {
    e.preventDefault();
    const ng = { id: g.id, name: $("#g-name").value.trim(), amount: parseNum($("#g-amount").value) || 0, deadline: $("#g-deadline").value, acc: $("#g-acc").value };
    const goals = id ? P().goals.map((x) => (x.id === id ? ng : x)) : [...P().goals, ng];
    DB.updateProf({ goals }); closeModal();
  };
  if (id) $("#g-del").onclick = () => { if (confirm("Удалить цель? Деньги на счёте останутся.")) { DB.updateProf({ goals: P().goals.filter((x) => x.id !== id) }); closeModal(); } };
}

/* ---------------- Accounts ---------------- */
function renderAccounts() {
  const m = moneyTotals();
  const cards = P().accs.map((a) => {
    const b = balance(a);
    const extra = a.type === "credit"
      ? `<div class="c-sub"><span>лимит ${fmt(a.limit)}</span><span>доступно ${fmt((Number(a.limit) || 0) + b)}</span></div>`
      : `<div class="c-sub"><span>на начало: ${fmt(a.start)}</span></div>`;
    return `<div class="card ${a.type === "credit" ? "credit" : a.type === "save" || a.type === "deposit" ? "save" : ""}" data-action="edit-acc" data-id="${a.id}">
      <div class="c-title">${esc(a.name)}</div><div class="c-type">${ACC_TYPES[a.type] || ""}</div>
      <div class="c-amt num ${b < 0 ? "neg" : ""}">${fmt(b)}</div>${extra}</div>`;
  }).join("");
  return `<div class="kpis k3" style="grid-template-columns:repeat(3,1fr)">
    ${kpi("teal", "Свои деньги", fmt(m.own), "без кредиток")}
    ${kpi("terra", "Долг по кредиткам", fmt(m.debt), "")}
    ${kpi("primary", "Чистые деньги", fmt(m.net), "")}
  </div>
  <div class="cards">${cards}<button class="card add-card" data-action="edit-acc">+ Добавить счёт</button></div>
  <p class="hint">Покупка по кредитке — обычный расход со счётом «Кредитная карта». Погашение — перевод с дебетовой карты на кредитную. Минус в балансе = долг.<br>Раз в месяц сверяйте балансы с банком: если не сходится — добавьте забытые операции.</p>`;
}
function openAccModal(id) {
  const a = id ? accById(id) : { id: uid(), name: "", type: "debit", start: 0, limit: 0 };
  openModal(id ? "Счёт" : "Новый счёт", `<form id="acc-form">
    <label class="field"><span>Название</span><input id="a-name" value="${esc(a.name)}" required maxlength="40" placeholder="Карта Сбер"></label>
    <label class="field"><span>Тип</span><select id="a-type">${Object.entries(ACC_TYPES).map(([k, v]) => `<option value="${k}" ${a.type === k ? "selected" : ""}>${v}</option>`).join("")}</select></label>
    <div class="row2"><label class="field"><span>Остаток на начало учёта, ₽</span><input id="a-start" inputmode="decimal" value="${a.start || 0}"></label>
    <label class="field" id="a-limit-wrap"><span>Кредитный лимит, ₽</span><input id="a-limit" inputmode="decimal" value="${a.limit || 0}"></label></div>
    <p class="hint" id="a-credit-hint">Для кредитки остаток на начало — со знаком минус, если есть долг (например −15000).</p>
    <div class="actions"><button class="btn primary" type="submit">Сохранить</button>${id ? `<button type="button" class="btn danger" id="a-del">Удалить</button>` : ""}</div></form>`);
  const toggle = () => { const c = $("#a-type").value === "credit"; $("#a-limit-wrap").style.visibility = c ? "visible" : "hidden"; $("#a-credit-hint").classList.toggle("hidden", !c); };
  $("#a-type").onchange = toggle; toggle();
  $("#acc-form").onsubmit = (e) => {
    e.preventDefault();
    const na = { id: a.id, name: $("#a-name").value.trim(), type: $("#a-type").value, start: parseNum($("#a-start").value) || 0 };
    if (na.type === "credit") na.limit = parseNum($("#a-limit").value) || 0;
    DB.updateProf({ accs: id ? P().accs.map((x) => (x.id === id ? na : x)) : [...P().accs, na] }); closeModal();
  };
  if (id) $("#a-del").onclick = () => {
    const used = allOps().some((o) => o.acc === id || o.to === id);
    if (used) return alert("По этому счёту есть операции — удалить нельзя. Можно переименовать.");
    if (confirm("Удалить счёт?")) { DB.updateProf({ accs: P().accs.filter((x) => x.id !== id) }); closeModal(); }
  };
}

/* ---------------- Settings ---------------- */
function renderSettings() {
  const list = (type) => cats(type).map((c, i, arr) => `<div class="cat-item">
    <input data-cat-name="${c.id}" value="${esc(c.name)}" maxlength="40">
    <button class="icon-btn" data-action="cat-move" data-id="${c.id}" data-d="-1" ${i === 0 ? "disabled" : ""} title="Выше">↑</button>
    <button class="icon-btn" data-action="cat-move" data-id="${c.id}" data-d="1" ${i === arr.length - 1 ? "disabled" : ""} title="Ниже">↓</button>
    <button class="icon-btn" data-action="cat-del" data-id="${c.id}" title="Удалить">✕</button></div>`).join("");
  return `<div class="grid2" style="grid-template-columns:1fr 1fr">
    <div class="panel"><h3>Статьи доходов</h3>${list("in")}
      <form class="actions" data-addcat="in"><input class="inp" placeholder="Новая статья дохода" maxlength="40" required><button class="btn">Добавить</button></form></div>
    <div class="panel"><h3>Статьи расходов</h3>${list("out")}
      <form class="actions" data-addcat="out"><input class="inp" placeholder="Новая статья расхода" maxlength="40" required><button class="btn">Добавить</button></form></div>
  </div>
  <div class="panel"><h3>Данные</h3>
    <div class="actions" style="justify-content:flex-start">
      <button class="btn" data-action="export-json">Резервная копия (JSON)</button>
      <button class="btn" data-action="export-csv">Журнал в CSV (Excel)</button>
      <label class="btn">Загрузить из копии<input type="file" id="import-file" accept=".json,application/json" hidden></label>
    </div>
    <p class="hint">Загрузка поддерживает копии этого приложения и файлы экспорта старого «Личного учёта». Текущие данные будут заменены.</p>
  </div>
  <div class="panel"><h3>Учётная запись</h3>
    <div class="list-row"><div>${esc(S.user.email)}<div class="sub">Данные привязаны к этой почте и доступны с любого устройства.</div></div>
    <button class="btn danger" data-action="logout">Выйти</button></div>
  </div>`;
}

/* ---------------- Export / Import ---------------- */
function download(name, text, type) {
  const blob = new Blob([text], { type }); const url = URL.createObjectURL(blob);
  const a = document.createElement("a"); a.href = url; a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(url), 1000);
}
function exportJSON() {
  download(`budget_${today()}.json`, JSON.stringify({ app: "lichny-budget", version: 1, exportedAt: new Date().toISOString(), prof: P(), months: S.months }, null, 1), "application/json");
}
function exportCSV() {
  const q = (v) => `"${String(v ?? "").replace(/"/g, '""')}"`;
  const rows = [["Дата", "Тип", "Категория", "Сумма", "Счёт", "Куда", "Комментарий"].map(q).join(";")];
  allOps().sort((a, b) => a.d.localeCompare(b.d)).forEach((o) => rows.push([
    o.d.split("-").reverse().join("."), KIND[o.k], o.k === "tr" ? "Перевод между счетами" : catById(o.c)?.name || "",
    String(o.a).replace(".", ","), accById(o.acc)?.name || "", accById(o.to)?.name || "", o.n || "",
  ].map(q).join(";")));
  download(`journal_${today()}.csv`, "\ufeff" + rows.join("\r\n"), "text/csv;charset=utf-8");
}
function convertImport(data) {
  if (data?.app === "lichny-budget" && data.prof) return { prof: normalizeProf({ ...data.prof, email: S.user.email }), months: data.months || {} };
  if (data?.categories && data?.transactions) { // старый «Личный учёт»
    const prof = defaultProfile(S.user.email);
    prof.cats = [...(data.categories.income || []).map((c) => ({ id: c.id, name: c.name, type: "in" })), ...(data.categories.expense || []).map((c) => ({ id: c.id, name: c.name, type: "out" }))];
    const tmap = { cash: "cash", debit: "debit", credit: "credit", deposit: "deposit" };
    prof.accs = (data.accounts || []).map((a) => ({ id: a.id, name: a.name + (a.last4 ? " ··" + a.last4 : ""), type: tmap[a.type] || "debit", start: Number(a.initial) || 0, ...(a.type === "credit" ? { limit: Number(a.limit) || 0 } : {}) }));
    for (const [mk, b] of Object.entries(data.budgets || {})) for (const [cid, v] of Object.entries(b)) (prof.plan[cid] ||= {})[mk] = Number(v) || 0;
    const months = {};
    for (const t of data.transactions) {
      const k = t.type === "income" ? "in" : t.type === "transfer" ? "tr" : "out";
      const op = { id: t.id || uid(), k, a: Number(t.amount) || 0, acc: t.accountId, d: t.date, n: t.note || "", t: Date.now() };
      if (k === "tr") op.to = t.toAccountId; else op.c = t.categoryId;
      ((months[mkOf(t.date)] ||= { ops: {} }).ops)[op.id] = op;
    }
    return { prof, months };
  }
  throw new Error("Формат файла не распознан");
}
async function importFile(file) {
  try {
    const data = convertImport(JSON.parse(await file.text()));
    const n = Object.values(data.months).reduce((s, m) => s + Object.keys(m.ops || {}).length, 0);
    if (!confirm(`В файле ${n} операций, ${data.prof.accs.length} счетов, ${data.prof.cats.length} категорий.\nЗаменить ими все текущие данные?`)) return;
    await DB.replaceAll(data.prof, data.months);
    toast("Данные загружены");
  } catch (e) { alert("Не удалось загрузить: " + e.message); }
}

/* =====================================================================
   Modal
   ===================================================================== */
function openModal(title, html) { $("#modal-title").textContent = title; $("#modal-body").innerHTML = html; $("#modal").classList.remove("hidden"); document.body.style.overflow = "hidden"; }
function closeModal() { $("#modal").classList.add("hidden"); document.body.style.overflow = ""; if (S.pendingRender) { S.pendingRender = false; render(); } }
document.addEventListener("keydown", (e) => { if (e.key === "Escape" && !$("#modal").classList.contains("hidden")) closeModal(); });
function openMore() {
  openModal("Ещё", `${PAGES.filter((p) => !BOTTOM.includes(p.id)).map((p) => `<button class="provider-btn" data-nav="${p.id}"><span style="font-size:22px">${p.ic}</span><span>${p.label}</span></button>`).join("")}
    <button class="provider-btn" data-action="logout"><span style="font-size:22px">🚪</span><span>Выйти <small>${esc(S.user.email)}</small></span></button>`);
}

/* =====================================================================
   Events (delegation)
   ===================================================================== */
document.addEventListener("click", (e) => {
  const nav = e.target.closest("[data-nav]");
  if (nav) { e.preventDefault(); closeModal(); return go(nav.dataset.nav); }
  const el = e.target.closest("[data-action]"); if (!el) return;
  const act = el.dataset.action, id = el.dataset.id;
  switch (act) {
    case "add-op": return openOpModal(null);
    case "edit-op": { const op = S.months[el.dataset.mk]?.ops?.[id]; if (op) openOpModal(op); return; }
    case "close-modal": return closeModal();
    case "more": return openMore();
    case "month": S.month = addMonths(S.month, Number(el.dataset.d)); return render();
    case "month-today": S.month = mkOf(today()); return render();
    case "year": S.year += Number(el.dataset.d); return render();
    case "open-cat": S.jf = { cat: id, q: "" }; return go("journal");
    case "edit-goal": return openGoalModal(id);
    case "edit-acc": return openAccModal(id);
    case "cat-move": {
      const list = [...P().cats], c = list.find((x) => x.id === id), same = list.filter((x) => x.type === c.type);
      const i = same.indexOf(c), j = i + Number(el.dataset.d); if (j < 0 || j >= same.length) return;
      const a = list.indexOf(same[i]), b = list.indexOf(same[j]); [list[a], list[b]] = [list[b], list[a]];
      return DB.updateProf({ cats: list });
    }
    case "cat-del": {
      if (allOps().some((o) => o.c === id)) return alert("В этой категории есть операции — удалить нельзя. Можно переименовать.");
      if (!confirm("Удалить категорию?")) return;
      const plan = { ...P().plan }; delete plan[id];
      return DB.updateProf({ cats: P().cats.filter((x) => x.id !== id), plan });
    }
    case "export-json": return exportJSON();
    case "export-csv": return exportCSV();
    case "logout": closeModal(); if (S.demo) { stopApp(); return showScreen("screen-auth"); } return signOut(auth);
  }
});
document.addEventListener("change", (e) => {
  const t = e.target;
  if (t.dataset.plan) {
    const v = t.value.trim();
    if (v === "") return DB.setPlan(t.dataset.plan, S.month, null);
    const n = parseNum(v); if (isNaN(n) || n < 0) { toast("Введите число"); return; }
    return DB.setPlan(t.dataset.plan, S.month, n);
  }
  if (t.dataset.target) {
    const y = String(S.year), v = t.value.trim(), key = t.dataset.target;
    const cur = { ...(P().targets?.[y] || {}) };
    if (v === "") delete cur[key]; else { let n = parseNum(v); if (isNaN(n)) return toast("Введите число"); if (key === "rate") n = n / 100; cur[key] = n; }
    return DB.updateProf({ targets: { ...P().targets, [y]: cur } });
  }
  if (t.dataset.catName) {
    const name = t.value.trim(); if (!name) return render();
    return DB.updateProf({ cats: P().cats.map((c) => (c.id === t.dataset.catName ? { ...c, name } : c)) });
  }
  if (t.id === "jf-cat") { S.jf.cat = t.value; return render(); }
  if (t.id === "import-file" && t.files[0]) return importFile(t.files[0]);
});
document.addEventListener("input", (e) => {
  if (e.target.id === "jf-q") { S.jf.q = e.target.value; clearTimeout(S._qt); S._qt = setTimeout(() => { const pos = e.target.selectionStart; render(); const q = $("#jf-q"); q.focus(); q.setSelectionRange(pos, pos); }, 250); }
});
document.addEventListener("submit", (e) => {
  const f = e.target.closest("[data-addcat]"); if (!f) return;
  e.preventDefault();
  const name = f.querySelector("input").value.trim(); if (!name) return;
  DB.updateProf({ cats: [...P().cats, { id: uid(), name, type: f.dataset.addcat }] });
});
document.addEventListener("keydown", (e) => {
  if (e.key === "Enter" && e.target.classList?.contains("plan-inp")) {
    e.preventDefault();
    const all = $$(".plan-inp"), i = all.indexOf(e.target);
    (all[i + 1] || e.target).focus();
    if (!all[i + 1]) e.target.blur();
  }
});

/* =====================================================================
   Demo mode (only on localhost, ?demo) — for checking the interface
   ===================================================================== */
function demoProfile(email) {
  const p = defaultProfile(email); const mk = mkOf(today());
  const set = (name, v) => { const c = p.cats.find((x) => x.name === name); if (c) p.plan[c.id] = { [mk]: v }; };
  set("Зарплата", 120000); set("Продукты", 25000); set("Кафе и рестораны", 8000); set("Транспорт / такси", 6000);
  set("Жильё и коммуналка", 12000); set("Связь и интернет", 1500); set("Красота", 4000); set("Развлечения и хобби", 5000);
  p.plan._save = { [mk]: 20000 };
  p.accs[1].start = 30000; p.accs[2].limit = 100000; p.accs[0].start = 5000;
  p.goals = [{ id: uid(), name: "Подушка безопасности", amount: 300000, deadline: `${Number(mk.slice(0, 4)) + 1}-12-31`, acc: p.accs[3].id }];
  p.targets = { [mk.slice(0, 4)]: { income: 1440000, expense: 1000000, save: 240000, rate: 0.15 } };
  return p;
}
function demoMonths(p) {
  const mk = mkOf(today()), d = (n) => `${mk}-${pad(Math.min(n, Number(today().slice(8, 10))))}`;
  const c = (name) => p.cats.find((x) => x.name === name).id;
  const ops = [
    { k: "in", c: c("Зарплата"), a: 120000, acc: p.accs[1].id, d: d(1) },
    { k: "out", c: c("Продукты"), a: 21450, acc: p.accs[1].id, d: d(3), n: "Пятёрочка" },
    { k: "out", c: c("Кафе и рестораны"), a: 9200, acc: p.accs[2].id, d: d(5) },
    { k: "out", c: c("Транспорт / такси"), a: 2300, acc: p.accs[0].id, d: d(6) },
    { k: "out", c: c("Жильё и коммуналка"), a: 11800, acc: p.accs[1].id, d: d(7) },
    { k: "tr", a: 20000, acc: p.accs[1].id, to: p.accs[3].id, d: d(2), n: "в подушку" },
  ];
  const m = { [mk]: { ops: {} } };
  ops.forEach((o, i) => { o.id = "d" + i; o.t = i; o.n ||= ""; m[mk].ops[o.id] = o; });
  return m;
}

/* =====================================================================
   Boot
   ===================================================================== */
setupAuthUI();
const isLocal = ["localhost", "127.0.0.1"].includes(location.hostname);
if (isLocal && new URLSearchParams(location.search).has("demo")) {
  S.demo = true; showScreen("screen-auth");
  authMsg("Демо-режим (только на этом компьютере): любая кнопка входа откроет приложение с примером данных. Ничего не сохраняется.");
} else {
  initFirebase().catch((e) => { showScreen("screen-auth"); authMsg("Ошибка запуска: " + esc(e.message), true); });
}
if ("serviceWorker" in navigator && !isLocal) navigator.serviceWorker.register("sw.js").catch(() => {});
