import { initializeApp, deleteApp } from "firebase/app";
import {
  getAuth, initializeAuth, signInWithEmailAndPassword, createUserWithEmailAndPassword,
  signOut, onAuthStateChanged, updatePassword, reauthenticateWithCredential,
  EmailAuthProvider, indexedDBLocalPersistence, browserLocalPersistence, inMemoryPersistence
} from "firebase/auth";
import {
  initializeFirestore, memoryLocalCache,
  doc, getDoc, getDocs, setDoc, updateDoc, collection, onSnapshot, query,
  where, orderBy, writeBatch, deleteField
} from "firebase/firestore";
import * as XLSX from "xlsx";
import { Capacitor } from "@capacitor/core";
import { Filesystem, Directory } from "@capacitor/filesystem";
import { Share } from "@capacitor/share";
import { firebaseConfig, EMAIL_DOMAIN } from "./firebase-config.js";

/* ------------------------------------------------------------------ */
/*  Kurulum                                                            */
/* ------------------------------------------------------------------ */
const CONFIG_OK = !String(firebaseConfig.apiKey).startsWith("BURAYA");
let app, auth, db;
if (CONFIG_OK) {
  app = initializeApp(firebaseConfig);
  // Telefon içi tarayıcılarda (APK ve iPhone) takılmaması için ek pencere açmayan giriş ayarı
  auth = initializeAuth(app, { persistence: [indexedDBLocalPersistence, browserLocalPersistence, inMemoryPersistence] });
}

// Projede hangi Firestore veritabanının olduğunu bulur: "(default)" ya da "default"
async function probeDb(id) {
  const url = `https://firestore.googleapis.com/v1/projects/${firebaseConfig.projectId}/databases/${encodeURIComponent(id)}/documents/meta/setup?key=${firebaseConfig.apiKey}`;
  try {
    const r = await withTimeout(fetch(url), 10000);
    if (r.ok) return { ok: true };
    const j = await r.json().catch(() => ({}));
    const msg = j?.error?.message || `HTTP ${r.status}`;
    // Belge yok (404 NOT_FOUND) ama veritabanı var -> uygun
    if (r.status === 404 && !/does not exist/i.test(msg)) return { ok: true };
    return { ok: false, msg };
  } catch (e) { return { ok: false, msg: e.message || String(e) }; }
}
async function pickDatabase() {
  const a = await probeDb("(default)");
  if (a.ok) return { id: "(default)" };
  const b = await probeDb("default");
  if (b.ok) return { id: "default" };
  return { error: a.msg + (b.msg && b.msg !== a.msg ? " | " + b.msg : "") };
}

const TERMS_TEXT = `Koton Depo uygulamasına hoş geldiniz.

• Bu hesap yalnızca size aittir. Kullanıcı adınız ve şifrenizle yapılan tüm kayıtlar sizin adınıza, tarih ve saatiyle birlikte kaydedilir.
• Şifrenizi kimseyle paylaşmayın, bir yere yazıp açıkta bırakmayın. Şifrenizin başkası tarafından kullanılmasından doğacak tüm sorumluluk size aittir.
• Girdiğiniz bilgilerin doğruluğundan siz sorumlusunuz. Hatalı giriş fark ettiğinizde düzeltin veya yöneticinize bildirin.
• Uygulamadaki veriler şirket içi kullanım içindir; ekran görüntüsü alarak ya da başka yollarla üçüncü kişilerle paylaşmayın.
• İşiniz bittiğinde, özellikle ortak kullanılan cihazlarda "Çıkış" yapmayı unutmayın.

Devam ederek bu kuralları okuduğunuzu ve kabul ettiğinizi onaylarsınız.`;

const DEFAULT_CATEGORIES = [
  { name: "Sevkiyat ve Satış", scope: "ortak", sheet: 1, fields: [
    ["Bugün gelen sevkiyat (adet)", "number"], ["Mal kabulü yapılan sevkiyat (adet)", "number"],
    ["Satış adedi", "number"], ["Bugün gelen transfer (adet)", "number"]] },
  { name: "Alarmlanacak Koli", scope: "ortak", sheet: 2, fields: [
    ["Kadın", "number"], ["Erkek", "number"], ["Çocuk", "number"]] },
  { name: "Hazır Alarm Yapılmış Koli", scope: "ortak", sheet: 2, fields: [
    ["Kadın", "number"], ["Erkek", "number"], ["Çocuk", "number"]] },
  { name: "Aksesuar ve Bijuteri", scope: "ortak", sheet: 2, fields: [
    ["Aksesuar (koli)", "number"], ["Bijuteri (koli)", "number"]] },
  { name: "Personel Günlük Rapor", scope: "personel", sheet: 3, fields: [
    ["Çalışma saati", "number"], ["Hedef koli sayısı", "number"],
    ["Alarm yapılan koli sayısı", "number"], ["Ek yapılan işler", "text"]] }
];

/* ------------------------------------------------------------------ */
/*  Yardımcılar                                                        */
/* ------------------------------------------------------------------ */
const $app = document.getElementById("app");
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) =>
  ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const rid = (p = "f") => p + "_" + Math.random().toString(36).slice(2, 9);
const TZ = "Europe/Istanbul";
const dayKey = (d = new Date()) => d.toLocaleDateString("sv-SE", { timeZone: TZ });
const timeStr = (ms) => ms ? new Date(ms).toLocaleTimeString("tr-TR", { timeZone: TZ, hour: "2-digit", minute: "2-digit" }) : "";
const dateTimeStr = (ms) => ms ? new Date(ms).toLocaleString("tr-TR", { timeZone: TZ, day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit", second: "2-digit" }) : "";
const prettyDate = (k) => {
  const [y, m, d] = k.split("-").map(Number);
  return new Date(Date.UTC(y, m - 1, d, 12)).toLocaleDateString("tr-TR", { timeZone: "UTC", weekday: "long", day: "numeric", month: "long", year: "numeric" });
};
const addDays = (k, n) => {
  const [y, m, d] = k.split("-").map(Number);
  const t = new Date(Date.UTC(y, m - 1, d + n, 12));
  return t.toISOString().slice(0, 10);
};
const normUser = (s) => String(s || "").trim().toLocaleLowerCase("tr-TR")
  .replace(/ç/g, "c").replace(/ğ/g, "g").replace(/ı/g, "i").replace(/ö/g, "o")
  .replace(/ş/g, "s").replace(/ü/g, "u").replace(/\s+/g, ".").replace(/[^a-z0-9._-]/g, "");
const emailFor = (u, n = 0) => `${u}${n ? "." + n : ""}@${EMAIL_DOMAIN}`;

const withTimeout = (p, ms = 12000) => Promise.race([p,
  new Promise((_, r) => setTimeout(() => r({ code: "timeout", message: "Sunucu yanıt vermedi (zaman aşımı)." }), ms))]);

function renderFatal(title, detail) {
  $app.innerHTML = `<main class="wrap center">
    <div class="logo-big">KOTON<br>DEPO</div>
    <div class="card"><h2>${esc(title)}</h2><p class="muted small">${esc(detail)}</p>
    <button class="btn" onclick="location.reload()">Tekrar dene</button></div></main>`;
}
window.addEventListener("error", (e) => { if (!S.profile) renderFatal("Uygulama başlatılamadı", e.message || String(e.error)); });
window.addEventListener("unhandledrejection", (e) => { if (!S.profile && !S.started) renderFatal("Uygulama başlatılamadı", e.reason?.code || e.reason?.message || String(e.reason)); });

function toast(msg, isErr = false) {
  const t = document.createElement("div");
  t.className = "toast" + (isErr ? " err" : "");
  t.textContent = msg;
  document.body.appendChild(t);
  setTimeout(() => t.classList.add("show"), 10);
  setTimeout(() => { t.classList.remove("show"); setTimeout(() => t.remove(), 300); }, 2600);
}
function errMsg(e) {
  const c = e?.code || "";
  if (c.includes("invalid-credential") || c.includes("wrong-password") || c.includes("user-not-found")) return "Kullanıcı adı veya şifre hatalı.";
  if (c.includes("too-many-requests")) return "Çok fazla deneme yapıldı. Biraz bekleyip tekrar deneyin.";
  if (c.includes("weak-password")) return "Şifre en az 6 karakter olmalı.";
  if (c.includes("email-already-in-use")) return "Bu kullanıcı adı zaten kullanılıyor.";
  if (c.includes("network")) return "İnternet bağlantısı yok.";
  if (c.includes("permission-denied")) return "Bu işlem için yetkiniz yok.";
  return e?.message || "Bir hata oluştu.";
}

/* ------------------------------------------------------------------ */
/*  Durum                                                              */
/* ------------------------------------------------------------------ */
const S = {
  user: null, profile: null, categories: [], users: [],
  route: "home", params: {}, unsubs: [], today: dayKey(), loginPw: null
};
const isAdmin = () => S.profile?.role === "admin";
const clearSubs = () => { S.unsubs.forEach((u) => u()); S.unsubs = []; };
const catsBy = (scope) => S.categories.filter((c) => c.active !== false && c.scope === scope)
  .sort((a, b) => (a.order ?? 0) - (b.order ?? 0));

function go(route, params = {}) {
  S.route = route; S.params = params;
  history.replaceState(null, "", "#" + route);
  render();
  window.scrollTo(0, 0);
}

// Gece 00:00'da yeni güne geç (liste sıfırlanır)
setInterval(() => {
  const k = dayKey();
  if (k !== S.today) {
    S.today = k;
    if (S.profile && ["ortak", "mine", "home"].includes(S.route)) { toast("Yeni gün başladı, liste sıfırlandı."); render(); }
  }
}, 30000);

/* ------------------------------------------------------------------ */
/*  Çerçeve                                                            */
/* ------------------------------------------------------------------ */
function shell(title, body, { back = true } = {}) {
  const who = S.profile ? (isAdmin() ? "Yönetici" : S.profile.name) : "";
  $app.innerHTML = `
    <header class="top">
      ${back ? `<button class="icon" data-go="home" aria-label="Geri">←</button>` : `<span class="brand">KOTON DEPO</span>`}
      <div class="ttl">${back ? esc(title) : ""}</div>
      ${S.profile ? `<button class="who" data-act="menu">${esc(who)} ▾</button>` : ""}
    </header>
    <main class="wrap">${body}</main>`;
}

document.addEventListener("click", (e) => {
  const g = e.target.closest("[data-go]");
  if (g) { e.preventDefault(); go(g.dataset.go, { ...g.dataset }); return; }
  const a = e.target.closest("[data-act='menu']");
  if (a) openMenu();
});

function openMenu() {
  const m = document.createElement("div");
  m.className = "sheet-bg";
  m.innerHTML = `<div class="sheet">
    <div class="sheet-h">${esc(S.profile.name)}<small>@${esc(S.profile.username)} · ${isAdmin() ? "Yönetici" : "Personel"}</small></div>
    <button class="btn ghost" data-m="pw">Şifremi değiştir</button>
    <button class="btn" data-m="out">Çıkış yap</button>
    <button class="btn ghost" data-m="close">Kapat</button></div>`;
  document.body.appendChild(m);
  m.addEventListener("click", async (e) => {
    const b = e.target.closest("[data-m]");
    if (e.target === m || b?.dataset.m === "close") m.remove();
    if (b?.dataset.m === "out") { m.remove(); clearSubs(); history.replaceState(null, "", "#"); S.route = "home"; await signOut(auth); }
    if (b?.dataset.m === "pw") { m.remove(); renderChangePw(false); }
  });
}

/* ------------------------------------------------------------------ */
/*  Giriş / kurulum                                                    */
/* ------------------------------------------------------------------ */
function renderNoConfig() {
  $app.innerHTML = `<main class="wrap center">
    <div class="logo-big">KOTON<br>DEPO</div>
    <p class="muted">Uygulama henüz Firebase'e bağlanmadı.<br>src/firebase-config.js dosyasına Firebase ayarlarını ekleyin.</p></main>`;
}

async function renderLogin() {
  let needsSetup = false;
  try { needsSetup = !(await withTimeout(getDoc(doc(db, "meta", "setup")))).exists(); }
  catch (e) {
    return renderFatal("Sunucuya bağlanılamadı", `İnternet bağlantınızı kontrol edip tekrar deneyin. (Kod: ${e.code || e.message})`);
  }
  S.started = true;
  if (needsSetup) return renderSetup();
  $app.innerHTML = `<main class="wrap center">
    <div class="logo-big">KOTON<br>DEPO</div>
    <form id="f" class="card form">
      <label>Kullanıcı adı<input name="u" autocomplete="username" autocapitalize="none" required></label>
      <label>Şifre<input name="p" type="password" autocomplete="current-password" required></label>
      <button class="btn">Giriş yap</button>
    </form>
    <p class="muted small">Şifrenizi unuttuysanız yöneticinize başvurun.</p></main>`;
  document.getElementById("f").onsubmit = async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    const u = normUser(fd.get("u")), p = fd.get("p");
    const btn = e.target.querySelector("button"); btn.disabled = true; btn.textContent = "Giriş yapılıyor…";
    try {
      const un = await withTimeout(getDoc(doc(db, "usernames", u)));
      if (!un.exists() || un.data().active === false) throw { code: "invalid-credential" };
      S.loginPw = p;
      await signInWithEmailAndPassword(auth, un.data().email, p);
    } catch (err) {
      toast(errMsg(err), true); btn.disabled = false; btn.textContent = "Giriş yap";
    }
  };
}

function renderSetup() {
  $app.innerHTML = `<main class="wrap center">
    <div class="logo-big">KOTON<br>DEPO</div>
    <form id="f" class="card form">
      <h2>İlk kurulum</h2>
      <p class="muted small">Uygulamanın tek yönetici hesabını oluşturun. Bu ekran yalnızca bir kez görünür.</p>
      <label>Yönetici adı soyadı<input name="n" required></label>
      <label>Kullanıcı adı<input name="u" autocapitalize="none" required></label>
      <label>Şifre (en az 6 karakter)<input name="p" type="password" minlength="6" required></label>
      <button class="btn">Yönetici hesabını oluştur</button>
    </form></main>`;
  document.getElementById("f").onsubmit = async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    const name = fd.get("n").trim(), u = normUser(fd.get("u")), p = fd.get("p");
    if (!u) return toast("Geçerli bir kullanıcı adı girin.", true);
    const btn = e.target.querySelector("button"); btn.disabled = true;
    S.settingUp = true;
    try {
      const email = emailFor(u);
      const cred = await createUserWithEmailAndPassword(auth, email, p);
      const uid = cred.user.uid;
      const b = writeBatch(db);
      b.set(doc(db, "users", uid), { username: u, name, role: "admin", active: true, mustChangePassword: false, acceptedTerms: false, email, createdAt: Date.now() });
      b.set(doc(db, "usernames", u), { uid, email, active: true });
      b.set(doc(db, "meta", "setup"), { at: Date.now(), by: uid });
      await b.commit();
      const b2 = writeBatch(db);
      DEFAULT_CATEGORIES.forEach((c, i) => {
        b2.set(doc(db, "categories", rid("c")), {
          name: c.name, scope: c.scope, sheet: c.sheet, order: i, active: true,
          fields: c.fields.map(([label, type]) => ({ id: rid(), label, type }))
        });
      });
      await b2.commit();
      S.settingUp = false;
      S.loginPw = p;
      handleAuth(auth.currentUser);
    } catch (err) {
      S.settingUp = false;
      toast(errMsg(err), true); btn.disabled = false;
      if (auth.currentUser) signOut(auth);
    }
  };
}

function renderFirstLogin() {
  const needPw = S.profile.mustChangePassword;
  $app.innerHTML = `<main class="wrap">
    <div class="brand-row"><span class="brand">KOTON DEPO</span></div>
    <div class="card"><h2>Bilgilendirme</h2><div class="terms">${esc(TERMS_TEXT)}</div></div>
    <form id="f" class="card form">
      ${needPw ? `<h2>Yeni şifre belirleyin</h2>
        <p class="muted small">Yöneticinin verdiği geçici şifreyi değiştirmeniz gerekiyor.</p>
        ${!S.loginPw ? `<label>Geçici şifre<input name="p0" type="password" required></label>` : ""}
        <label>Yeni şifre<input name="p1" type="password" minlength="6" required></label>
        <label>Yeni şifre (tekrar)<input name="p2" type="password" minlength="6" required></label>` : ""}
      <label class="check"><input type="checkbox" name="ok" required> Okudum, anladım ve kabul ediyorum.</label>
      <button class="btn">Devam et</button>
      <button type="button" class="btn ghost" id="out">Çıkış</button>
    </form></main>`;
  document.getElementById("out").onclick = () => signOut(auth);
  document.getElementById("f").onsubmit = async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    const btn = e.target.querySelector(".btn"); btn.disabled = true;
    try {
      if (needPw) {
        const p1 = fd.get("p1"), p2 = fd.get("p2");
        if (p1 !== p2) throw new Error("Şifreler aynı değil.");
        const old = S.loginPw || fd.get("p0");
        if (p1 === old) throw new Error("Yeni şifre geçici şifreyle aynı olamaz.");
        await changePassword(p1, old);
      }
      const upd = { acceptedTerms: true, acceptedAt: Date.now(), mustChangePassword: false };
      await updateDoc(doc(db, "users", S.user.uid), upd);
      Object.assign(S.profile, upd);
      go("home");
    } catch (err) { toast(errMsg(err), true); btn.disabled = false; }
  };
}

async function changePassword(newPw, oldPw) {
  try { await updatePassword(auth.currentUser, newPw); }
  catch (err) {
    const old = oldPw || S.loginPw;
    if (err.code === "auth/requires-recent-login" && old) {
      await reauthenticateWithCredential(auth.currentUser, EmailAuthProvider.credential(auth.currentUser.email, old));
      await updatePassword(auth.currentUser, newPw);
    } else throw err;
  }
}

function renderChangePw() {
  shell("Şifre değiştir", `<form id="f" class="card form">
    <label>Mevcut şifre<input name="o" type="password" required></label>
    <label>Yeni şifre<input name="p1" type="password" minlength="6" required></label>
    <label>Yeni şifre (tekrar)<input name="p2" type="password" minlength="6" required></label>
    <button class="btn">Kaydet</button></form>`);
  document.getElementById("f").onsubmit = async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    if (fd.get("p1") !== fd.get("p2")) return toast("Şifreler aynı değil.", true);
    try {
      await reauthenticateWithCredential(auth.currentUser, EmailAuthProvider.credential(auth.currentUser.email, fd.get("o")));
      await updatePassword(auth.currentUser, fd.get("p1"));
      toast("Şifreniz değiştirildi."); go("home");
    } catch (err) { toast(errMsg(err), true); }
  };
}

/* ------------------------------------------------------------------ */
/*  Ana sayfa                                                          */
/* ------------------------------------------------------------------ */
function renderHome() {
  const admin = isAdmin();
  shell("", `
    <section class="hello">
      <div class="muted small">${esc(prettyDate(S.today))}</div>
      <h1>Merhaba, ${esc(S.profile.name.split(" ")[0])}</h1>
      <div class="muted small">${admin ? "Yönetici paneli" : "Bugünkü kayıtlarınızı girin. Liste her gece 00:00'da sıfırlanır."}</div>
    </section>
    <div class="tiles">
      <button class="tile" data-go="ortak"><b>Ortak Alan</b><span>Sevkiyat, satış, alarm ve koli sayıları</span></button>
      ${!admin ? `<button class="tile dark" data-go="mine"><b>Benim Alanım</b><span>${esc(S.profile.name)} · çalışma saati, hedef, yapılan işler</span></button>` : ""}
    </div>
    ${admin ? `<h3 class="sec">Yönetici menüsü</h3>
    <div class="tiles">
      <button class="tile dark" data-go="report"><b>Raporlar ve Excel</b><span>Günlük liste, geçmiş günler, Excel indir</span></button>
      <button class="tile" data-go="staffpick"><b>Personel Alanları</b><span>Personelin bugünkü girişleri</span></button>
      <button class="tile" data-go="cats"><b>Kategoriler</b><span>Başlık ekle, düzenle, sırala</span></button>
      <button class="tile" data-go="users"><b>Kullanıcılar</b><span>Personel ekle, şifre sıfırla, pasif yap</span></button>
      <button class="tile" data-go="logs"><b>Hareketler</b><span>Kim, ne zaman, neyi değiştirdi</span></button>
    </div>` : ""}`, { back: false });
}

/* ------------------------------------------------------------------ */
/*  Veri giriş formları                                                */
/* ------------------------------------------------------------------ */
function fieldInput(f, val) {
  if (f.type === "text")
    return `<textarea name="${f.id}" rows="3" placeholder="Yazın…">${esc(val ?? "")}</textarea>`;
  return `<input name="${f.id}" type="number" inputmode="decimal" step="any" min="0" value="${val ?? ""}" placeholder="0">`;
}
const parseVal = (f, raw) => {
  const s = String(raw ?? "").trim();
  if (s === "") return null;
  if (f.type === "text") return s;
  const n = Number(s.replace(",", "."));
  return Number.isFinite(n) ? n : null;
};

function writeLogs(batch, date, area, cat, changes, target) {
  changes.forEach(({ f, oldV, newV }) => {
    batch.set(doc(collection(db, "logs")), {
      date, ts: Date.now(), uid: S.user.uid, username: S.profile.username, name: S.profile.name,
      area, target: target || "", category: cat.name, field: f.label,
      oldValue: oldV ?? null, newValue: newV ?? null
    });
  });
}

// ORTAK ALAN
function renderOrtak() {
  const date = S.params.date || S.today;
  const editable = date === S.today || isAdmin();
  const cats = catsBy("ortak");
  shell("Ortak Alan", `<div class="datebar">${esc(prettyDate(date))}${date !== S.today ? ` <span class="tag">geçmiş gün</span>` : ""}</div><div id="body"><div class="spin"></div></div>`);
  const ref = doc(db, "days", date);
  const draw = (data) => {
    const vals = data?.values || {};
    document.getElementById("body").innerHTML = cats.length ? cats.map((c) => `
      <form class="card form cat" data-cat="${c.id}">
        <h2>${esc(c.name)}</h2>
        ${c.fields.map((f) => {
          const v = vals[f.id];
          return `<label>${esc(f.label)}${fieldInput(f, v?.v)}
            ${v ? `<small class="by">✎ ${esc(v.byName)} · ${timeStr(v.at)}</small>` : ""}</label>`;
        }).join("")}
        ${editable ? `<button class="btn">Kaydet</button>` : ""}
      </form>`).join("") : `<p class="muted">Henüz ortak kategori yok.</p>`;
    if (!editable) document.querySelectorAll("#body input,#body textarea").forEach((i) => (i.disabled = true));
    document.querySelectorAll("form.cat").forEach((frm) => (frm.onsubmit = async (e) => {
      e.preventDefault();
      const cat = cats.find((c) => c.id === frm.dataset.cat);
      const fd = new FormData(frm);
      const changes = [];
      const upd = {};
      cat.fields.forEach((f) => {
        const newV = parseVal(f, fd.get(f.id));
        const oldV = vals[f.id]?.v ?? null;
        if (newV !== oldV) {
          changes.push({ f, oldV, newV });
          upd[f.id] = newV === null ? deleteField()
            : { v: newV, by: S.profile.username, byName: S.profile.name, at: Date.now() };
        }
      });
      if (!changes.length) return toast("Değişiklik yok.");
      const b = writeBatch(db);
      b.set(ref, { date, values: upd, updatedAt: Date.now() }, { merge: true });
      writeLogs(b, date, "ortak", cat, changes);
      document.activeElement?.blur?.();
      try { await b.commit(); toast("Kaydedildi ✓"); } catch (err) { toast(errMsg(err), true); }
    }));
  };
  let first = true;
  S.unsubs.push(onSnapshot(ref, (snap) => {
    // kullanıcı yazarken formu ezmemek için sadece ilk yüklemede / kayıttan sonra çiz
    const focused = document.activeElement?.closest?.("form.cat");
    if (first || !focused) draw(snap.data());
    first = false;
  }, (err) => toast(errMsg(err), true)));
}

// PERSONEL ALANI
function renderStaffArea() {
  const date = S.params.date || S.today;
  const username = S.params.u || S.profile.username;
  const person = S.users.find((x) => x.username === username) || S.profile;
  const own = username === S.profile.username;
  const editable = (own && date === S.today) || isAdmin();
  const cats = catsBy("personel");
  shell(own ? "Benim Alanım" : person.name, `
    <div class="datebar">${esc(person.name)} · ${esc(prettyDate(date))}</div>
    <div id="body"><div class="spin"></div></div>`);
  const ref = doc(db, "days", date, "staff", username);
  const draw = (data) => {
    const vals = data?.values || {};
    document.getElementById("body").innerHTML = cats.map((c) => `
      <form class="card form cat" data-cat="${c.id}">
        <h2>${esc(c.name)}</h2>
        ${c.fields.map((f) => `<label>${esc(f.label)}${fieldInput(f, vals[f.id])}</label>`).join("")}
        ${data?.updatedAt ? `<small class="by">Son kayıt: ${esc(data.updatedByName || "")} · ${dateTimeStr(data.updatedAt)}</small>` : ""}
        ${editable ? `<button class="btn">Kaydet</button>` : ""}
      </form>`).join("") || `<p class="muted">Henüz personel kategorisi yok.</p>`;
    if (!editable) document.querySelectorAll("#body input,#body textarea").forEach((i) => (i.disabled = true));
    document.querySelectorAll("form.cat").forEach((frm) => (frm.onsubmit = async (e) => {
      e.preventDefault();
      const cat = cats.find((c) => c.id === frm.dataset.cat);
      const fd = new FormData(frm);
      const changes = [], upd = {};
      cat.fields.forEach((f) => {
        const newV = parseVal(f, fd.get(f.id));
        const oldV = vals[f.id] ?? null;
        if (newV !== oldV) { changes.push({ f, oldV, newV }); upd[f.id] = newV === null ? deleteField() : newV; }
      });
      if (!changes.length) return toast("Değişiklik yok.");
      const b = writeBatch(db);
      b.set(ref, { username, name: person.name, date, values: upd, updatedAt: Date.now(),
        updatedBy: S.profile.username, updatedByName: S.profile.name }, { merge: true });
      writeLogs(b, date, "personel", cat, changes, person.name);
      document.activeElement?.blur?.();
      try { await b.commit(); toast("Kaydedildi ✓"); } catch (err) { toast(errMsg(err), true); }
    }));
  };
  let first = true;
  S.unsubs.push(onSnapshot(ref, (snap) => {
    const focused = document.activeElement?.closest?.("form.cat");
    if (first || !focused) draw(snap.data());
    first = false;
  }, (err) => toast(errMsg(err), true)));
}

/* ------------------------------------------------------------------ */
/*  Yönetici: personel seçimi                                          */
/* ------------------------------------------------------------------ */
function renderStaffPick() {
  const staff = S.users.filter((u) => u.role !== "admin" && u.active !== false);
  shell("Personel Alanları", `
    <div class="datebar">${esc(prettyDate(S.today))}</div>
    <div class="list">${staff.map((u) => `
      <button class="row" data-go="mine" data-u="${esc(u.username)}"><b>${esc(u.name)}</b><span>@${esc(u.username)} ›</span></button>`).join("")
      || `<p class="muted">Henüz personel yok. Kullanıcılar menüsünden ekleyin.</p>`}</div>`);
}

/* ------------------------------------------------------------------ */
/*  Yönetici: Raporlar + Excel                                         */
/* ------------------------------------------------------------------ */
async function loadRange(from, to) {
  const dates = [];
  for (let d = from; d <= to && dates.length < 93; d = addDays(d, 1)) dates.push(d);
  const days = await Promise.all(dates.map(async (d) => {
    const [dayS, staffS] = await Promise.all([
      getDoc(doc(db, "days", d)), getDocs(collection(db, "days", d, "staff"))]);
    return { date: d, ortak: dayS.data()?.values || {}, staff: staffS.docs.map((x) => x.data()) };
  }));
  const logS = await getDocs(query(collection(db, "logs"), where("date", ">=", from), where("date", "<=", to), orderBy("date")));
  const logs = logS.docs.map((x) => x.data()).sort((a, b) => a.ts - b.ts);
  return { dates, days, logs };
}

function renderReport() {
  const date = S.params.date || S.today;
  shell("Raporlar ve Excel", `
    <div class="card form">
      <label>Gün seçin<input type="date" id="d" value="${date}" max="${S.today}"></label>
      <div class="row2">
        <button class="btn" id="xl1">Bu günü Excel indir</button>
        <button class="btn ghost" data-go="ortak" data-date="${date}">Ortak alanı aç</button>
      </div>
    </div>
    <div id="body"><div class="spin"></div></div>
    <div class="card form">
      <h2>Tarih aralığı Excel</h2>
      <div class="row2"><label>Başlangıç<input type="date" id="r1" value="${addDays(S.today, -6)}" max="${S.today}"></label>
      <label>Bitiş<input type="date" id="r2" value="${S.today}" max="${S.today}"></label></div>
      <button class="btn" id="xl2">Aralığı Excel indir</button>
      <small class="muted">En fazla 93 gün.</small>
    </div>`);
  document.getElementById("d").onchange = (e) => go("report", { date: e.target.value || S.today });
  document.getElementById("xl1").onclick = () => exportExcel(date, date);
  document.getElementById("xl2").onclick = () => {
    const a = document.getElementById("r1").value, b = document.getElementById("r2").value;
    if (!a || !b || a > b) return toast("Tarih aralığını kontrol edin.", true);
    exportExcel(a, b);
  };
  loadRange(date, date).then(({ days, logs }) => {
    const day = days[0];
    const oc = catsBy("ortak"), pc = catsBy("personel");
    const pFields = pc.flatMap((c) => c.fields);
    const staffUsers = S.users.filter((u) => u.role !== "admin");
    const staffRows = staffUsers.map((u) => ({ u, d: day.staff.find((s) => s.username === u.username) }))
      .filter((r) => r.d || r.u.active !== false);
    document.getElementById("body").innerHTML = `
      ${oc.map((c) => `<div class="card"><h2>${esc(c.name)}</h2><table class="tbl">
        ${c.fields.map((f) => { const v = day.ortak[f.id]; return `<tr><td>${esc(f.label)}</td>
          <td class="num">${v ? esc(v.v) : "–"}</td><td class="by">${v ? esc(v.byName) + " · " + timeStr(v.at) : ""}</td></tr>`; }).join("")}
      </table></div>`).join("")}
      <div class="card"><h2>Personel</h2><div class="scroll"><table class="tbl wide">
        <tr><th>Personel</th>${pFields.map((f) => `<th>${esc(f.label)}</th>`).join("")}<th>Son kayıt</th><th></th></tr>
        ${staffRows.map(({ u, d }) => `<tr><td><b>${esc(u.name)}</b></td>
          ${pFields.map((f) => `<td class="${f.type === "number" ? "num" : ""}">${esc(d?.values?.[f.id] ?? "–")}</td>`).join("")}
          <td class="by">${d?.updatedAt ? timeStr(d.updatedAt) : "girilmedi"}</td>
          <td><button class="mini" data-go="mine" data-u="${esc(u.username)}" data-date="${date}">Düzenle</button></td></tr>`).join("")}
      </table></div></div>
      <div class="card"><h2>Hareketler (${logs.length})</h2>${logsTable(logs.slice(-15).reverse())}
        <button class="btn ghost" data-go="logs" data-date="${date}">Tümünü gör</button></div>`;
  }).catch((err) => toast(errMsg(err), true));
}

const fmtV = (v) => (v === null || v === undefined || v === "" ? "–" : String(v));
function logsTable(logs) {
  if (!logs.length) return `<p class="muted small">Hareket yok.</p>`;
  return `<div class="list logs">${logs.map((l) => `<div class="log">
    <div><b>${esc(l.name)}</b> · ${esc(l.area === "ortak" ? "Ortak" : "Personel" + (l.target ? " (" + l.target + ")" : ""))}</div>
    <div>${esc(l.category)} › ${esc(l.field)}: <s>${esc(fmtV(l.oldValue))}</s> → <b>${esc(fmtV(l.newValue))}</b></div>
    <small class="by">${dateTimeStr(l.ts)}</small></div>`).join("")}</div>`;
}

async function exportExcel(from, to) {
  toast("Excel hazırlanıyor…");
  try {
    const { days, logs } = await loadRange(from, to);
    const wb = XLSX.utils.book_new();
    // Sayfa 1 ve 2: ortak kategoriler (her satır bir gün)
    [1, 2].forEach((sheetNo) => {
      const cats = catsBy("ortak").filter((c) => (c.sheet || 1) === sheetNo);
      const cols = cats.flatMap((c) => c.fields.map((f) => ({ c, f })));
      const head = ["Tarih", ...cols.map(({ c, f }) => `${c.name} - ${f.label}`), "Son giren", "Son giriş saati"];
      const rows = days.map((d) => {
        let last = null;
        const r = [d.date, ...cols.map(({ f }) => {
          const v = d.ortak[f.id];
          if (v && (!last || v.at > last.at)) last = v;
          return v ? v.v : "";
        })];
        r.push(last?.byName || "", last ? dateTimeStr(last.at) : "");
        return r;
      });
      const ws = XLSX.utils.aoa_to_sheet([head, ...rows]);
      ws["!cols"] = head.map((h) => ({ wch: Math.min(Math.max(String(h).length + 2, 12), 40) }));
      XLSX.utils.book_append_sheet(wb, ws, sheetNo === 1 ? "Sayfa 1 - Sevkiyat" : "Sayfa 2 - Koli Alarm");
    });
    // Sayfa 3: personel
    const pf = catsBy("personel").flatMap((c) => c.fields);
    const head3 = ["Tarih", "Personel", ...pf.map((f) => f.label), "Son kayıt"];
    const rows3 = [];
    days.forEach((d) => d.staff.sort((a, b) => a.name.localeCompare(b.name, "tr")).forEach((s) =>
      rows3.push([d.date, s.name, ...pf.map((f) => s.values?.[f.id] ?? ""), dateTimeStr(s.updatedAt)])));
    const ws3 = XLSX.utils.aoa_to_sheet([head3, ...rows3]);
    ws3["!cols"] = head3.map((h) => ({ wch: Math.min(Math.max(String(h).length + 2, 12), 40) }));
    XLSX.utils.book_append_sheet(wb, ws3, "Sayfa 3 - Personel");
    // Hareketler
    const head4 = ["Tarih-Saat", "Personel", "Alan", "Kategori", "Başlık", "Eski değer", "Yeni değer"];
    const rows4 = logs.map((l) => [dateTimeStr(l.ts), l.name, l.area === "ortak" ? "Ortak" : `Personel${l.target ? " (" + l.target + ")" : ""}`,
      l.category, l.field, l.oldValue ?? "", l.newValue ?? ""]);
    const ws4 = XLSX.utils.aoa_to_sheet([head4, ...rows4]);
    ws4["!cols"] = head4.map(() => ({ wch: 20 }));
    XLSX.utils.book_append_sheet(wb, ws4, "Hareketler");

    const name = `Koton_Depo_${from}${from !== to ? "_" + to : ""}.xlsx`;
    await saveWorkbook(wb, name);
  } catch (err) { toast(errMsg(err), true); }
}

async function saveWorkbook(wb, name) {
  if (Capacitor.isNativePlatform()) {
    const data = XLSX.write(wb, { bookType: "xlsx", type: "base64" });
    const res = await Filesystem.writeFile({ path: name, data, directory: Directory.Cache });
    await Share.share({ title: name, url: res.uri, dialogTitle: "Excel dosyasını paylaş / kaydet" });
    return;
  }
  const isIOS = /iPad|iPhone|iPod/.test(navigator.userAgent) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
  if (isIOS && navigator.canShare) {
    const arr = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    const file = new File([arr], name, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    if (navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file], title: name }); return; } catch (e) { if (e.name === "AbortError") return; }
    }
  }
  XLSX.writeFile(wb, name);
  toast("Excel indirildi ✓");
}

/* ------------------------------------------------------------------ */
/*  Yönetici: Hareketler                                               */
/* ------------------------------------------------------------------ */
function renderLogs() {
  const date = S.params.date || S.today;
  shell("Hareketler", `<div class="card form"><label>Gün<input type="date" id="d" value="${date}" max="${S.today}"></label></div>
    <div id="body"><div class="spin"></div></div>`);
  document.getElementById("d").onchange = (e) => go("logs", { date: e.target.value || S.today });
  getDocs(query(collection(db, "logs"), where("date", "==", date)))
    .then((s) => {
      const logs = s.docs.map((x) => x.data()).sort((a, b) => b.ts - a.ts);
      document.getElementById("body").innerHTML = `<div class="card">${logsTable(logs)}</div>`;
    }).catch((err) => toast(errMsg(err), true));
}

/* ------------------------------------------------------------------ */
/*  Yönetici: Kategoriler                                              */
/* ------------------------------------------------------------------ */
function renderCats() {
  const all = S.categories.filter((c) => c.active !== false).sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const group = (scope, title) => {
    const cs = all.filter((c) => c.scope === scope);
    return `<h3 class="sec">${title}</h3>${cs.map((c, i) => `
      <div class="card cat-item"><div class="ci-h"><div><b>${esc(c.name)}</b>
        <small class="muted">Excel: Sayfa ${c.sheet || (scope === "personel" ? 3 : 1)} · ${c.fields.length} başlık</small></div>
        <div class="ci-a"><button class="mini" data-mv="${c.id}" data-dir="-1" ${i === 0 ? "disabled" : ""}>↑</button>
        <button class="mini" data-mv="${c.id}" data-dir="1" ${i === cs.length - 1 ? "disabled" : ""}>↓</button>
        <button class="mini dark" data-go="catedit" data-id="${c.id}">Düzenle</button></div></div>
        <div class="chips">${c.fields.map((f) => `<span class="chip">${esc(f.label)}${f.type === "text" ? " (yazı)" : ""}</span>`).join("")}</div>
      </div>`).join("") || `<p class="muted small">Kategori yok.</p>`}`;
  };
  shell("Kategoriler", `
    <button class="btn" data-go="catedit" data-id="new">+ Yeni kategori</button>
    ${group("ortak", "Ortak alan kategorileri")}
    ${group("personel", "Personel alanı kategorileri")}`);
  document.querySelectorAll("[data-mv]").forEach((b) => (b.onclick = async () => {
    const c = all.find((x) => x.id === b.dataset.mv);
    const cs = all.filter((x) => x.scope === c.scope);
    const i = cs.indexOf(c), j = i + Number(b.dataset.dir);
    if (j < 0 || j >= cs.length) return;
    [cs[i], cs[j]] = [cs[j], cs[i]];
    const bt = writeBatch(db);
    cs.forEach((x, k) => bt.update(doc(db, "categories", x.id), { order: k }));
    await bt.commit();
  }));
}

function renderCatEdit() {
  const isNew = S.params.id === "new";
  const c = isNew ? { name: "", scope: "ortak", sheet: 1, fields: [{ id: rid(), label: "", type: "number" }] }
    : JSON.parse(JSON.stringify(S.categories.find((x) => x.id === S.params.id) || {}));
  if (!c.fields) return go("cats");
  shell(isNew ? "Yeni kategori" : "Kategori düzenle", `<form id="f" class="card form">
    <label>Kategori adı<input name="name" value="${esc(c.name)}" required></label>
    <label>Alan<select name="scope">
      <option value="ortak" ${c.scope === "ortak" ? "selected" : ""}>Ortak alan (herkes girer)</option>
      <option value="personel" ${c.scope === "personel" ? "selected" : ""}>Personel alanı (herkes kendi bilgisini girer)</option></select></label>
    <label>Excel sayfası<select name="sheet">
      ${[1, 2, 3].map((n) => `<option value="${n}" ${Number(c.sheet) === n ? "selected" : ""}>Sayfa ${n}</option>`).join("")}</select>
      <small class="muted">Personel alanı kategorileri her zaman Sayfa 3'e yazılır.</small></label>
    <h3 class="sec">Başlıklar</h3><div id="fl"></div>
    <button type="button" class="btn ghost" id="add">+ Başlık ekle</button>
    <button class="btn">Kaydet</button>
    ${!isNew ? `<button type="button" class="btn danger" id="del">Kategoriyi sil</button>` : ""}
  </form>`);
  const fl = document.getElementById("fl");
  const drawF = () => {
    fl.innerHTML = c.fields.map((f, i) => `<div class="frow">
      <input data-i="${i}" data-k="label" value="${esc(f.label)}" placeholder="Başlık adı" required>
      <select data-i="${i}" data-k="type"><option value="number" ${f.type === "number" ? "selected" : ""}>Sayı</option>
        <option value="text" ${f.type === "text" ? "selected" : ""}>Yazı</option></select>
      <button type="button" class="mini" data-up="${i}" ${i === 0 ? "disabled" : ""}>↑</button>
      <button type="button" class="mini danger" data-rm="${i}">✕</button></div>`).join("");
  };
  drawF();
  fl.addEventListener("input", (e) => { const t = e.target; if (t.dataset.k) c.fields[t.dataset.i][t.dataset.k] = t.value; });
  fl.addEventListener("change", (e) => { const t = e.target; if (t.dataset.k) c.fields[t.dataset.i][t.dataset.k] = t.value; });
  fl.addEventListener("click", (e) => {
    const rm = e.target.closest("[data-rm]"), up = e.target.closest("[data-up]");
    if (rm) { if (c.fields.length === 1) return toast("En az bir başlık olmalı.", true);
      if (!confirm("Bu başlık silinsin mi? Geçmiş kayıtlar Excel'de görünmez olur.")) return;
      c.fields.splice(+rm.dataset.rm, 1); drawF(); }
    if (up) { const i = +up.dataset.up; [c.fields[i - 1], c.fields[i]] = [c.fields[i], c.fields[i - 1]]; drawF(); }
  });
  document.getElementById("add").onclick = () => { c.fields.push({ id: rid(), label: "", type: "number" }); drawF(); fl.lastElementChild.querySelector("input").focus(); };
  document.getElementById("f").onsubmit = async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    const scope = fd.get("scope");
    const data = { name: fd.get("name").trim(), scope, sheet: scope === "personel" ? 3 : Number(fd.get("sheet")),
      active: true, fields: c.fields.map((f) => ({ id: f.id, label: f.label.trim(), type: f.type })).filter((f) => f.label) };
    if (!data.fields.length) return toast("En az bir başlık girin.", true);
    try {
      if (isNew) { data.order = S.categories.filter((x) => x.scope === scope).length; await setDoc(doc(db, "categories", rid("c")), data); }
      else await updateDoc(doc(db, "categories", S.params.id), data);
      toast("Kaydedildi ✓"); go("cats");
    } catch (err) { toast(errMsg(err), true); }
  };
  const del = document.getElementById("del");
  if (del) del.onclick = async () => {
    if (!confirm(`"${c.name}" kategorisi silinsin mi?`)) return;
    await updateDoc(doc(db, "categories", S.params.id), { active: false });
    toast("Silindi."); go("cats");
  };
}

/* ------------------------------------------------------------------ */
/*  Yönetici: Kullanıcılar                                             */
/* ------------------------------------------------------------------ */
async function createAuthUser(email, password) {
  // Yönetici oturumu kapanmasın diye ikinci bir Firebase örneği kullanılır
  const sec = initializeApp(firebaseConfig, "sec-" + Date.now());
  try {
    const a = initializeAuth(sec, { persistence: inMemoryPersistence });
    const cred = await createUserWithEmailAndPassword(a, email, password);
    await signOut(a);
    return cred.user.uid;
  } finally { await deleteApp(sec); }
}

function renderUsers() {
  const list = [...S.users].sort((a, b) => (a.role === "admin" ? -1 : 0) || a.name.localeCompare(b.name, "tr"));
  shell("Kullanıcılar", `
    <form id="f" class="card form"><h2>Yeni personel</h2>
      <label>Adı soyadı<input name="n" required></label>
      <label>Kullanıcı adı<input name="u" autocapitalize="none" required placeholder="ör. ayse.yilmaz"></label>
      <label>Geçici şifre (en az 6 karakter)<input name="p" minlength="6" required></label>
      <small class="muted">Personel ilk girişte bilgilendirme yazısını onaylayıp kendi şifresini belirler.</small>
      <button class="btn">Personeli ekle</button></form>
    <h3 class="sec">Tüm kullanıcılar (${list.length})</h3>
    <div class="list">${list.map((u) => `<div class="card urow ${u.active === false ? "off" : ""}">
      <div><b>${esc(u.name)}</b> <small class="muted">@${esc(u.username)}</small><br>
      <small class="muted">${u.role === "admin" ? "Yönetici" : "Personel"} · ${u.active === false ? "Pasif" : "Aktif"}${u.mustChangePassword ? " · ilk girişi bekliyor" : ""}</small></div>
      ${u.role !== "admin" ? `<div class="ci-a">
        <button class="mini" data-ren="${u.id}">Ad</button>
        ${u.active !== false ? `<button class="mini" data-rst="${u.id}">Şifre sıfırla</button>
        <button class="mini danger" data-off="${u.id}">Pasif yap</button>` : `<button class="mini dark" data-on="${u.id}">Aktif yap</button>`}
      </div>` : ""}</div>`).join("")}</div>`);

  document.getElementById("f").onsubmit = async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    const name = fd.get("n").trim(), u = normUser(fd.get("u")), p = fd.get("p");
    if (!u) return toast("Geçerli bir kullanıcı adı girin.", true);
    const btn = e.target.querySelector(".btn"); btn.disabled = true;
    try {
      if ((await getDoc(doc(db, "usernames", u))).exists()) throw { code: "email-already-in-use" };
      const email = emailFor(u);
      const uid = await createAuthUser(email, p);
      const b = writeBatch(db);
      b.set(doc(db, "users", uid), { username: u, name, role: "personel", active: true, mustChangePassword: true, acceptedTerms: false, email, createdAt: Date.now() });
      b.set(doc(db, "usernames", u), { uid, email, active: true });
      await b.commit();
      toast(`${name} eklendi ✓  Kullanıcı adı: ${u}`);
      e.target.reset();
    } catch (err) { toast(errMsg(err), true); }
    btn.disabled = false;
  };
  const byId = (id) => S.users.find((x) => x.id === id);
  document.querySelectorAll("[data-off],[data-on]").forEach((b) => (b.onclick = async () => {
    const u = byId(b.dataset.off || b.dataset.on), active = !!b.dataset.on;
    if (!active && !confirm(`${u.name} pasif yapılsın mı? Artık giriş yapamaz.`)) return;
    const bt = writeBatch(db);
    bt.update(doc(db, "users", u.id), { active });
    bt.update(doc(db, "usernames", u.username), { active });
    await bt.commit(); toast(active ? "Aktif yapıldı." : "Pasif yapıldı.");
  }));
  document.querySelectorAll("[data-ren]").forEach((b) => (b.onclick = async () => {
    const u = byId(b.dataset.ren);
    const n = prompt("Yeni ad soyad:", u.name);
    if (n && n.trim()) { await updateDoc(doc(db, "users", u.id), { name: n.trim() }); toast("Güncellendi."); }
  }));
  document.querySelectorAll("[data-rst]").forEach((b) => (b.onclick = async () => {
    const u = byId(b.dataset.rst);
    const p = prompt(`${u.name} için yeni geçici şifre (en az 6 karakter):`);
    if (!p) return;
    if (p.length < 6) return toast("Şifre en az 6 karakter olmalı.", true);
    try {
      // Yeni bir giriş hesabı açılır, eski hesap kapatılır. Kayıtlar kullanıcı adına bağlı olduğu için kaybolmaz.
      const n = (u.resetCount || 0) + 1;
      const email = emailFor(u.username, n);
      const uid = await createAuthUser(email, p);
      const bt = writeBatch(db);
      const { id, ...rest } = u;
      bt.set(doc(db, "users", uid), { ...rest, email, active: true, mustChangePassword: true, acceptedTerms: false, resetCount: n });
      bt.update(doc(db, "users", u.id), { active: false, replacedBy: uid, replaced: true });
      bt.set(doc(db, "usernames", u.username), { uid, email, active: true });
      await bt.commit();
      toast("Şifre sıfırlandı ✓ İlk girişte yenisini belirleyecek.");
    } catch (err) { toast(errMsg(err), true); }
  }));
}

/* ------------------------------------------------------------------ */
/*  Yönlendirme                                                        */
/* ------------------------------------------------------------------ */
function render() {
  clearSubs();
  attachGlobalSubs();
  if (!S.profile) return;
  if (!S.profile.acceptedTerms || S.profile.mustChangePassword) return renderFirstLogin();
  const adminOnly = ["report", "cats", "catedit", "users", "logs", "staffpick"];
  if (adminOnly.includes(S.route) && !isAdmin()) S.route = "home";
  ({
    home: renderHome, ortak: renderOrtak, mine: renderStaffArea, report: renderReport,
    cats: renderCats, catedit: renderCatEdit, users: renderUsers, logs: renderLogs, staffpick: renderStaffPick
  }[S.route] || renderHome)();
}

// Kategoriler ve kullanıcılar her ekranda canlı tutulur
let globalSubs = [];
function attachGlobalSubs() {
  if (globalSubs.length || !S.profile) return;
  globalSubs.push(onSnapshot(collection(db, "categories"), (s) => {
    const firstLoad = !S._catsLoaded; S._catsLoaded = true;
    S.categories = s.docs.map((d) => ({ id: d.id, ...d.data() }));
    if (firstLoad || S.route === "cats") render();
  }));
  globalSubs.push(onSnapshot(collection(db, "users"), (s) => {
    S.users = s.docs.map((d) => ({ id: d.id, ...d.data() })).filter((u) => !u.replaced);
    if (S.route === "users") render();
  }));
}
function detachGlobalSubs() { globalSubs.forEach((u) => u()); globalSubs = []; S._catsLoaded = false; }

/* ------------------------------------------------------------------ */
/*  Başlat                                                             */
/* ------------------------------------------------------------------ */
if (!CONFIG_OK) renderNoConfig();
else start();

async function start() {
  $app.innerHTML = `<main class="wrap center"><div class="logo-big">KOTON<br>DEPO</div><div class="spin"></div></main>`;
  const pick = await pickDatabase();
  if (pick.error) return renderFatal("Veritabanına bağlanılamadı", pick.error);
  db = initializeFirestore(app, { localCache: memoryLocalCache(), experimentalAutoDetectLongPolling: true }, pick.id);
  let authSeen = false;
  onAuthStateChanged(auth, (user) => { authSeen = true; if (!S.settingUp) handleAuth(user); });
  setTimeout(() => { if (!authSeen) renderFatal("Giriş servisi başlatılamadı", "İnternet bağlantınızı kontrol edip tekrar deneyin. (Kod: auth-timeout)"); }, 15000);
}

async function handleAuth(user) {
    clearSubs(); detachGlobalSubs();
    S.user = user; S.profile = null;
    if (!user) return renderLogin();
    try {
      const p = await withTimeout(getDoc(doc(db, "users", user.uid)));
      if (!p.exists() || p.data().active === false) {
        toast("Hesabınız pasif. Yöneticinize başvurun.", true);
        return signOut(auth);
      }
      S.profile = { id: user.uid, ...p.data() };
      updateDoc(doc(db, "users", user.uid), { lastLogin: Date.now() }).catch(() => {});
      const r = location.hash.slice(1);
      S.route = ["ortak", "mine", "report", "cats", "users", "logs", "staffpick"].includes(r) ? r : "home";
      render();
    } catch (err) { toast(errMsg(err), true); renderLogin(); }
}

if ("serviceWorker" in navigator && !Capacitor.isNativePlatform() && location.protocol === "https:") {
  navigator.serviceWorker.register("sw.js").catch(() => {});
}
