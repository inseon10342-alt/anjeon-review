/* Apps Script 저장소 연결: claude.ai 의 db/downloads 와 같은 모양으로 맞춘 어댑터 */
(function () {
  var TK = "gwanri.token", EK = "gwanri.email";
  function ls(k, v) { try { if (v === undefined) return localStorage.getItem(k); if (v === null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) {} return null; }
  function neterr(msg) { var e = new Error(msg || "네트워크 오류"); e.code = "unavailable"; return e; }
  async function call(fn, args) {
    var r; try { r = await fetch(window.API_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify({ fn: fn, args: args }) }); } catch (e) { throw neterr(); }
    var j; try { j = await r.json(); } catch (e) { throw neterr("서버 응답 오류"); }
    return j;
  }
  /* ---- 로그인 화면 ---- */
  var loginP = null;
  function login(msg) {
    if (loginP) return loginP;
    loginP = new Promise(function (res) {
      var el = document.createElement("div");
      el.style.cssText = "position:fixed;inset:0;z-index:99999;background:rgba(0,0,0,.55);display:flex;align-items:center;justify-content:center;padding:16px;font-family:inherit";
      el.innerHTML = '<div style="background:#fff;color:#111;border-radius:12px;padding:22px;width:100%;max-width:340px;box-shadow:0 10px 40px rgba(0,0,0,.3)">' +
        '<div style="font-weight:700;font-size:17px;margin-bottom:4px">안전관리계획서 검토관리</div><div id="lg-m" style="font-size:13px;color:#555;margin-bottom:12px">메일로 인증번호를 받거나, 관리자가 정해준 PIN을 입력하세요.</div>' +
        '<input id="lg-e" type="email" placeholder="이메일" autocomplete="email" style="width:100%;box-sizing:border-box;padding:10px;font-size:16px;margin-bottom:8px;border:1px solid #bbb;border-radius:8px;background:#fff;color:#111;color-scheme:light">' +
        '<button id="lg-s" style="width:100%;padding:10px;font-size:15px;border:0;border-radius:8px;background:#1d4ed8;color:#fff">인증번호 받기</button>' +
        '<div id="lg-c" style="margin-top:10px"><input id="lg-k" autocomplete="one-time-code" maxlength="40" placeholder="인증번호 또는 PIN" style="width:100%;box-sizing:border-box;padding:10px;font-size:16px;margin-bottom:8px;border:1px solid #bbb;border-radius:8px;background:#fff;color:#111;color-scheme:light">' +
        '<button id="lg-v" style="width:100%;padding:10px;font-size:15px;border:0;border-radius:8px;background:#111;color:#fff;-webkit-appearance:none">로그인</button></div></div>';
      document.body.appendChild(el);
      var $ = function (i) { return el.querySelector("#" + i); }, m = $("lg-m");
      if (msg) m.textContent = msg; $("lg-e").value = ls(EK) || "";
      $("lg-s").onclick = async function () {
        m.textContent = "보내는 중…";
        try { var r = await call("requestCode", [$("lg-e").value]); if (r.ok) { m.textContent = "메일로 받은 인증번호를 입력하세요."; $("lg-k").focus(); } else m.textContent = r.msg || "실패"; } catch (e) { m.textContent = "서버에 연결하지 못했습니다."; }
      };
      $("lg-v").onclick = async function () {
        m.textContent = "확인 중…";
        try {
          var r = await call("verifyCode", [$("lg-e").value, $("lg-k").value, navigator.userAgent.slice(0, 50)]);
          if (r.ok) { ls(TK, r.token); ls(EK, $("lg-e").value.trim()); el.remove(); loginP = null; res(); } else m.textContent = r.msg || "실패";
        } catch (e) { m.textContent = "서버에 연결하지 못했습니다."; }
      };
    });
    return loginP;
  }
  async function authed(fn, args) {
    for (var i = 0; i < 2; i++) {
      var tk = ls(TK); if (!tk) { await login(); tk = ls(TK); }
      var r = await call(fn, [tk].concat(args));
      if (r && r.code === "auth") { ls(TK, null); await login(r.msg); continue; }
      if (r && r.ok === false) { var e = new Error(r.msg || "저장 실패"); e.code = "server"; throw e; }
      return r;
    }
    throw new Error("로그인이 필요합니다.");
  }
  /* ---- db 어댑터 ---- */
  var cache = {}, PEND = [], listeners = [], ver = "", started = false, loaded = false, USER = null;
  function applied(col) {
    var m = new Map(); var c = cache[col] || new Map(); c.forEach(function (v, k) { m.set(k, v); });
    PEND.forEach(function (p) { if (p.col !== col) return; if (p.op === "delete") m.delete(p.id); else m.set(p.id, p.op === "update" ? Object.assign({}, m.get(p.id) || {}, p.data) : p.data); });
    return m;
  }
  function emit() {
    if (!loaded) return;
    listeners.forEach(function (l) {
      var m = applied(l.col), docs = [];
      m.forEach(function (v, k) { docs.push({ id: k, data: function () { return JSON.parse(JSON.stringify(v)); } }); });
      if (l.desc) docs.sort(function (a, b) { return (b.data().createdAt || 0) - (a.data().createdAt || 0); });
      l.cb({ docs: docs });
    });
  }
  async function poll() {
    if (document.hidden && loaded) return;
    try {
      var r = await authed("list", [ver]); USER = r.user || USER;
      if (!r.same) { cache = {}; (r.docs || []).forEach(function (d) { (cache[d.col] || (cache[d.col] = new Map())).set(d.id, d.data); }); ver = r.ver; loaded = true; emit(); }
      else if (!loaded) { loaded = true; emit(); }
    } catch (e) { listeners.forEach(function (l) { if (l.err) l.err(e); }); }
  }
  function start() { if (started) return; started = true; poll(); setInterval(poll, 5000); document.addEventListener("visibilitychange", function () { if (!document.hidden) poll(); }); }
  async function write(col, id, op, data) {
    var p = { col: col, id: id, op: op, data: data }; PEND.push(p); emit();
    try { var r = await authed("write", [[{ op: op, col: col, id: id, data: data }]]); ver = ""; return r; }
    catch (e) { throw e; }
    finally {
      /* 서버 값이 바뀌었으니 곧바로 다시 읽어 대기분과 교체 */
      try { var r2 = await authed("list", [""]); cache = {}; (r2.docs || []).forEach(function (d) { (cache[d.col] || (cache[d.col] = new Map())).set(d.id, d.data); }); ver = r2.ver; } catch (x) {}
      PEND.splice(PEND.indexOf(p), 1); emit();
    }
  }
  function rid() { var s = "", a = "abcdefghijklmnopqrstuvwxyz0123456789"; for (var i = 0; i < 20; i++) s += a[Math.floor(Math.random() * a.length)]; return s; }
  function docRef(col, id) {
    return { id: id,
      set: function (d) { return write(col, id, "set", d); },
      update: function (d) { return write(col, id, "update", d); },
      delete: function () { return write(col, id, "delete"); } };
  }
  function colRef(col, desc) {
    return { doc: function (id) { return docRef(col, id || rid()); },
      orderBy: function (f, dir) { return colRef(col, dir === "desc"); },
      onSnapshot: function (cb, err) { listeners.push({ col: col, cb: cb, err: err, desc: desc }); start(); if (loaded) emit(); } };
  }
  var dbObj = { collection: function (c) { return colRef(c, false); }, doc: function (path) { var p = path.split("/"); return docRef(p[0], p[1]); } };
  function toB64(blob) { return new Promise(function (ok, no) { var fr = new FileReader(); fr.onload = function () { ok(String(fr.result).split(",")[1]); }; fr.onerror = function () { no(new Error("파일을 읽지 못했습니다.")); }; fr.readAsDataURL(blob); }); }
  /* ---- 파일 저장 ---- */
  var dl = { save: async function (o) {
    var b = o.data instanceof Blob ? o.data : new Blob([o.data], { type: "text/csv;charset=utf-8" });
    var a = document.createElement("a"); a.href = URL.createObjectURL(b); a.download = o.filename; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  } };
  async function bulkSet(items) {
    for (var i = 0; i < items.length; i += 40) await authed("write", [items.slice(i, i + 40).map(function (it) { return { op: "set", col: it.col, id: it.id, data: it.data }; })]);
    ver = ""; await poll();
  }
  window.GW = { db: async function () { return dbObj; }, downloads: async function () { return dl; }, user: function () { return USER; },
    bulkSet: bulkSet,
    savePdf: async function (folder, filename, blob) { return await authed("savePdf", [folder, filename, await toB64(blob)]); } };
})();
