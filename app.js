/* 關懷電話小幫手：畫面與流程。資料只存在這支手機（加密），不會上傳。 */
(function () {
  'use strict';
  const C = window.CareCore;
  const $app = document.getElementById('app');
  const $live = document.getElementById('live');
  const $toast = document.getElementById('toast');

  /* ======================= 小工具 ======================= */
  const h = (s) => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const enc = new TextEncoder(), dec = new TextDecoder();
  function b64(u8) { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); }
  function unb64(s) { const bin = atob(s); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
  function announce(msg) { $live.textContent = ''; setTimeout(() => { $live.textContent = msg; }, 30); }
  let toastTimer;
  function toast(msg) {
    $toast.textContent = msg; $toast.style.display = 'block'; announce(msg);
    clearTimeout(toastTimer); toastTimer = setTimeout(() => { $toast.style.display = 'none'; }, 3500);
  }
  const todayStr = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const nowHM = () => { const d = new Date(); return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); };
  const dateObj = (s) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };

  /* ======================= 設定（不含個資） ======================= */
  const SKEY = 'care.settings';
  const settings = Object.assign({ volunteer: '張家萍', autoRead: true, rate: 1 }, JSON.parse(localStorage.getItem(SKEY) || '{}'));
  const saveSettings = () => localStorage.setItem(SKEY, JSON.stringify(settings));

  /* ======================= 手機暫存（不加密，靠 iPhone 螢幕鎖保護） ======================= */
  const DKEY = 'care.session';
  localStorage.removeItem('care.vault');

  /* ======================= 狀態 ======================= */
  const fresh = () => ({ historyBuf: null, historyName: '', P: null, list: [], records: {}, lookups: {}, dateStr: todayStr(), sharedDocx: false, sharedXlsx: false });
  let S = fresh();
  let saveTimer;
  function save() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(doSave, 300);
  }
  async function doSave() {
    const snap = {
      historyB64: S.historyBuf ? b64(new Uint8Array(S.historyBuf)) : null,
      historyName: S.historyName, list: S.list, records: S.records, lookups: S.lookups, dateStr: S.dateStr,
      sharedDocx: S.sharedDocx, sharedXlsx: S.sharedXlsx
    };
    try { localStorage.setItem(DKEY, JSON.stringify(snap)); } catch (e) { toast('手機空間不足，暫存失敗'); }
  }
  async function loadSession() {
    const raw = localStorage.getItem(DKEY);
    if (!raw) return;
    try {
      const snap = JSON.parse(raw);
      S = Object.assign(fresh(), snap);
      if (snap.historyB64) {
        const u = unb64(snap.historyB64);
        S.historyBuf = u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength);
        S.P = await C.readHistory(S.historyBuf.slice(0));
      }
      delete S.historyB64;
    } catch (e) { console.error(e); localStorage.removeItem(DKEY); S = fresh(); }
  }

  /* ======================= 語音報讀 ======================= */
  let voice = null;
  function pickVoice() {
    if (!window.speechSynthesis) return;
    const vs = speechSynthesis.getVoices();
    voice = vs.find((v) => /zh[-_]TW/i.test(v.lang)) || vs.find((v) => /^zh/i.test(v.lang)) || null;
  }
  if (window.speechSynthesis) { pickVoice(); speechSynthesis.onvoiceschanged = pickVoice; }
  function stopSpeech() { if (window.speechSynthesis) speechSynthesis.cancel(); }
  function speak(parts) {
    if (!window.speechSynthesis) { toast('這支手機的瀏覽器不支援語音報讀'); return; }
    stopSpeech();
    const chunks = [];
    parts.forEach((p) => p.split(/(?<=[。！？])/).forEach((s) => { s = s.trim(); if (s) chunks.push(s); }));
    chunks.forEach((t) => {
      const u = new SpeechSynthesisUtterance(t);
      u.lang = 'zh-TW'; if (voice) u.voice = voice; u.rate = settings.rate;
      speechSynthesis.speak(u);
    });
  }
  const digitsSpeech = (p) => '電話：' + p.replace(/\n/g, '；另一支：').split('').map((c) => (/\d/.test(c) ? c : '，')).join(' ');

  /* ======================= 畫面切換 ======================= */
  let current = 'home', ctx = {};
  function view(name, c) {
    current = name; ctx = c || {};
    const fn = SCREENS[name];
    Promise.resolve(fn()).then((html) => {
      $app.innerHTML = html;
      window.scrollTo(0, 0);
      const t = $app.querySelector('h1');
      if (t) { t.setAttribute('tabindex', '-1'); t.focus({ preventScroll: true }); }
      if (AFTER[name]) AFTER[name]();
    });
  }
  const topbar = (title, back) => `<div class="topbar">${back ? `<button class="small" data-act="go" data-v="${back}" aria-label="回上一頁">← 回上頁</button>` : ''}</div><h1>${h(title)}</h1>`;

  const orderedIds = () => {
    const ids = [];
    S.list.forEach((x) => ids.push(x.id));
    Object.keys(S.records).map(Number).sort((a, b) => a - b).forEach((id) => { if (!ids.includes(id)) ids.push(id); });
    return ids;
  };
  const caseOf = (id) => (S.P && S.P.cases.get(id)) || null;
  const nameOf = (id) => {
    const r = S.records[id]; const c = caseOf(id); const l = S.list.find((x) => x.id === id);
    return (r && r.name) || (c && c.name) || (l && l.name) || '';
  };
  const savedCount = () => Object.values(S.records).filter((r) => r.saved).length;

  /* ======================= 各畫面 ======================= */
  const SCREENS = {
    /* ---------- 首頁 ---------- */
    home() {
      const P = S.P;
      const hs = P ? `<p class="status ok">已載入：${h(S.historyName)}</p><p>共 ${P.cases.size} 位個案。</p>` : '<p class="status bad">還沒有載入歷史總表</p>';
      const ls = S.list.length ? `<p class="status ok">今天名單共 ${S.list.length} 位：${S.list.map((x) => x.id).join('、')}</p>` : '<p class="muted">沒有名單也可以，直接輸入編號查詢。</p>';
      return `<h1>關懷電話小幫手</h1>
      <div class="card"><label for="dt">今天日期</label><input id="dt" type="date" value="${h(S.dateStr)}" data-bind="date"></div>
      <section class="card" aria-labelledby="s1"><h2 id="s1">第一步：歷史總表</h2>${hs}
        <button class="${P ? '' : 'primary'}" data-act="pickHistory">${P ? '重新選擇歷史總表' : '選擇歷史總表（Excel）'}</button>
        <p class="hint">會開啟「檔案」畫面，請選「在我的 iPhone 上 → 關懷電話」裡的檔案。</p></section>
      <section class="card" aria-labelledby="s2"><h2 id="s2">第二步：今天的名單（可不做）</h2>${ls}
        <button data-act="pickList">選擇今天的名單檔案</button>
        <button data-act="toggleManual">改用手動輸入編號</button>
        <div id="manualBox" hidden>
          <label for="manual">輸入編號，用空格或逗號隔開，例如 3 6 12</label>
          <input id="manual" type="text" inputmode="numeric" autocomplete="off">
          <button data-act="addManual">加入名單</button>
        </div>
        ${S.list.length ? '<button class="small danger" data-act="clearList">清除今天的名單</button>' : ''}</section>
      <section class="card" aria-labelledby="s3"><h2 id="s3">打電話時</h2>
        <button class="primary" data-act="go" data-v="lookup" ${P ? '' : 'disabled'}>查詢個案並報讀過去紀錄</button></section>
      <section class="card" aria-labelledby="s4"><h2 id="s4">打完電話後</h2>
        <p>已記錄 ${savedCount()} 通電話。</p>
        <button class="primary" data-act="go" data-v="finish" ${P ? '' : 'disabled'}>整理今天的紀錄並產生檔案</button></section>
      <button class="small" data-act="go" data-v="settings">設定</button>
      <input id="fHistory" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden>
      <input id="fList" type="file" accept=".xlsx,.docx,.csv,.txt,.tsv" hidden>`;
    },

    /* ---------- 查詢個案 ---------- */
    lookup() {
      const list = S.list.map((x) => {
        const r = S.records[x.id];
        const st = r && r.saved ? '✓ 已記錄' : r ? '草稿' : '';
        return `<button class="list-btn small" data-act="lookupId" data-v="${x.id}"><span>${x.id}　${h(x.name || nameOf(x.id))}</span><span>${st}</span></button>`;
      }).join('');
      return `${topbar('查詢個案', 'home')}
      <div class="card"><label for="cid">請輸入個案編號</label>
        <input id="cid" class="big-input" type="text" inputmode="numeric" pattern="[0-9]*" autocomplete="off" maxlength="3">
        <button class="primary" data-act="lookupGo">查詢並報讀</button></div>
      <div id="result" aria-live="polite"></div>
      ${S.list.length ? `<section class="card"><h2>今天的名單</h2>${list}</section>` : ''}`;
    },

    /* ---------- 記錄一通電話 ---------- */
    record() {
      const id = ctx.id; const c = caseOf(id);
      let r = S.records[id];
      if (!r) {
        r = S.records[id] = { id, name: nameOf(id), time: S.lookups[id] || nowHM(), connected: null, purposes: C.PURPOSES.map(() => false), other: '', summary: '', note: '', saved: false };
        save();
      }
      const purposes = C.PURPOSES.map((p, i) => `<label class="check"><input type="checkbox" data-p="${i}" ${r.purposes[i] ? 'checked' : ''}>${h(p)}</label>`).join('');
      const nameField = c ? '' : `<label for="fname">個案姓名（歷史總表裡沒有這個編號）</label><input id="fname" type="text" data-f="name" value="${h(r.name)}">`;
      return `${topbar('記錄：編號' + id + ' ' + (nameOf(id) || ''), ctx.back || 'lookup')}
      ${nameField}
      <div class="card"><label for="ftime">通話時間</label><input id="ftime" type="time" data-f="time" value="${h(r.time)}">
        <label id="lc">是否接通</label>
        <div class="row" role="group" aria-labelledby="lc">
          <button data-act="conn" data-v="1" aria-pressed="${r.connected === true}">接通</button>
          <button data-act="conn" data-v="0" aria-pressed="${r.connected === false}">未接</button></div></div>
      <fieldset class="card" style="border:2px solid var(--line)"><legend><b>本次電話聯繫目的（可複選）</b></legend>${purposes}
        <label for="fother">其他（沒有就留空）</label><input id="fother" type="text" data-f="other" value="${h(r.other)}"></fieldset>
      <div class="card"><label for="fsum">服務摘要</label>
        <textarea id="fsum" data-f="summary" autocomplete="off">${h(r.summary)}</textarea>
        <p class="hint">點一下輸入框，按鍵盤上的麥克風就可以口述。想到一件事說一句，說完一件就停一下。</p>
        <button class="small" data-act="tidy">整理成 1. 2. 3. 條列</button>
        <label for="fnote">備註（沒有就留空）</label><textarea id="fnote" data-f="note" style="min-height:100px" autocomplete="off">${h(r.note)}</textarea></div>
      <button class="primary" data-act="saveRec">儲存這通電話</button>
      ${c && c.records.length ? '<button data-act="hearOld">再聽一次過去的紀錄</button>' : ''}
      <button data-act="stop" class="small">停止報讀</button>`;
    },

    /* ---------- 整理與產生檔案 ---------- */
    finish() {
      const ids = orderedIds();
      const rows = ids.map((id) => {
        const r = S.records[id];
        const st = r && r.saved ? (r.connected ? '✓ 接通' : '✓ 未接') : r ? '草稿，尚未儲存' : '尚未記錄';
        return `<button class="list-btn small" data-act="recId" data-v="${id}"><span>${id}　${h(nameOf(id))}</span><span>${st}</span></button>`;
      }).join('');
      const missing = S.list.filter((x) => !(S.records[x.id] && S.records[x.id].saved));
      const warn = missing.length ? `<div class="card warn" role="alert"><b>名單上還有 ${missing.length} 位沒有記錄：</b>${missing.map((x) => x.id + ' ' + h(nameOf(x.id))).join('、')}</div>` : '';
      return `${topbar('整理今天的紀錄', 'home')}
      ${warn}
      <section class="card"><h2>今天的紀錄</h2>${rows || '<p>還沒有任何紀錄。</p>'}
        <label for="addid">補記其他編號</label>
        <input id="addid" type="text" inputmode="numeric" pattern="[0-9]*" maxlength="3">
        <button class="small" data-act="addRec">開始記錄這個編號</button></section>
      <section class="card"><h2>產生檔案</h2>
        <p id="prep" class="status">準備中…</p>
        <button class="primary" id="bDocx" data-act="shareDocx" disabled>分享今天的紀錄表（給日照中心）</button>
        <button class="primary" id="bXlsx" data-act="shareXlsx" disabled>儲存更新後的歷史總表</button>
        <p class="hint">分享時選「儲存到檔案」，放進「在我的 iPhone 上 → 關懷電話」。檔名會有日期，下次請選日期最新的那一份。紀錄表要傳給日照中心時，可以選 LINE 或 Email。</p></section>
      <section class="card"><button class="danger" data-act="clearDay">兩個檔案都處理完了，清除手機暫存</button></section>`;
    },

    /* ---------- 設定 ---------- */
    settings() {
      return `${topbar('設定', 'home')}
      <div class="card"><label for="vol">服務志工姓名（會印在紀錄表上）</label>
        <input id="vol" type="text" data-bind="volunteer" value="${h(settings.volunteer)}">
        <label for="rate">報讀速度</label>
        <select id="rate" data-bind="rate">
          <option value="0.8" ${settings.rate === 0.8 ? 'selected' : ''}>慢</option>
          <option value="1" ${settings.rate === 1 ? 'selected' : ''}>正常</option>
          <option value="1.25" ${settings.rate === 1.25 ? 'selected' : ''}>快</option></select>
        <label class="check"><input type="checkbox" data-bind="autoRead" ${settings.autoRead ? 'checked' : ''}>查詢後自動報讀</label>
        <button data-act="testVoice">試聽語音</button></div>
      <div class="card"><h2>隱私</h2><p>所有資料只在這支手機裡處理，這個 APP 不會把任何個案資料傳到網路上。手機裡暫存的資料由 iPhone 的螢幕鎖定保護，請務必設定螢幕密碼或 Face ID，並在每次整理完紀錄後按「清除手機暫存」。</p>
        <button class="danger" data-act="wipeNow">清除手機暫存資料</button></div>`;
    }
  };

  const AFTER = {
    lookup() { if (ctx.autoId) { document.getElementById('cid').value = ctx.autoId; lookupId(ctx.autoId); } },
    finish() { prepareFiles(); }
  };

  /* ======================= 查詢與報讀 ======================= */
  function lookupId(id) {
    id = parseInt(id, 10);
    const box = document.getElementById('result');
    if (!id) { box.innerHTML = '<div class="card warn">請先輸入個案編號。</div>'; announce('請先輸入個案編號'); return; }
    if (!S.lookups[id]) { S.lookups[id] = nowHM(); save(); }
    const c = caseOf(id);
    const li = S.list.find((x) => x.id === id);
    if (!c) {
      box.innerHTML = `<div class="card warn"><h2>歷史總表裡找不到編號 ${id}</h2><p>可能是新個案。${li ? '名單上的姓名是：' + h(li.name) + '。' : ''}</p>
        <button class="primary" data-act="recId" data-v="${id}" data-back="lookup">當作新個案來記錄</button></div>`;
      speak(['歷史總表裡找不到編號' + id + '，可能是新個案。']);
      return;
    }
    const mismatch = li && li.name && c.name && li.name !== c.name
      ? `<div class="card warn" role="alert"><b>請確認：</b>今天名單上編號${id}是「${h(li.name)}」，但歷史總表是「${h(c.name)}」。</div>` : '';
    const recs = C.sortedRecords(c);
    const recHtml = recs.length ? recs.map((r) => {
      const p = C.parseRecordText(r);
      const when = p.month ? p.month + '月' + p.day + '日' : r.header;
      return `<div class="rec"><b>${h(when)}</b>${h(p.lines.join('\n')) || '（沒有記錄內容）'}</div>`;
    }).join('') : '<p>過去沒有紀錄，這是第一次聯絡。</p>';
    box.innerHTML = `${mismatch}<section class="card" aria-label="個案資料">
      ${C.isSensitive(c) ? '<span class="badge">過去紀錄有沉重內容，請溫和關心</span>' : ''}
      <h2>${id}　${h(c.name)}</h2>
      <p>關係：${h(c.relation) || '未登錄'}<br>電話：${h(c.phone).replace(/\n/g, '<br>') || '未登錄'}</p>
      <div class="row"><button class="small" data-act="speakAgain" data-v="${id}">重新報讀</button>
        <button class="small" data-act="speakPhone" data-v="${id}">報讀電話</button>
        <button class="small" data-act="stop">停止</button></div>
      <h2>過去紀錄（由新到舊）</h2>${recHtml}</section>
      <button class="primary" data-act="recId" data-v="${id}" data-back="lookup">記錄這通電話</button>`;
    const first = box.querySelector('h2'); if (first) { first.setAttribute('tabindex', '-1'); }
    announce('已查到編號' + id + '，' + c.name);
    if (settings.autoRead) speak(C.buildSpeech(c));
  }

  /* ======================= 準備檔案 ======================= */
  let files = null, prepToken = 0;
  async function prepareFiles() {
    const token = ++prepToken; files = null;
    const status = document.getElementById('prep');
    const bD = document.getElementById('bDocx'), bX = document.getElementById('bXlsx');
    const recs = orderedIds().map((id) => S.records[id]).filter((r) => r && r.saved);
    if (!recs.length) { status.textContent = '還沒有已儲存的紀錄，請先記錄電話。'; status.className = 'status bad'; return; }
    try {
      const di = C.dateInfo(dateObj(S.dateStr));
      const P = await C.readHistory(S.historyBuf.slice(0));
      const items = recs.map((r) => ({ id: r.id, name: r.name || (P.cases.get(r.id) || {}).name || nameOf(r.id), text: C.historyText(di.short, r) }));
      const x = await C.writeRecords(P, di.short, items);
      const d = await C.buildDocx(recs.map((r) => Object.assign({}, r, { name: nameOf(r.id) })), di.minguo, settings.volunteer);
      if (token !== prepToken) return;
      files = {
        docx: new File([d], '電話關懷紀錄表-' + di.file + '.docx', { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }),
        xlsx: new File([x.bytes], '歷史關懷訪視電話總表-' + di.file + '.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
      };
      status.textContent = '檔案準備好了：共 ' + recs.length + ' 通電話。歷史總表會寫在「' + di.short + '」這一欄。';
      status.className = 'status ok'; bD.disabled = false; bX.disabled = false;
      announce('檔案準備好了');
    } catch (e) {
      console.error(e); status.textContent = '產生檔案失敗：' + e.message; status.className = 'status bad';
    }
  }
  function shareFile(kind) {
    if (!files) return;
    const f = files[kind];
    const done = () => { if (kind === 'docx') S.sharedDocx = true; else S.sharedXlsx = true; save(); toast('已處理：' + f.name); };
    const download = () => {
      const a = document.createElement('a'); a.href = URL.createObjectURL(f); a.download = f.name;
      document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); done();
    };
    if (navigator.canShare && navigator.canShare({ files: [f] })) {
      navigator.share({ files: [f], title: f.name }).then(done).catch((e) => { if (e && e.name !== 'AbortError') download(); });
    } else download();
  }

  /* ======================= 檔案選取 ======================= */
  async function onHistory(file) {
    try {
      const buf = await file.arrayBuffer();
      const P = await C.readHistory(buf.slice(0));
      S.historyBuf = buf; S.historyName = file.name; S.P = P; save();
      toast('已載入歷史總表：' + P.cases.size + ' 位個案'); view('home');
    } catch (e) { toast('讀取失敗：' + e.message); }
  }
  async function onList(file) {
    try {
      const buf = await file.arrayBuffer();
      const l = await C.parseList(file, buf);
      if (!l.length) { toast('這個檔案裡找不到個案編號，可以改用手動輸入'); return; }
      S.list = l; save(); toast('已載入今天名單：' + l.length + ' 位'); view('home');
    } catch (e) { toast(e.message); }
  }

  /* ======================= 點擊事件 ======================= */
  document.addEventListener('click', async (ev) => {
    const b = ev.target.closest('[data-act]'); if (!b || b.disabled) return;
    const act = b.dataset.act, v = b.dataset.v;
    switch (act) {
      case 'go': stopSpeech(); view(v); break;
      case 'pickHistory': document.getElementById('fHistory').click(); break;
      case 'pickList': document.getElementById('fList').click(); break;
      case 'toggleManual': { const bx = document.getElementById('manualBox'); bx.hidden = !bx.hidden; if (!bx.hidden) document.getElementById('manual').focus(); break; }
      case 'addManual': {
        const ids = (document.getElementById('manual').value.match(/\d+/g) || []).map(Number).filter((n) => n > 0);
        if (!ids.length) { toast('請輸入編號'); return; }
        ids.forEach((id) => { if (!S.list.some((x) => x.id === id)) S.list.push({ id, name: (caseOf(id) || {}).name || '' }); });
        save(); toast('名單共 ' + S.list.length + ' 位'); view('home'); break;
      }
      case 'clearList': S.list = []; save(); view('home'); break;
      case 'lookupGo': lookupId(document.getElementById('cid').value); break;
      case 'lookupId': document.getElementById('cid').value = v; lookupId(v); window.scrollTo(0, 0); break;
      case 'speakAgain': { const c = caseOf(+v); if (c) speak(C.buildSpeech(c)); break; }
      case 'hearOld': { const c = caseOf(ctx.id); if (c) speak(C.buildSpeech(c)); break; }
      case 'speakPhone': { const c = caseOf(+v); if (c) speak([c.phone ? digitsSpeech(c.phone) : '這位個案沒有登錄電話']); break; }
      case 'stop': stopSpeech(); break;
      case 'recId': stopSpeech(); view('record', { id: +v, back: b.dataset.back || 'finish' }); break;
      case 'addRec': {
        const id = parseInt(document.getElementById('addid').value, 10);
        if (!id) { toast('請輸入編號'); return; }
        view('record', { id, back: 'finish' }); break;
      }
      case 'conn': {
        const r = S.records[ctx.id]; r.connected = v === '1'; save();
        document.querySelectorAll('[data-act="conn"]').forEach((x) => x.setAttribute('aria-pressed', String((x.dataset.v === '1') === r.connected)));
        announce(r.connected ? '已選：接通' : '已選：未接'); break;
      }
      case 'tidy': {
        const ta = document.getElementById('fsum'); ta.value = C.formatSummary(ta.value);
        S.records[ctx.id].summary = ta.value; save(); announce('已整理成條列'); break;
      }
      case 'saveRec': {
        const r = S.records[ctx.id];
        if (r.connected === null) { toast('請先選「接通」或「未接」'); return; }
        if (r.connected && !r.summary.trim()) { toast('接通的電話請口述服務摘要'); document.getElementById('fsum').focus(); return; }
        if (!r.name || !r.name.trim()) { if (!caseOf(ctx.id)) { toast('請輸入個案姓名'); return; } }
        r.summary = C.formatSummary(r.summary); r.saved = true; S.sharedDocx = false; S.sharedXlsx = false; save();
        toast('已儲存編號' + ctx.id + ' ' + (nameOf(ctx.id) || '')); view(ctx.back || 'lookup'); break;
      }
      case 'shareDocx': shareFile('docx'); break;
      case 'shareXlsx': shareFile('xlsx'); break;
      case 'clearDay': {
        const pending = (!S.sharedDocx ? '「紀錄表」' : '') + (!S.sharedXlsx ? '「更新後的歷史總表」' : '');
        const msg = pending ? pending + '還沒有分享或儲存。清除後今天的紀錄就沒有了，確定要清除嗎？' : '確定要清除手機裡暫存的歷史總表和今天的紀錄嗎？';
        if (confirm(msg)) { const keep = S.dateStr; localStorage.removeItem(DKEY); S = fresh(); S.dateStr = todayStr(); void keep; toast('已清除暫存資料'); view('home'); }
        break;
      }
      case 'testVoice': speak(['您好，這是語音報讀的聲音。編號一，王小明。']); break;
      case 'wipeNow': if (confirm('確定要清除手機暫存的歷史總表和紀錄嗎？')) { localStorage.removeItem(DKEY); S = fresh(); toast('已清除'); view('home'); } break;
    }
  });

  document.addEventListener('input', (ev) => {
    const t = ev.target;
    if (t.dataset.f && current === 'record') { S.records[ctx.id][t.dataset.f] = t.value; if (t.dataset.f === 'name') S.records[ctx.id].name = t.value; save(); }
    else if (t.dataset.p != null && current === 'record') { S.records[ctx.id].purposes[+t.dataset.p] = t.checked; save(); }
    else if (t.dataset.bind === 'date') { S.dateStr = t.value || todayStr(); save(); }
    else if (t.dataset.bind === 'volunteer') { settings.volunteer = t.value; saveSettings(); }
    else if (t.dataset.bind === 'rate') { settings.rate = parseFloat(t.value); saveSettings(); }
    else if (t.dataset.bind === 'autoRead') { settings.autoRead = t.checked; saveSettings(); }
  });
  document.addEventListener('change', (ev) => {
    const t = ev.target;
    if (t.id === 'fHistory' && t.files[0]) onHistory(t.files[0]);
    if (t.id === 'fList' && t.files[0]) onList(t.files[0]);
    if (t.dataset.bind === 'rate') { settings.rate = parseFloat(t.value); saveSettings(); }
  });
  document.addEventListener('keydown', (ev) => {
    if (ev.key !== 'Enter') return;
    const t = ev.target;
    if (t.id === 'cid') { ev.preventDefault(); lookupId(t.value); }
    else if (t.id === 'manual') { ev.preventDefault(); document.querySelector('[data-act="addManual"]').click(); }
  });

  /* ======================= 啟動 ======================= */
  loadSession().then(() => view('home'));
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(() => {});
  window.__care = { get S() { return S; }, view };
})();
