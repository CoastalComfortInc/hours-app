/* Coastal Comfort Daily hours: phone app that writes into the hours workbook on OneDrive. */
(function () {
  'use strict';
  var C = window.APP_CONFIG;
  var SCOPES = ['Files.ReadWrite.All', 'User.Read'];
  var GRAPH = 'https://graph.microsoft.com/v1.0';
  var EQ_RANGE = 'A9:M1008';
  var PERSON_RANGE = 'A9:F508';
  var app = document.getElementById('app');

  var FALLBACK_CODES = ['1.10 Construction Management', '2.01 Water & Sewer (Site)', '2.02 Excavation (Site)', '2.03 Roads (Site)', '2.04 Landscaping (Site)', '2.05 Power (Site)', '2.07 Water Retention (Site)', '4.02 Excavation (Building)', '4.03 Utilities (Building)', '4.04 Concrete', '4.05 Waterproofing', '4.07 ICF', '4.08 Framing - Labor', '4.10 Roofing', '4.12 Cladding', '4.25 Landscaping (Building)', '4.26 Other'];

  var S = {
    stage: 'start',      // start | signin | loading | ready | error
    error: '',
    tab: 'equip',
    day: 0,              // 0 = today, -1 = yesterday ...
    person: C.people[0],
    codes: FALLBACK_CODES.slice(),
    projects: Object.keys(C.projectShort),
    eq: [],              // workbook rows on Equipment: {r, date, unit, hours, code, project, note}
    ppl: {},             // name -> workbook rows {r, date, hours, code, project, note}
    machines: [],        // editable form for the day
    lines: {},           // person -> editable lines for the day
    saveState: '',       // '' | busy | done | err
    saveMsg: '',
    inv: { pages: [], code: '', project: C.defaultProject, note: '', paid: '', file: '', state: '', msg: '' }
  };

  // ---------- helpers ----------
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function today0() { var d = new Date(); d.setHours(0, 0, 0, 0); return d; }
  function dayDate(off) { var d = today0(); d.setDate(d.getDate() + off); return d; }
  function serialOf(d) { return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000); }
  function dayLabel(d) { return d.toLocaleDateString('en-CA', { weekday: 'short', month: 'short', day: 'numeric' }); }
  function num(x) { var n = parseFloat(x); return isNaN(n) ? 0 : n; }
  function shortProj(p) { return C.projectShort[p] || p; }
  function shortCode(c) { return String(c).replace(' (Site)', '').replace(' (Building)', ' Bldg'); }
  function blank(v) { return v === '' || v === null || v === undefined; }
  function curSerial() { return serialOf(dayDate(S.day)); }

  // ---------- auth ----------
  var pca = null;
  function setupMsal() {
    pca = new window.msal.PublicClientApplication({
      auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenant, redirectUri: location.origin + location.pathname.replace(/index\.html$/, '') },
      cache: { cacheLocation: 'localStorage', storeAuthStateInCookie: true }
    });
  }
  function account() { var a = pca.getAllAccounts(); return a.length ? a[0] : null; }
  function token() {
    var acc = account();
    if (!acc) { return Promise.reject(new Error('signin')); }
    return pca.acquireTokenSilent({ scopes: SCOPES, account: acc }).then(function (r) { return r.accessToken; })
      .catch(function () { pca.acquireTokenRedirect({ scopes: SCOPES, account: acc }); return new Promise(function () {}); });
  }

  // ---------- Graph / workbook ----------
  var ITEM = null, SESSION = null, STEP = '';
  function driveUrl() { return GRAPH + '/drives/' + encodeURIComponent(C.driveId); }
  function wbBase() { return driveUrl() + '/items/' + ITEM + '/workbook'; }
  function rawGet(url) {
    return token().then(function (t) { return fetch(url, { headers: { Authorization: 'Bearer ' + t } }); }).then(function (res) {
      if (!res.ok) { return res.text().then(function (t) { var m = t; try { m = JSON.parse(t).error.message; } catch (e) { /* keep */ } throw new Error(res.status + ': ' + m); }); }
      return res.json();
    });
  }
  function resolveItem() {
    if (ITEM) { return Promise.resolve(ITEM); }
    STEP = 'finding the workbook';
    var p = C.filePath.split('/').map(encodeURIComponent).join('/');
    return rawGet(driveUrl() + '/root:/' + p + '?$select=id,name').then(function (it) { ITEM = it.id; return ITEM; });
  }
  function openSession() {
    STEP = 'opening the workbook';
    return api('POST', '/createSession', { persistChanges: true }).then(function (s) { SESSION = s.id; return SESSION; });
  }
  function api(method, path, body, session) {
    session = session === undefined ? SESSION : session;
    return token().then(function (t) {
      var h = { Authorization: 'Bearer ' + t };
      if (body) { h['Content-Type'] = 'application/json'; }
      if (session) { h['workbook-session-id'] = session; }
      return fetch(wbBase() + path, { method: method, headers: h, body: body ? JSON.stringify(body) : undefined });
    }).then(function (res) {
      if (!res.ok) {
        return res.text().then(function (t) {
          var m = t; try { m = JSON.parse(t).error.message; } catch (e) { /* keep text */ }
          if (res.status === 404 || /session/i.test(m)) { SESSION = null; }
          throw new Error(res.status + ': ' + m);
        });
      }
      return res.status === 204 ? null : res.json();
    });
  }
  function sheetPath(name, addr) { return "/worksheets('" + encodeURIComponent(name.replace(/'/g, "''")) + "')/range(address='" + addr + "')"; }
  function readRange(name, addr) { return api('GET', sheetPath(name, addr) + '?$select=values').then(function (r) { return r.values; }); }
  function writeRange(name, addr, values, session) { return api('PATCH', sheetPath(name, addr), { values: values }, session); }
  function writeFormulas(name, addr, formulas, session) { return api('PATCH', sheetPath(name, addr), { formulas: formulas }, session); }

  function loadAll(keepSession) {
    if (!keepSession) { SESSION = null; }
    S.missing = [];
    S.stage = 'loading'; render();
    function lists() {
      return readRange('Lists', 'A2:B200').then(function (v) {
        var codes = v.filter(function (r) { return !blank(r[0]) && !blank(r[1]); }).map(function (r) {
          var code = typeof r[0] === 'number' ? r[0].toFixed(2) : String(r[0]);
          return code + ' ' + r[1];
        });
        if (codes.length) { S.codes = codes; }
      }).then(function () { return readRange('Lists', 'F2:F60'); }).then(function (v) {
        var p = v.map(function (r) { return r[0]; }).filter(function (x) { return !blank(x); });
        if (p.length) { S.projects = p; }
      }).catch(function () {});
    }
    function eq() {
      STEP = 'reading the Equipment tab';
      return readRange(C.equipmentSheet, EQ_RANGE).then(function (v) {
        S.eq = [];
        v.forEach(function (r, i) {
          if (blank(r[1]) && blank(r[3])) { return; }
          S.eq.push({ r: 9 + i, date: typeof r[0] === 'number' ? Math.round(r[0]) : null, unit: r[1], hours: r[3], code: r[7], project: r[8], note: r[12] });
        });
        S.eqNext = 9 + lastFilled(v, function (r) { return !blank(r[1]) || !blank(r[3]); }) + 1;
      });
    }
    function person(p) {
      return function () {
        STEP = 'reading the ' + p + ' tab';
        return readRange(p, PERSON_RANGE).then(function (v) {
          var rows = [];
          v.forEach(function (r, i) {
            if (blank(r[1])) { return; }
            rows.push({ r: 9 + i, date: typeof r[0] === 'number' ? Math.round(r[0]) : null, hours: r[1], code: r[3], project: r[4], note: r[5] });
          });
          S.ppl[p] = rows;
          S['next_' + p] = 9 + lastFilled(v, function (r) { return !blank(r[1]); }) + 1;
        }).catch(function (e) {
          // A missing tab (renamed or not yet created) shouldn't stop the whole app
          if (/^404|ItemNotFound|doesn't exist|does not exist/i.test(e.message)) { S.missing = (S.missing || []).concat(p); S.ppl[p] = []; return; }
          throw e;
        });
      };
    }
    var chain = resolveItem().then(function () { return SESSION || openSession(); }).then(lists).then(eq);
    C.people.forEach(function (p) { chain = chain.then(person(p)); });
    return chain.then(function () {
      S.stage = 'ready'; buildDay(); render();
    }).catch(function (e) {
      SESSION = null;
      S.stage = 'error'; S.error = 'While ' + STEP + ': ' + e.message; render();
    });
  }
  function lastFilled(values, test) { var last = -1; values.forEach(function (r, i) { if (test(r)) { last = i; } }); return last; }

  // ---------- day form ----------
  function lastUsed(rows) {
    for (var i = rows.length - 1; i >= 0; i--) { if (!blank(rows[i].code)) { return rows[i].code; } }
    return S.codes[0];
  }
  function machineForm(serial, copyFrom) {
    return C.machines.map(function (m) {
      var rows = S.eq.filter(function (r) { return r.unit === m.unit; });
      var src = rows.filter(function (r) { return r.date === (copyFrom || serial); });
      var lines = src.map(function (r) {
        return { r: copyFrom ? null : r.r, hours: copyFrom ? String(r.hours) : String(r.hours), code: r.code || lastUsed(rows), project: r.project || C.defaultProject, note: r.note || '' };
      });
      if (!lines.length) { lines = [{ r: null, hours: '', code: lastUsed(rows), project: C.defaultProject, note: '' }]; }
      return { tag: m.tag, desc: m.desc, unit: m.unit, rows: lines };
    });
  }
  function personForm(p, serial, copyFrom) {
    var rows = S.ppl[p] || [];
    var src = rows.filter(function (r) { return r.date === (copyFrom || serial); });
    var lines = src.map(function (r) { return { r: copyFrom ? null : r.r, hours: String(r.hours), code: r.code || lastUsed(rows), project: r.project || C.defaultProject, note: copyFrom ? '' : (r.note || '') }; });
    if (!lines.length) { lines = [{ r: null, hours: '', code: lastUsed(rows), project: C.defaultProject, note: '' }]; }
    return lines;
  }
  function buildDay() {
    var s = curSerial();
    S.machines = machineForm(s);
    S.lines = {};
    C.people.forEach(function (p) { S.lines[p] = personForm(p, s); });
  }
  function prevWorkday(serial, rows) {
    var best = null;
    rows.forEach(function (r) { if (r.date && r.date < serial && (best === null || r.date > best)) { best = r.date; } });
    return best;
  }

  // ---------- saving ----------
  function saveEquipment() {
    var sheet = C.equipmentSheet, serial = curSerial(), session;
    var writes = [], clears = [];
    S.machines.forEach(function (m) {
      m.rows.forEach(function (l) {
        if (num(l.hours) > 0) { writes.push({ r: l.r, unit: m.unit, l: l }); } else if (l.r) { clears.push(l.r); }
      });
    });
    return (SESSION ? Promise.resolve(SESSION) : openSession()).then(function (s) { session = s; STEP = 'saving'; })
      .then(function () {
        var next = S.eqNext, chain = Promise.resolve();
        writes.forEach(function (w) {
          var row = w.r || next++;
          chain = chain.then(function () {
            return writeRange(sheet, 'A' + row + ':M' + row, [[serial, w.unit, null, num(w.l.hours), null, null, null, w.l.code, w.l.project, null, null, null, w.l.note || '']], session);
          }).then(function () {
            return writeFormulas(sheet, 'J' + row, [['=IF($A' + row + '="","",IF(OR($K' + row + '="",$L' + row + '=""),1,1-$L' + row + '))']], session);
          });
        });
        clears.forEach(function (row) {
          chain = chain.then(function () {
            return writeRange(sheet, 'A' + row + ':M' + row, [['', '', null, '', null, null, null, '', '', null, null, null, '']], session);
          });
        });
        return chain;
      })
      .then(function () { return writes.length + clears.length; });
  }
  function savePerson(p) {
    var serial = curSerial(), session, writes = [], clears = [];
    (S.lines[p] || []).forEach(function (l) {
      if (num(l.hours) > 0) { writes.push(l); } else if (l.r) { clears.push(l.r); }
    });
    return (SESSION ? Promise.resolve(SESSION) : openSession()).then(function (s) { session = s; STEP = 'saving'; })
      .then(function () {
        var next = S['next_' + p], chain = Promise.resolve();
        writes.forEach(function (l) {
          var row = l.r || next++;
          chain = chain.then(function () {
            return writeRange(p, 'A' + row + ':F' + row, [[serial, num(l.hours), null, l.code, l.project, l.note || '']], session);
          });
        });
        clears.forEach(function (row) {
          chain = chain.then(function () { return writeRange(p, 'A' + row + ':F' + row, [['', '', null, '', '', '']], session); });
        });
        return chain;
      })
      .then(function () { return writes.length + clears.length; });
  }
  function doSave() {
    if (S.saveState === 'busy') { return; }
    S.saveState = 'busy'; S.saveMsg = ''; SESSION = null; render();
    if (S.tab === 'labour' && (S.missing || []).indexOf(S.person) >= 0) { S.saveState = 'err'; S.saveMsg = 'No ' + S.person + ' tab in the workbook.'; render(); return; }
    var job = S.tab === 'equip' ? saveEquipment() : savePerson(S.person);
    var keepTab = S.tab, keepPerson = S.person;
    job.then(function (n) {
      if (!n) { S.saveState = 'err'; S.saveMsg = 'Nothing to save. Enter some hours first.'; render(); return; }
      return loadAll(true).then(function () {
        S.tab = keepTab; S.person = keepPerson; S.saveState = 'done'; render();
      });
    }).catch(function (e) {
      S.saveState = 'err'; S.saveMsg = 'Not saved: ' + e.message + '. Check signal and tap Save again.'; render();
    });
  }

  // ---------- rendering ----------
  function options(list, sel, short) {
    var has = list.indexOf(sel) >= 0;
    var out = has || blank(sel) ? '' : '<option value="' + esc(sel) + '" selected>' + esc(short ? short(sel) : sel) + '</option>';
    return out + list.map(function (v) { return '<option value="' + esc(v) + '"' + (v === sel ? ' selected' : '') + '>' + esc(short ? short(v) : v) + '</option>'; }).join('');
  }
  function lineRow(kind, a, b, l) {
    var key = kind + ':' + a + ':' + b;
    var del = b > 0 ? '<button class="del" data-a="del" data-kind="' + kind + '" data-i="' + a + '" data-j="' + b + '" aria-label="Remove this line">✕</button>' : '';
    if (l.removed) { return ''; }
    return '<div class="row">' + del +
      '<input class="hrs" inputmode="decimal" placeholder="0" aria-label="Hours" data-k="' + key + ':hours" value="' + esc(l.hours) + '">' +
      '<select class="code" aria-label="Cost code" data-k="' + key + ':code">' + options(S.codes, l.code, shortCode) + '</select>' +
      '<select class="proj" aria-label="Project" data-k="' + key + ':project">' + options(S.projects, l.project, shortProj) + '</select>' +
      '</div>';
  }
  function equipView() {
    var h = '<button class="btn-outline" data-a="copy">⧉ Same as last day</button>';
    S.machines.forEach(function (m, i) {
      h += '<div class="card"><div class="chead"><span class="tag">' + esc(m.tag) + '</span><span class="desc">' + esc(m.desc) + '</span>' +
        '<button class="split" data-a="split" data-i="' + i + '" aria-label="Split ' + esc(m.tag) + ' to another code">+ Split</button></div>';
      m.rows.forEach(function (l, j) { h += lineRow('m', i, j, l); });
      h += '</div>';
    });
    return h;
  }
  function labourView() {
    var p = S.person, lines = S.lines[p] || [];
    var h = '<button class="btn-outline" data-a="copy">⧉ Same as last day</button>';
    (C.peopleGroups || [{ label: 'WHO', names: C.people }]).forEach(function (g) {
      h += '<div class="label">' + esc(g.label) + '</div><div class="people">';
      g.names.forEach(function (n) { h += '<button class="who' + (n === p ? ' on' : '') + '" data-a="who" data-n="' + esc(n) + '">' + esc(n) + '</button>'; });
      h += '</div>';
    });
    if ((S.missing || []).indexOf(p) >= 0) { h += '<div class="banner warn">There is no "' + esc(p) + '" tab in the workbook yet, so ' + esc(p) + '\'s hours can\'t be saved.</div>'; }
    if (C.personNotes && C.personNotes[p]) { h += '<div class="pnote">' + esc(C.personNotes[p]) + '</div>'; }
    lines.forEach(function (l, j) {
      if (l.removed) { return; }
      h += '<div class="card" style="padding:10px">' + lineRow('p', 0, j, l) +
        '<input class="note" placeholder="What we did (optional)" aria-label="Note" data-k="p:0:' + j + ':note" value="' + esc(l.note) + '"></div>';
    });
    var tot = lines.reduce(function (a, l) { return a + num(l.hours); }, 0);
    h += '<button class="addline" data-a="addline">+ Split to another code</button><div class="total"><span>' + esc(p) + ' total</span><span>' + tot + ' hrs</span></div>';
    return h;
  }
  function sentView() {
    var s = curSerial(), items = [];
    S.eq.filter(function (r) { return r.date === s; }).forEach(function (r) {
      var m = C.machines.filter(function (x) { return x.unit === r.unit; })[0];
      items.push({ who: m ? m.tag : r.unit, d: shortCode(r.code) + ' · ' + shortProj(r.project), h: r.hours, go: 'equip', n: '' });
    });
    C.people.forEach(function (p) {
      (S.ppl[p] || []).filter(function (r) { return r.date === s; }).forEach(function (r) {
        items.push({ who: p, d: shortCode(r.code) + ' · ' + shortProj(r.project), h: r.hours, go: 'labour', n: p });
      });
    });
    var h = '<div class="banner ok"><b>✓</b><div><b>In your workbook</b><br>Hours and Self Perform Tracking.xlsx</div></div>';
    h += '<div class="label">' + (S.day === 0 ? 'SENT TODAY' : 'SENT ON ' + esc(dayLabel(dayDate(S.day)).toUpperCase())) + '</div>';
    if (!items.length) { h += '<div class="hint">Nothing entered for this day yet.</div>'; }
    items.forEach(function (it) {
      h += '<button class="sentitem" data-a="goto" data-t="' + it.go + '" data-n="' + esc(it.n) + '"><div><div class="w">' + esc(it.who) + '</div><div class="d">' + esc(it.d) + '</div></div><div class="h">' + esc(it.h) + '</div></button>';
    });
    h += '<div class="hint">Tap a line to fix it. Use ‹ at the top to go back a day.</div>';
    return h;
  }

  // ---------- invoices: photos -> one PDF -> App Invoices folder + email to AP ----------
  function loadImg(src) { return new Promise(function (ok, bad) { var i = new Image(); i.onload = function () { ok(i); }; i.onerror = function () { bad(new Error('Could not read that photo')); }; i.src = src; }); }
  function toJpeg(img, maxSide, q) {
    var k = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
    var cv = document.createElement('canvas'); cv.width = Math.round(img.naturalWidth * k); cv.height = Math.round(img.naturalHeight * k);
    var cx = cv.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height); cx.drawImage(img, 0, 0, cv.width, cv.height);
    return new Promise(function (ok) { cv.toBlob(function (b) { ok(b); }, 'image/jpeg', q); }).then(function (b) {
      return b.arrayBuffer().then(function (buf) { return { bytes: new Uint8Array(buf), w: cv.width, h: cv.height, url: URL.createObjectURL(b) }; });
    });
  }
  function addPhoto(file) {
    var src = URL.createObjectURL(file);
    return loadImg(src).then(function (img) { return toJpeg(img, 1600, 0.65); }).then(function (pg) { URL.revokeObjectURL(src); S.inv.pages.push(pg); });
  }
  function makePdf(pages) {
    var enc = new TextEncoder(), parts = [], pos = 0, offs = [];
    function put(x) { var b = typeof x === 'string' ? enc.encode(x) : x; parts.push(b); pos += b.length; }
    function obj(n, body) { offs[n] = pos; put(n + ' 0 obj\n'); body(); put('\nendobj\n'); }
    var n = pages.length;
    put('%PDF-1.4\n'); put(new Uint8Array([37, 226, 227, 207, 211, 10]));
    obj(1, function () { put('<< /Type /Catalog /Pages 2 0 R >>'); });
    var kids = pages.map(function (p, i) { return (3 + i * 3) + ' 0 R'; }).join(' ');
    obj(2, function () { put('<< /Type /Pages /Kids [' + kids + '] /Count ' + n + ' >>'); });
    pages.forEach(function (p, i) {
      var land = p.w > p.h, W = land ? 792 : 612, H = land ? 612 : 792, m = 18;
      var k = Math.min((W - 2 * m) / p.w, (H - 2 * m) / p.h), dw = p.w * k, dh = p.h * k, x = (W - dw) / 2, y = (H - dh) / 2;
      var pn = 3 + i * 3, im = pn + 1, cn = pn + 2;
      var cs = 'q ' + dw.toFixed(2) + ' 0 0 ' + dh.toFixed(2) + ' ' + x.toFixed(2) + ' ' + y.toFixed(2) + ' cm /Im0 Do Q';
      obj(pn, function () { put('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ' + W + ' ' + H + '] /Resources << /XObject << /Im0 ' + im + ' 0 R >> >> /Contents ' + cn + ' 0 R >>'); });
      obj(im, function () { put('<< /Type /XObject /Subtype /Image /Width ' + p.w + ' /Height ' + p.h + ' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ' + p.bytes.length + ' >>\nstream\n'); put(p.bytes); put('\nendstream'); });
      obj(cn, function () { put('<< /Length ' + cs.length + ' >>\nstream\n' + cs + '\nendstream'); });
    });
    var total = 3 + n * 3, xref = pos;
    var x = 'xref\n0 ' + total + '\n0000000000 65535 f \n';
    for (var i = 1; i < total; i++) { x += ('0000000000' + offs[i]).slice(-10) + ' 00000 n \n'; }
    put(x + 'trailer\n<< /Size ' + total + ' /Root 1 0 R >>\nstartxref\n' + xref + '\n%%EOF\n');
    var out = new Uint8Array(pos), o = 0; parts.forEach(function (b) { out.set(b, o); o += b.length; });
    return out;
  }
  // Email attachments must stay under ~3 MB, so shrink the pages until the PDF fits.
  function buildPdf() {
    var pages = S.inv.pages, pdf = makePdf(pages), tries = 0;
    function shrink() {
      if (pdf.length < 2600000 || tries >= 4) { return Promise.resolve(pdf); }
      tries++;
      return Promise.all(pages.map(function (p) { return loadImg(p.url).then(function (img) { return toJpeg(img, Math.max(p.w, p.h) * 0.75, 0.55); }); }))
        .then(function (np) { pages = np; pdf = makePdf(np); return shrink(); });
    }
    return shrink();
  }
  function b64(bytes) { var s = '', CH = 0x8000; for (var i = 0; i < bytes.length; i += CH) { s += String.fromCharCode.apply(null, bytes.subarray(i, i + CH)); } return btoa(s); }
  function firstName() { var a = account(); var n = (a && (a.name || a.username)) || ''; return n.split(/[ @.]/)[0] || 'Field'; }
  function ymd(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
  function mailToken() {
    var acc = account(), req = { scopes: ['Mail.Send'], account: acc };
    return pca.acquireTokenSilent(req).catch(function () { return pca.acquireTokenPopup(req); })
      .then(function (r) { return r.accessToken; })
      .catch(function () { throw new Error('Email permission is not set up yet. Ask Brad'); });
  }
  function uploadPdf(pdf, name) {
    var path = C.invoiceFolder.split('/').concat([name]).map(encodeURIComponent).join('/');
    return token().then(function (t) {
      return fetch(driveUrl() + '/root:/' + path + ':/content?@microsoft.graph.conflictBehavior=rename', { method: 'PUT', headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/pdf' }, body: pdf });
    }).then(function (res) {
      if (!res.ok) { return res.text().then(function (t) { var m = t; try { m = JSON.parse(t).error.message; } catch (e) { /* keep */ } throw new Error('Saving the PDF: ' + res.status + ' ' + m); }); }
      return res.json();
    }).then(function (it) { return { name: it.name || name, url: it.webUrl || '' }; });
  }
  // Serial number = 1 more than the highest number at the front of any file already in the folder
  function nextSerial() {
    var path = C.invoiceFolder.split('/').map(encodeURIComponent).join('/');
    return rawGet(driveUrl() + '/root:/' + path + ':/children?$select=name&$top=999').then(function (r) {
      var max = 0;
      (r.value || []).forEach(function (it) { var m = /^INV-(\d+)/i.exec(it.name || ''); if (m) { max = Math.max(max, +m[1]); } });
      return max + 1;
    }).catch(function (e) { if (/^404/.test(e.message)) { return 1; } throw e; })
      .then(function (n) { return 'INV-' + ('0000' + n).slice(-4); });
  }
  function sendMail(pdf, f) {
    var inv = S.inv, who = firstName(), n = inv.pages.length, paid = inv.paid === 'paid';
    var P = 'margin:0 0 14px 0;';
    var html = '<div style="font-family:Calibri,Arial,sans-serif;font-size:15px;color:#17202B">' +
      '<p style="' + P + '">Cheryl,</p>' +
      '<p style="' + P + '">Please enter this invoice in QB.</p>' +
      '<p style="margin:0 0 6px 0"><b>Account:</b> ' + esc(inv.code) + '</p>' +
      '<p style="' + P + '"><b>Project:</b> ' + esc(inv.project) + '</p>' +
      '<p style="' + P + 'font-size:18px"><b style="color:' + (paid ? '#15803D' : '#B91C1C') + '">' + (paid ? 'PAID' : 'NOT PAID') + '</b></p>' +
      (inv.note.trim() ? '<p style="' + P + '"><b>Comments:</b> ' + esc(inv.note.trim()).replace(/\n/g, '<br>') + '</p>' : '') +
      '<p style="' + P + '">The PDF is attached (' + n + (n === 1 ? ' page' : ' pages') + ').<br>Saved as ' +
      (f.url ? '<a href="' + esc(f.url) + '">' + esc(f.name) + '</a>' : esc(f.name)) +
      ' in the <a href="' + esc(C.invoiceFolderUrl) + '">App Invoices folder</a>.</p>' +
      '<p style="margin:0">Thanks,<br>' + esc(who) + '</p></div>';
    var msg = { message: { subject: f.serial + ' for QB · ' + (paid ? 'PAID' : 'NOT PAID') + ' · ' + inv.code + ' · ' + shortProj(inv.project), body: { contentType: 'HTML', content: html },
      toRecipients: [{ emailAddress: { address: C.apEmail } }],
      attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: f.name, contentType: 'application/pdf', contentBytes: b64(pdf) }] }, saveToSentItems: true };
    return mailToken().then(function (t) {
      return fetch(GRAPH + '/me/sendMail', { method: 'POST', headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' }, body: JSON.stringify(msg) });
    }).then(function (res) {
      if (!res.ok) { return res.text().then(function (t) { var m = t; try { m = JSON.parse(t).error.message; } catch (e) { /* keep */ } throw new Error('Sending the email: ' + res.status + ' ' + m); }); }
    });
  }
  function doSendInvoice() {
    var inv = S.inv;
    if (inv.state === 'busy') { return; }
    if (inv.state === 'done') { S.inv = { pages: [], code: inv.code, project: inv.project, note: '', paid: '', file: '', state: '', msg: '' }; render(); return; }
    if (!inv.pages.length) { inv.state = 'err'; inv.msg = 'Take a photo of the invoice first.'; render(); return; }
    if (!inv.code) { inv.state = 'err'; inv.msg = 'Pick the account first.'; render(); return; }
    if (!inv.paid) { inv.state = 'err'; inv.msg = 'Tap Paid or Not paid first.'; render(); return; }
    inv.state = 'busy'; inv.msg = ''; render();
    var name = ' ' + ymd(new Date()) + ' ' + firstName() + ' ' + shortCode(inv.code) + ' ' + shortProj(inv.project) + (inv.paid === 'paid' ? ' PAID' : ' NOT PAID');
    name = name.replace(/["*:<>?\/\\|#%]/g, '-').replace(/\s+/g, ' ') + '.pdf';
    buildPdf().then(function (pdf) {
      var saved = inv.saved ? Promise.resolve(inv.saved) : nextSerial().then(function (sn) {
        return uploadPdf(pdf, sn + name).then(function (f) { f.serial = sn; inv.saved = f; inv.file = f.name; return f; });
      });
      return saved.then(function (f) { return sendMail(pdf, f); });
    }).then(function () { inv.state = 'done'; render(); })
      .catch(function (e) { inv.state = 'err'; inv.msg = 'Not sent: ' + e.message + '. Tap Send to try again.'; render(); });
  }
  function invoiceView() {
    var inv = S.inv, h = '', shot = '<input type="file" accept="image/*" capture="environment" data-a2="photo" hidden>';
    if (inv.state === 'done') {
      return '<div class="banner ok"><b>✓</b><div><b>Sent to ' + esc(C.apEmail) + '</b><br>Saved in App Invoices as ' + esc(inv.file) + '</div></div>' +
        '<div class="hint">Account ' + esc(inv.code) + ' · ' + (inv.paid === 'paid' ? 'Paid' : 'Not paid') + ' · ' + esc(shortProj(inv.project)) + ' · ' + inv.pages.length + (inv.pages.length === 1 ? ' page' : ' pages') + '</div>';
    }
    if (!inv.pages.length) {
      h += '<label class="shot">' + shot + '<span class="cam">📷</span><b>Take photo of invoice</b><span class="small">Add as many pages as you need</span></label>';
    } else {
      h += '<div class="thumbs">';
      inv.pages.forEach(function (p, i) { h += '<div class="thumb"><img src="' + p.url + '" alt="Page ' + (i + 1) + '"><span>' + (i + 1) + '</span><button class="tdel" data-a="pgdel" data-i="' + i + '" aria-label="Remove page ' + (i + 1) + '">✕</button></div>'; });
      h += '<label class="thumb add">' + shot + '<b>+</b><span class="small">Add page</span></label></div>';
      h += '<div class="hint">' + inv.pages.length + (inv.pages.length === 1 ? ' page' : ' pages') + ' · one PDF</div>';
    }
    h += '<div class="row"><select class="code" aria-label="Account" data-inv="code">' + (inv.code ? '' : '<option value="" selected>Pick account</option>') + options(S.codes, inv.code, shortCode) + '</select>' +
      '<select class="proj" aria-label="Project" data-inv="project">' + options(S.projects, inv.project, shortProj) + '</select></div>';
    h += '<div class="paid"><button class="who' + (inv.paid === 'paid' ? ' on' : '') + '" data-a="paid" data-v="paid">Paid</button>' +
      '<button class="who' + (inv.paid === 'notpaid' ? ' on' : '') + '" data-a="paid" data-v="notpaid">Not paid</button></div>';
    h += '<textarea class="note inv" rows="2" placeholder="Comments for the email (optional)" aria-label="Comments" data-invn="1">' + esc(inv.note) + '</textarea>';
    h += '<div class="hint">Goes to ' + esc(C.apEmail) + '</div>';
    if (inv.state === 'err' && inv.msg) { h += '<div class="banner warn">' + esc(inv.msg) + '</div>'; }
    return h;
  }
  var deferredPrompt = null;
  window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); deferredPrompt = e; render(); });
  window.addEventListener('appinstalled', function () { S.skipInstall = true; render(); });
  function isStandalone() { return (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) || window.navigator.standalone === true; }
  function isIOS() { return /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1); }
  function installView() {
    var h = '<div class="center" style="justify-content:flex-start;padding-top:calc(env(safe-area-inset-top) + 48px)"><div class="brand" style="color:#B45309">COASTAL COMFORT</div><div class="title">Daily hours</div>' +
      '<img src="icon-192.png" alt="" width="96" height="96" style="border-radius:22px">';
    if (deferredPrompt) {
      h += '<div>Put the app on your home screen.</div><button class="big" data-a="install">Install app</button>';
    } else if (isIOS()) {
      h += '<div style="font-size:18px;font-weight:700">Add it to your home screen</div>' +
        '<div class="steps"><div><b>1.</b> Tap the <b>Share</b> button <span class="shareicon">⬆︎</span> at the bottom of Safari</div>' +
        '<div><b>2.</b> Scroll down and tap <b>Add to Home Screen</b></div><div><b>3.</b> Tap <b>Add</b>, then open <b>Hours</b> from your home screen</div></div>' +
        '<div class="small">Use Safari. Other browsers on iPhone can\'t add it.</div>' +
        '<div class="pointer">⬇︎</div>';
    } else {
      h += '<div style="font-size:18px;font-weight:700">Add it to your home screen</div><div class="steps"><div>Tap <b>⋮</b> at the top right of Chrome, then <b>Add to Home screen</b> or <b>Install app</b>.</div></div>';
    }
    h += '<button class="linkbtn" data-a="skipinstall">Use it in the browser instead</button></div>';
    return h;
  }
  function render() {
    if (!isStandalone() && !S.skipInstall && S.stage !== 'setup') { app.innerHTML = installView(); return; }
    var active = document.activeElement && document.activeElement.getAttribute('data-k');
    if (S.stage === 'setup') {
      app.innerHTML = '<div class="center"><div class="title" style="color:#17202B">Almost ready</div><div>This app still needs its Microsoft 365 app ID in config.js.</div></div>'; return;
    }
    if (S.stage === 'signin' || S.stage === 'start') {
      app.innerHTML = '<div class="center"><div class="brand" style="color:#B45309">COASTAL COMFORT</div><div class="title">Daily hours</div>' +
        '<button class="big" data-a="signin">Sign in with Microsoft</button><div class="small">Use your Coastal Comfort work account. You only do this once.</div></div>'; return;
    }
    if (S.stage === 'loading' && !S.machines.length) {
      app.innerHTML = '<div class="center"><div class="title">Loading…</div><div class="small">Reading the hours workbook</div></div>'; return;
    }
    if (S.stage === 'error') {
      app.innerHTML = '<div class="center"><div class="title">Couldn\'t open the workbook</div><div class="small">' + esc(S.error) + '</div><button class="big" data-a="retry">Try again</button></div>'; return;
    }
    var d = dayDate(S.day);
    var isInv = S.tab === 'invoice';
    var body = S.tab === 'equip' ? equipView() : S.tab === 'labour' ? labourView() : isInv ? invoiceView() : sentView();
    var st = isInv ? S.inv.state : S.saveState;
    var saveCls = 'save' + (st === 'done' ? ' done' : st === 'err' ? ' err' : '');
    var saveTxt = isInv ? (st === 'busy' ? 'Sending…' : st === 'done' ? 'Sent ✓ · Do another' : 'Send')
      : (st === 'busy' ? 'Saving…' : st === 'done' ? 'Saved ✓' : 'Save');
    app.innerHTML =
      '<header><div class="top"><div><div class="brand">COASTAL COMFORT</div><div class="title">Daily hours</div></div>' +
      (isInv ? '' : '<div class="datebox"><button class="arrow" data-a="prev" aria-label="Previous day"' + (S.day <= -14 ? ' disabled' : '') + '>‹</button>' +
      '<div class="date' + (S.day ? ' past' : '') + '">' + esc(dayLabel(d)) + '</div>' +
      '<button class="arrow" data-a="next" aria-label="Next day"' + (S.day >= 0 ? ' disabled' : '') + '>›</button></div>') + '</div>' +
      '<div class="tabs"><button class="tab' + (S.tab === 'equip' ? ' on' : '') + '" data-a="tab" data-t="equip">Equipment</button>' +
      '<button class="tab' + (S.tab === 'labour' ? ' on' : '') + '" data-a="tab" data-t="labour">Hours</button>' +
      '<button class="tab' + (isInv ? ' on' : '') + '" data-a="tab" data-t="invoice">Invoice</button>' +
      '<button class="tab' + (S.tab === 'sent' ? ' on' : '') + '" data-a="tab" data-t="sent">Sent</button></div></header>' +
      '<main>' + body + (!isInv && S.saveState === 'err' && S.saveMsg ? '<div class="banner warn">' + esc(S.saveMsg) + '</div>' : '') + '</main>' +
      (S.tab === 'sent' ? '' : '<footer><button class="' + saveCls + '" data-a="' + (isInv ? 'sendinv' : 'save') + '"' + (st === 'busy' ? ' disabled' : '') + '>' + saveTxt + '</button></footer>');
    if (active) { var el = app.querySelector('[data-k="' + active + '"]'); if (el) { el.focus(); } }
  }

  // ---------- events ----------
  function edited() { if (S.saveState === 'done' || S.saveState === 'err') { S.saveState = ''; S.saveMsg = ''; var b = app.querySelector('.save'); if (b) { b.className = 'save'; b.textContent = 'Save'; } var w = app.querySelector('.banner.warn'); if (w) { w.remove(); } } }
  app.addEventListener('input', function (e) {
    if (e.target.getAttribute('data-invn')) { S.inv.note = e.target.value; return; }
    var k = e.target.getAttribute('data-k'); if (!k) { return; }
    var p = k.split(':'), kind = p[0], a = +p[1], b = +p[2], f = p[3];
    var line = kind === 'm' ? S.machines[a].rows[b] : S.lines[S.person][b];
    line[f] = e.target.value;
    edited();
    if (kind === 'p' && f === 'hours') { var t = app.querySelector('.total span:last-child'); if (t) { t.textContent = S.lines[S.person].reduce(function (x, l) { return x + num(l.hours); }, 0) + ' hrs'; } }
  });
  app.addEventListener('change', function (e) {
    var f = e.target.getAttribute('data-inv');
    if (f) { S.inv[f] = e.target.value; if (S.inv.state === 'err') { S.inv.state = ''; S.inv.msg = ''; } render(); return; }
    if (e.target.getAttribute('data-a2') === 'photo') {
      var files = Array.prototype.slice.call(e.target.files || []), ch = Promise.resolve();
      files.forEach(function (fl) { ch = ch.then(function () { return addPhoto(fl); }); });
      ch.then(function () { if (S.inv.state === 'err') { S.inv.state = ''; S.inv.msg = ''; } render(); })
        .catch(function (er) { S.inv.state = 'err'; S.inv.msg = er.message; render(); });
      return;
    }
    if (e.target.tagName === 'SELECT') { e.target.dispatchEvent(new Event('input', { bubbles: true })); } });
  app.addEventListener('click', function (e) {
    var t = e.target.closest('[data-a]'); if (!t) { return; }
    var a = t.getAttribute('data-a');
    if (a === 'install' && deferredPrompt) { deferredPrompt.prompt(); deferredPrompt.userChoice.then(function () { deferredPrompt = null; render(); }); return; }
    if (a === 'skipinstall') { S.skipInstall = true; render(); return; }
    if (a === 'signin') { pca.loginRedirect({ scopes: SCOPES }); return; }
    if (a === 'retry') { loadAll(); return; }
    if (a === 'save') { doSave(); return; }
    if (a === 'sendinv') { doSendInvoice(); return; }
    if (a === 'paid') { S.inv.paid = t.getAttribute('data-v'); if (S.inv.state === 'err') { S.inv.state = ''; S.inv.msg = ''; } render(); return; }
    if (a === 'pgdel') { var pg = S.inv.pages.splice(+t.getAttribute('data-i'), 1)[0]; if (pg) { URL.revokeObjectURL(pg.url); } S.inv.file = ''; S.inv.saved = null; render(); return; }
    if (a === 'tab') { S.tab = t.getAttribute('data-t'); S.saveState = ''; render(); return; }
    if (a === 'who') { S.person = t.getAttribute('data-n'); S.saveState = ''; render(); return; }
    if (a === 'goto') { S.tab = t.getAttribute('data-t'); if (t.getAttribute('data-n')) { S.person = t.getAttribute('data-n'); } render(); return; }
    if (a === 'prev' || a === 'next') { S.day += a === 'prev' ? -1 : 1; S.saveState = ''; buildDay(); render(); return; }
    if (a === 'split') { var m = S.machines[+t.getAttribute('data-i')], last = m.rows[m.rows.length - 1]; m.rows.push({ r: null, hours: '', code: last.code, project: last.project, note: '' }); edited(); render(); return; }
    if (a === 'addline') { var ls = S.lines[S.person], l2 = ls[ls.length - 1]; ls.push({ r: null, hours: '', code: l2.code, project: l2.project, note: '' }); edited(); render(); return; }
    if (a === 'del') {
      var kd = t.getAttribute('data-kind'), li = +t.getAttribute('data-i'), lj = +t.getAttribute('data-j');
      var arr = kd === 'm' ? S.machines[li].rows : S.lines[S.person];
      if (arr[lj].r) { arr[lj].hours = ''; arr[lj].removed = true; } else { arr.splice(lj, 1); }
      edited(); render(); return;
    }
    if (a === 'copy') {
      var s = curSerial();
      if (S.tab === 'equip') {
        var from = prevWorkday(s, S.eq);
        if (from) { var keep = S.machines; S.machines = machineForm(s, from).map(function (m, i) { var ex = keep[i].rows.filter(function (r) { return r.r; }); m.rows.forEach(function (r, j) { r.r = ex[j] ? ex[j].r : null; }); ex.slice(m.rows.length).forEach(function (r) { m.rows.push({ r: r.r, hours: '', code: r.code, project: r.project, note: '' }); }); return m; }); }
      } else {
        var rows = S.ppl[S.person] || [], f2 = prevWorkday(s, rows);
        if (f2) { var old = S.lines[S.person].filter(function (r) { return r.r; }), nl = personForm(S.person, s, f2); nl.forEach(function (r, j) { r.r = old[j] ? old[j].r : null; }); old.slice(nl.length).forEach(function (r) { nl.push({ r: r.r, hours: '', code: r.code, project: r.project, note: '' }); }); S.lines[S.person] = nl; }
      }
      edited(); render();
    }
  });

  // ---------- start ----------
  if (!C.clientId || C.clientId.indexOf('PASTE') === 0) { S.stage = 'setup'; render(); return; }
  setupMsal();
  pca.handleRedirectPromise().then(function () {
    if (account()) { loadAll(); } else { S.stage = 'signin'; render(); }
  }).catch(function (e) { S.stage = 'error'; S.error = e.message; render(); });
  document.addEventListener('visibilitychange', function () {
    // Always come back to today after the app has been away a while
    if (document.visibilityState === 'visible' && S.stage === 'ready' && S.lastDay !== today0().getTime()) { S.day = 0; S.lastDay = today0().getTime(); loadAll(); }
  });
  S.lastDay = today0().getTime();
  if ('serviceWorker' in navigator) { navigator.serviceWorker.register('sw.js').catch(function () {}); }
})();
