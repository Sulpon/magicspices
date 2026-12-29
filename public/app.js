/* Волшебное дерево — дашборд, помощник, страницы, настройки */
(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function lsGet(k, d) { try { var v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } }
  function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
  function toast(msg) { var t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; document.body.appendChild(t); setTimeout(function () { t.remove(); }, 3500); }
  var MON = ['янв', 'фев', 'мар', 'апр', 'май', 'июн', 'июл', 'авг', 'сен', 'окт', 'ноя', 'дек'];
  function mLabel(k) { return MON[k % 12] + ' ' + String(Math.floor(k / 12)).slice(2); }
  function mFull(k) { return Core.ymLabel(k) + ' ' + Core.ymYear(k); }
  function sum(o) { var s = 0; if (o) for (var k in o) s += +o[k] || 0; return s; }
  function nf(n, d) {
    if (n == null || !isFinite(n)) return '—';
    var r = Math.round(n * Math.pow(10, d || 0)) / Math.pow(10, d || 0);
    var parts = String(Math.abs(r)).split('.');
    return (r < 0 ? '−' : '') + parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ' ') + (parts[1] ? ',' + parts[1] : '');
  }
  function money(n) { var c = App.settings.currency || ''; return nf(n) + (c ? ' ' + c : ''); }
  function short(n) {
    var a = Math.abs(n);
    if (a >= 1e6) return nf(n / 1e6, 1) + ' млн';
    if (a >= 1e4) return nf(n / 1e3, 0) + ' тыс';
    return nf(n);
  }

  // ======================= API =======================
  var App = window.App = { key: lsGet('ms.key', ''), status: null, periods: [], settings: {}, pages: [], files: [], stock: [] };
  function api(path, opts) {
    opts = opts || {};
    var h = { 'x-site-key': App.key };
    if (opts.body !== undefined) h['content-type'] = 'application/json';
    return fetch('/api/' + path, { method: opts.method || 'GET', headers: h, body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined })
      .then(function (r) {
        return r.json().catch(function () { return {}; }).then(function (d) {
          if (r.status === 401) { showLogin('Пароль не подошёл или устарел. Введите его ещё раз.'); throw new Error('auth'); }
          if (!r.ok) throw new Error(d.error || ('Ошибка ' + r.status));
          return d;
        });
      });
  }
  App.api = api;
  var settingsTimer = null, settingsPatch = {};
  App.saveSettings = function (patch) {
    Object.assign(App.settings, patch); Object.assign(settingsPatch, patch);
    clearTimeout(settingsTimer);
    settingsTimer = setTimeout(function () {
      var p = settingsPatch; settingsPatch = {};
      api('settings', { method: 'PUT', body: p }).catch(function (e) { if (e.message !== 'auth') toast('Настройки не сохранились: ' + e.message); });
    }, 600);
  };
  App.savePeriod = function (p) {
    return api('periods/' + encodeURIComponent(p.id), { method: 'PUT', body: p }).then(function () {
      var i = App.periods.findIndex(function (x) { return x.id === p.id; });
      if (i >= 0) App.periods[i] = p; else App.periods.push(p);
      sortPeriods(); route(); return p;
    });
  };
  function toB64(u8) { var s = '', c = 0x8000; for (var i = 0; i < u8.length; i += c) s += String.fromCharCode.apply(null, u8.subarray(i, i + c)); return btoa(s); }
  function h36(str) { var h = 0; for (var i = 0; i < str.length; i++) h = (h * 31 + str.charCodeAt(i)) | 0; return (h >>> 0).toString(36); }
  App.uploadFile = function (periodId, kind, name, data) {
    var u8 = data instanceof Uint8Array ? data : new Uint8Array(data);
    if (u8.length > 3.4 * 1024 * 1024) return Promise.reject(new Error(name + ': больше 3,4 МБ'));
    var id = (periodId + '_' + kind + '_' + h36(kind === 'svodny' ? 'svodny' : name + u8.length)).replace(/[^A-Za-z0-9_-]/g, '_');
    return api('files/' + id, { method: 'PUT', body: { name: name, kind: kind, periodId: periodId, b64: toB64(u8) } }).then(function (r) {
      var i = App.files.findIndex(function (x) { return x.id === id; });
      if (i >= 0) App.files[i] = r.file; else App.files.push(r.file);
      return r.file;
    });
  };
  App.downloadFile = function (id) {
    return api('files/' + id).then(function (f) {
      var bin = atob(f.b64), u8 = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
      var url = URL.createObjectURL(new Blob([u8], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      var a = document.createElement('a'); a.href = url; a.download = f.name; a.style.display = 'none';
      document.body.appendChild(a); a.click(); setTimeout(function () { a.remove(); URL.revokeObjectURL(url); }, 1500);
    });
  };
  function sortPeriods() { App.periods.sort(function (a, b) { return a.months[a.months.length - 1] - b.months[b.months.length - 1]; }); }

  // ======================= вход =======================
  function showLogin(msg) {
    document.body.classList.add('locked');
    $('loginView').hidden = false; $('appView').hidden = true;
    $('loginErr').textContent = msg || '';
    setTimeout(function () { $('loginPass').focus(); }, 50);
  }
  $('loginForm').addEventListener('submit', function (e) {
    e.preventDefault();
    App.key = $('loginPass').value; lsSet('ms.key', App.key);
    loadAll();
  });
  $('logout').addEventListener('click', function () { App.key = ''; lsSet('ms.key', ''); showLogin(''); });

  function loadAll() {
    return Promise.all([api('periods'), api('settings'), api('pages'), api('files').catch(function () { return []; }), api('stock').catch(function (e) { if (e.message === 'auth') throw e; return []; })]).then(function (r) {
      App.periods = r[0] || []; App.settings = r[1] || {}; App.pages = r[2] || []; App.files = r[3] || []; App.stock = r[4] || [];
      sortPeriods();
      $('loginView').hidden = true; $('appView').hidden = false; document.body.classList.remove('locked');
      if (window.Calc) window.Calc.reload();
      route();
    }).catch(function (e) { if (e.message !== 'auth') showLogin('Сервер не отвечает: ' + e.message); });
  }

  // ======================= маршруты =======================
  var VIEWS = ['dash', 'stock', 'lots', 'ai', 'calc', 'pages', 'settings'];
  function route() {
    var h = (location.hash || '#dash').slice(1).split('/');
    var v = VIEWS.indexOf(h[0]) >= 0 ? h[0] : 'dash';
    VIEWS.forEach(function (x) { $('v-' + x).hidden = x !== v; });
    document.querySelectorAll('nav.tabs a').forEach(function (a) { a.setAttribute('aria-current', a.getAttribute('href') === '#' + (v === 'lots' ? 'stock' : v) ? 'page' : 'false'); });
    if (v === 'dash') renderDash();
    if (v === 'stock') renderMap();
    if (v === 'lots') renderStock();
    if (v === 'ai') renderAI();
    if (v === 'pages') renderPages(h[1]);
    if (v === 'settings') renderSettings();
  }
  window.addEventListener('hashchange', function () { route(); window.scrollTo(0, 0); });

  // ======================= склад: сроки =======================
  function todayMs() { var d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime(); }
  function daysLeft(exp) { var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(exp || ''); if (!m) return null; return Math.round((new Date(+m[1], +m[2] - 1, +m[3]).getTime() - todayMs()) / 864e5); }
  function fmtDate(exp) { var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(exp || ''); return m ? m[3] + '.' + m[2] + '.' + m[1] : ''; }
  function sumStock(it) {
    var r = { qty: 0, minD: null, minExp: '', noDate: false, expiredQty: 0, soonQty: 0, status: 'empty' };
    (it.lots || []).forEach(function (l) {
      var q = +l.qty || 0; r.qty += q;
      if (q <= 0) return;
      if (!l.exp) { r.noDate = true; return; }
      var d = daysLeft(l.exp);
      if (r.minD == null || d < r.minD) { r.minD = d; r.minExp = l.exp; }
      if (d < 0) r.expiredQty += q; else if (d <= 30) r.soonQty += q;
    });
    r.status = r.qty <= 0 ? 'empty' : r.minD == null ? 'none' : r.minD < 0 ? 'expired' : r.minD <= 30 ? 'soon' : r.minD <= 90 ? 'watch' : 'ok';
    return r;
  }
  function statusText(sm) {
    var d = sm.minD;
    if (sm.status === 'empty') return 'нет в наличии';
    if (sm.status === 'none') return 'срок не указан';
    if (sm.status === 'expired') return 'просрочено ' + (-d) + ' дн.';
    if (d === 0) return 'истекает сегодня';
    if (d > 120) return 'через ' + Math.floor(d / 30) + ' мес.';
    return 'через ' + d + ' дн.';
  }
  function stockHints() {
    var out = [];
    (App.stock || []).forEach(function (it) {
      var sm = sumStock(it), u = it.unit || 'шт';
      var lots = (it.lots || []).filter(function (l) { return (+l.qty || 0) > 0 && l.exp; });
      var exp = lots.filter(function (l) { return daysLeft(l.exp) < 0; }), soon = lots.filter(function (l) { var d = daysLeft(l.exp); return d >= 0 && d <= 30; });
      if (exp.length) out.push({ sev: 'critical', ic: '⌛', h: 'Просрочено: ' + it.name, b: nf(sm.expiredQty) + ' ' + u + ' с истёкшим сроком (' + exp.map(function (l) { return nf(+l.qty) + ' до ' + fmtDate(l.exp); }).join(', ') + '). Спишите или распродайте.' });
      if (soon.length) out.push({ sev: 'warning', ic: '⏳', h: 'Скоро истекает срок: ' + it.name, b: nf(sm.soonQty) + ' ' + u + ' (' + soon.map(function (l) { return nf(+l.qty) + ' до ' + fmtDate(l.exp) + ', через ' + daysLeft(l.exp) + ' дн.'; }).join('; ') + ').' });
    });
    return out;
  }

  // ======================= аналитика =======================
  function packOf(name) { var m = String(name).match(/[*\/х]\s*(\d{1,3})\s*(?:шт)?\s*(?:[^\d\/*]*)$/i); var n = m ? +m[1] : 0; return n >= 2 && n <= 200 ? n : 1; }
  function analyze(pid) {
    var P = App.periods;
    if (!P.length) return null;
    var idx = pid ? P.findIndex(function (p) { return p.id === pid; }) : P.length - 1;
    if (idx < 0) idx = P.length - 1;
    var cur = P[idx], prev = idx > 0 ? P[idx - 1] : null;
    var target = +App.settings.targetMonths || 2;
    // помесячно по всем периодам
    var months = {};
    P.forEach(function (p) {
      p.rows.forEach(function (r) {
        [['a', 'a'], ['vs', 'vs'], ['p', 'p'], ['aS', 'aS'], ['vsS', 'vsS'], ['pS', 'pS']].forEach(function (k) {
          var o = r[k[0]]; if (!o) return;
          for (var m in o) { months[m] = months[m] || { a: 0, vs: 0, p: 0, aS: 0, vsS: 0, pS: 0, money: false }; months[m][k[1]] += +o[m] || 0; if (k[0].slice(-1) === 'S') months[m].money = true; }
        });
      });
      p.months.forEach(function (m) { months[m] = months[m] || { a: 0, vs: 0, p: 0, aS: 0, vsS: 0, pS: 0, money: false }; });
    });
    var mkeys = Object.keys(months).map(Number).sort(function (a, b) { return a - b; });
    var prevMap = {};
    if (prev) prev.rows.forEach(function (r) { prevMap[Core.key(r.name)] = r; });
    var n = cur.months.length;
    var items = cur.rows.map(function (r) {
      var sales = sum(r.a) + sum(r.vs), rev = sum(r.aS) + sum(r.vsS);
      var avg = sales / n;
      var pr = prevMap[Core.key(r.name)], prevAvg = pr ? (sum(pr.a) + sum(pr.vs)) / prev.months.length : null;
      var pack = packOf(r.name);
      var need = avg > 0 ? Math.ceil(target * avg - Math.max(r.close, 0)) : 0;
      if (need > 0 && pack > 1) need = Math.ceil(need / pack) * pack;
      var lastIn = null; cur.months.forEach(function (m) { if (r.p && r.p[m]) lastIn = m; });
      return { name: r.name, unit: r.unit, open: r.open, close: r.close, sales: sales, a: sum(r.a), vs: sum(r.vs), receipts: sum(r.p), rev: rev,
        avg: avg, cover: avg > 0 ? r.close / avg : (r.close > 0 ? Infinity : 0), prevAvg: prevAvg, pack: pack, need: need > 0 ? need : 0, lastIn: lastIn, row: r };
    });
    var hints = [];
    items.forEach(function (it) {
      if (it.close < 0) hints.push({ sev: 'critical', ic: '!', h: 'Минус: ' + it.name, b: 'Остаток на ' + cur.closeLabel + ': ' + nf(it.close) + ' шт. Продано больше, чем было на складе и пришло — проверьте приход и названия.', it: it });
      else if (it.avg > 0 && it.cover < 1) hints.push({ sev: 'warning', ic: '↓', h: 'Заканчивается: ' + it.name, b: 'Остаток ' + nf(it.close) + ' шт — это ' + nf(it.cover, 1) + ' мес. продаж (в среднем ' + nf(it.avg) + ' шт/мес). Заказать ≈ ' + nf(it.need) + ' шт.', it: it });
    });
    items.forEach(function (it) {
      if (it.prevAvg != null && it.prevAvg >= 10 && it.avg < it.prevAvg * 0.6) hints.push({ sev: 'warning', ic: '↘', h: 'Продажи упали: ' + it.name, b: 'В среднем ' + nf(it.avg) + ' шт/мес против ' + nf(it.prevAvg) + ' в прошлом периоде (' + nf((it.avg / it.prevAvg - 1) * 100) + '%).', it: it });
    });
    items.forEach(function (it) {
      if (it.close > 0 && it.sales === 0) hints.push({ sev: 'info', ic: '·', h: 'Без продаж: ' + it.name, b: 'Лежит ' + nf(it.close) + ' шт, за период ни одной продажи.', it: it });
    });
    items.forEach(function (it) {
      if (it.prevAvg != null && it.prevAvg >= 10 && it.avg > it.prevAvg * 1.5) hints.push({ sev: 'good', ic: '↗', h: 'Рост продаж: ' + it.name, b: nf(it.avg) + ' шт/мес против ' + nf(it.prevAvg) + ' в прошлом периоде (+' + nf((it.avg / it.prevAvg - 1) * 100) + '%).', it: it });
    });
    hints = stockHints().concat(hints);
    var t = { close: 0, sales: 0, rev: 0, a: 0, vs: 0, receipts: 0, neg: 0, order: 0, dead: 0 };
    items.forEach(function (it) {
      t.close += it.close; t.sales += it.sales; t.rev += it.rev; t.a += it.a; t.vs += it.vs; t.receipts += it.receipts;
      if (it.close < 0) t.neg++; if (it.need > 0) t.order++; if (it.close > 0 && it.sales === 0) t.dead++;
    });
    var tp = null;
    if (prev) { tp = { sales: 0, rev: 0 }; prev.rows.forEach(function (r) { tp.sales += sum(r.a) + sum(r.vs); tp.rev += sum(r.aS) + sum(r.vsS); }); }
    var hasMoney = cur.rows.some(function (r) { return r.aS || r.vsS; });
    return { cur: cur, prev: prev, items: items, hints: hints, t: t, tp: tp, months: months, mkeys: mkeys, hasMoney: hasMoney, target: target };
  }
  App.analyze = analyze;

  // ======================= графики =======================
  var tipEl = null;
  function tip(html, x, y, box) {
    if (!tipEl) { tipEl = document.createElement('div'); tipEl.className = 'tip'; }
    if (html == null) { tipEl.remove(); return; }
    box.appendChild(tipEl); tipEl.innerHTML = html;
    var w = box.clientWidth, tw = tipEl.offsetWidth;
    tipEl.style.left = Math.min(Math.max(x, tw / 2 + 4), w - tw / 2 - 4) + 'px'; tipEl.style.top = (y - 8) + 'px';
  }
  // сгруппированные столбцы: categories × series
  function barChart(box, cats, series, fmtV, fmtTip) {
    var W = Math.max(box.clientWidth, 280), H = 240, padL = 52, padB = 26, padT = 10, padR = 8;
    var max = 0; series.forEach(function (s) { s.values.forEach(function (v) { if (v > max) max = v; }); });
    if (!max) { box.innerHTML = '<p class="small muted">Нет данных для графика.</p>'; return; }
    var step = Math.pow(10, Math.floor(Math.log10(max))), nice = Math.ceil(max / step) * step;
    if (nice / step > 6) step *= 2; nice = Math.ceil(max / step) * step;
    var ih = H - padT - padB, iw = W - padL - padR, gw = iw / cats.length, gap = 2, bw = Math.max(3, Math.min(26, (gw * 0.7 - gap * (series.length - 1)) / series.length));
    var y = function (v) { return padT + ih - v / nice * ih; };
    var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + esc(series.map(function (x) { return x.name; }).join(', ')) + '">';
    for (var g = 0; g <= nice + 1e-9; g += step) s += '<line class="gl" x1="' + padL + '" x2="' + (W - padR) + '" y1="' + y(g) + '" y2="' + y(g) + '"/><text x="' + (padL - 6) + '" y="' + (y(g) + 4) + '" text-anchor="end">' + esc(fmtV(g)) + '</text>';
    var every = Math.ceil(cats.length / Math.max(1, Math.floor(iw / 56)));
    cats.forEach(function (c, i) {
      var x0 = padL + i * gw + (gw - (bw * series.length + gap * (series.length - 1))) / 2;
      s += '<g data-i="' + i + '">';
      series.forEach(function (se, j) {
        var v = se.values[i] || 0, x = x0 + j * (bw + gap), yy = y(v), h = padT + ih - yy;
        if (h > 0) s += '<path d="M' + x + ' ' + (padT + ih) + 'V' + (yy + Math.min(4, h)) + 'q0 -' + Math.min(4, h) + ' ' + Math.min(4, bw / 2) + ' -' + Math.min(4, h) + 'H' + (x + bw - Math.min(4, bw / 2)) + 'q' + Math.min(4, bw / 2) + ' 0 ' + Math.min(4, bw / 2) + ' ' + Math.min(4, h) + 'V' + (padT + ih) + 'Z" fill="var(' + se.color + ')"/>';
      });
      s += '</g>';
      if (i % every === 0) s += '<text x="' + (padL + i * gw + gw / 2) + '" y="' + (H - 8) + '" text-anchor="middle">' + esc(c) + '</text>';
      s += '<rect class="hit" data-i="' + i + '" x="' + (padL + i * gw) + '" y="' + padT + '" width="' + gw + '" height="' + ih + '"/>';
    });
    s += '<line x1="' + padL + '" x2="' + (W - padR) + '" y1="' + (padT + ih) + '" y2="' + (padT + ih) + '" stroke="var(--muted)" stroke-width="1"/></svg>';
    box.innerHTML = s;
    box.querySelectorAll('.hit').forEach(function (r) {
      r.addEventListener('mousemove', function (e) {
        var i = +r.dataset.i, b = box.getBoundingClientRect();
        tip(fmtTip(i), e.clientX - b.left, e.clientY - b.top, box);
      });
      r.addEventListener('mouseleave', function () { tip(null); });
    });
  }
  function legend(series) { return '<div class="legend2">' + series.map(function (s) { return '<span><i style="background:var(' + s.color + ')"></i>' + esc(s.name) + '</span>'; }).join('') + '</div>'; }

  // ======================= дашборд =======================
  var dashState = { pid: null, unit: 'money', topBy: 'money' };
  function renderDash() {
    var box = $('dash');
    if (!App.periods.length) {
      box.innerHTML = '<div class="empty-state"><h2>Пока нет данных</h2><p class="muted">Дашборд строится по сохранённым сводным. Соберите сводный во вкладке «Сводный» и нажмите «Сохранить в дашборд», или загрузите уже готовый сводный Excel в «Настройках».</p>' +
        '<div class="row"><a class="lbtn primary" href="#calc">Собрать сводный</a><a class="lbtn" href="#settings">Загрузить готовый</a></div></div>';
      return;
    }
    var A = analyze(dashState.pid);
    if (!A.hasMoney && dashState.unit === 'money') dashState.unit = 'qty';
    var cur = A.cur, t = A.t, tp = A.tp;
    function delta(a, b) {
      if (b == null || !b) return '';
      var d = (a / b - 1) * 100;
      return '<span class="' + (d >= 0 ? 'up' : 'down') + '">' + (d >= 0 ? '▲ +' : '▼ ') + nf(d) + '%</span> к пред. периоду';
    }
    var html = '<div class="periodbar"><div style="display:grid;gap:2px"><span class="small muted">Период</span><span class="period">' + esc(cur.label) + '</span></div>' +
      '<div class="row"><label class="small muted" for="pSel">Показать</label><select id="pSel" class="btn" style="font:inherit;padding:7px 10px;border:1px solid var(--line);border-radius:8px;background:var(--surface);color:var(--ink)">' +
      App.periods.map(function (p) { return '<option value="' + esc(p.id) + '"' + (p.id === cur.id ? ' selected' : '') + '>' + esc(p.label) + (p.source === 'import' ? ' (импорт)' : '') + '</option>'; }).join('') + '</select></div></div>';
    var pf = App.files.filter(function (f) { return f.periodId === cur.id; });
    function fileRow(f) {
      return '<div class="row" style="justify-content:space-between;gap:8px;padding:6px 0;border-top:1px solid var(--line)"><span style="min-width:0;overflow-wrap:anywhere"><span class="badge">' + (f.kind === 'svodny' ? 'готовый сводный' : 'исходный') + '</span> ' + esc(f.name) + ' <span class="small muted">· ' + nf(f.size / 1024) + ' КБ · ' + new Date(f.added).toLocaleDateString('ru-RU') + '</span></span>' +
        '<span class="row"><button type="button" class="primary" data-fdl="' + esc(f.id) + '">Скачать</button><button type="button" class="ghost danger" data-fdel="' + esc(f.id) + '">' + (dashState.fdel === f.id ? 'Точно удалить?' : 'Удалить') + '</button></span></div>';
    }
    var others = {};
    App.files.forEach(function (f) { if (f.periodId !== cur.id) (others[f.periodId] = others[f.periodId] || []).push(f); });
    var labelOf = function (id) { var q = App.periods.find(function (x) { return x.id === id; }); return q ? q.label : id; };
    html += '<details class="panel" id="filesBox"' + (dashState.filesOpen ? ' open' : '') + '><summary style="cursor:pointer;font-weight:600">Excel-файлы: ' + esc(cur.label) + ' (' + pf.length + ')' + (App.files.length > pf.length ? ' · всего в архиве ' + App.files.length : '') + '</summary>' +
      '<p class="small muted" style="margin:8px 0 0">Файлы хранятся на сайте и видны всем, кто входит по паролю, с любого устройства.</p>' +
      (pf.length ? '<div style="display:grid;gap:6px;margin-top:10px">' + pf.map(fileRow).join('') + '</div>' : '<p class="small muted" style="margin:8px 0 0">Для этого периода файлов нет.</p>') +
      '<div class="field" style="margin-top:12px"><label for="arcAdd">Добавить Excel-файл в архив этого периода</label><input type="file" id="arcAdd" accept=".xlsx,.xls" multiple></div>' +
      Object.keys(others).sort().reverse().map(function (pid) {
        return '<h3 style="margin:16px 0 4px;font-size:15px">' + esc(labelOf(pid)) + ' <span class="small muted">(' + others[pid].length + ')</span></h3>' + others[pid].map(fileRow).join('');
      }).join('') + '</details>';
    html += '<div class="kpis">' +
      kpi('Остаток на ' + (cur.closeLabel || 'конец'), nf(t.close) + ' шт', A.items.length + ' позиций') +
      kpi('Продажи за период', nf(t.sales) + ' шт', delta(t.sales, tp && tp.sales) || ('А ' + nf(t.a) + ' · ВС ' + nf(t.vs))) +
      (A.hasMoney ? kpi('Выручка за период', short(t.rev) + (App.settings.currency ? ' ' + esc(App.settings.currency) : ''), delta(t.rev, tp && tp.rev) || 'А + ВС') : kpi('Выручка', '—', 'в этом периоде нет сумм')) +
      kpi('Приход', nf(t.receipts) + ' шт', 'за ' + cur.months.length + ' мес.') +
      kpi('Минус на конец', String(t.neg), t.neg ? 'позиций ушло в минус' : 'всё в порядке', t.neg ? 'alert' : '') +
      kpi('Пора заказать', String(t.order), 'запас меньше ' + A.target + ' мес.') + '</div>';
    html += '<div class="two">' +
      '<section class="panel"><div class="row spread"><h2>Продажи по месяцам</h2><div class="seg" id="unitSeg">' +
      (A.hasMoney || A.mkeys.some(function (m) { return A.months[m].money; }) ? '<button type="button" data-u="money" aria-pressed="' + (dashState.unit === 'money') + '">Деньги</button>' : '') +
      '<button type="button" data-u="qty" aria-pressed="' + (dashState.unit === 'qty') + '">Штуки</button></div></div>' +
      legend([{ name: 'Реализация А', color: '--s1' }, { name: 'Реал ВС', color: '--s2' }]) + '<div class="chart" id="chMonths"></div>' +
      (dashState.unit === 'money' && A.mkeys.some(function (m) { return !A.months[m].money; }) ? '<p class="small muted">За ' + A.mkeys.filter(function (m) { return !A.months[m].money; }).map(mLabel).join(', ') + ' сумм нет: эти месяцы загружены из готового Excel. Переключите на «Штуки», чтобы сравнить.</p>' : '') +
      '<details><summary class="small muted">Таблица</summary><div class="scrollbox" style="max-height:260px;margin-top:8px"><table class="dtable"><thead><tr><th>Месяц</th><th class="n">А, шт</th><th class="n">ВС, шт</th><th class="n">А, сумма</th><th class="n">ВС, сумма</th><th class="n">Приход, шт</th></tr></thead><tbody>' +
      A.mkeys.map(function (m) { var x = A.months[m]; return '<tr><td>' + esc(mFull(m)) + '</td><td class="n">' + nf(x.a) + '</td><td class="n">' + nf(x.vs) + '</td><td class="n">' + (x.money ? nf(x.aS) : '—') + '</td><td class="n">' + (x.money ? nf(x.vsS) : '—') + '</td><td class="n">' + nf(x.p) + '</td></tr>'; }).join('') +
      '</tbody></table></div></details></section>' +
      '<section class="panel"><div class="row spread"><h2>Топ-10 товаров</h2><div class="seg" id="topSeg">' +
      (A.hasMoney ? '<button type="button" data-t="money" aria-pressed="' + (dashState.topBy === 'money') + '">Выручка</button>' : '') +
      '<button type="button" data-t="qty" aria-pressed="' + (dashState.topBy === 'qty' || !A.hasMoney) + '">Штуки</button></div></div><div id="top"></div></section></div>';
    html += '<div class="two"><section class="panel"><div class="row spread"><h2>Что требует внимания</h2><span class="small muted">' + A.hints.length + '</span></div><div class="hints" id="hints"></div></section>' +
      '<section class="panel"><div class="row spread"><h2>Что заказать</h2><span class="small muted">запас на ' + A.target + ' мес.</span></div>' +
      '<div class="scrollbox" style="max-height:900px"><table class="dtable"><thead><tr><th>Товар</th><th class="n">Остаток</th><th class="n">шт/мес</th><th class="n">Хватит, мес</th><th class="n">Заказать</th></tr></thead><tbody>' +
      A.items.filter(function (i) { return i.need > 0; }).sort(function (a, b) { return a.cover - b.cover; }).map(function (i) {
        return '<tr><td class="link" data-prod="' + esc(i.name) + '">' + esc(i.name) + '</td><td class="n">' + nf(i.close) + '</td><td class="n">' + nf(i.avg) + '</td><td class="n">' + (i.close <= 0 ? '0' : isFinite(i.cover) ? nf(i.cover, 1) : '—') + '</td><td class="n"><b>' + nf(i.need) + '</b></td></tr>';
      }).join('') + '</tbody></table></div></section></div>';
    html += '<section class="panel"><div class="row spread"><h2>Товар</h2><span class="small muted">история по всем сохранённым периодам</span></div>' +
      '<div class="prod-search"><input type="search" id="prodQ" list="prodList" placeholder="Начните вводить название товара"><datalist id="prodList">' +
      A.items.map(function (i) { return '<option value="' + esc(i.name) + '">'; }).join('') + '</datalist></div></section>';
    box.innerHTML = html;

    $('pSel').onchange = function () { dashState.pid = this.value; renderDash(); };
    $('filesBox').ontoggle = function () { dashState.filesOpen = this.open; };
    $('arcAdd').onchange = function () {
      var list = Array.prototype.slice.call(this.files); if (!list.length) return;
      dashState.filesOpen = true; toast('Загружаю файлы…');
      Promise.all(list.map(function (f) { return f.arrayBuffer().then(function (buf) { return App.uploadFile(cur.id, 'source', f.name, buf); }).then(function () { return null; }, function (e) { return e.message; }); }))
        .then(function (errs) { errs = errs.filter(Boolean); toast(errs.length ? 'Не загрузились: ' + errs.join('; ') : 'Файлов добавлено: ' + list.length); renderDash(); });
    };
    box.querySelectorAll('[data-fdl]').forEach(function (b) { b.onclick = function () { b.disabled = true; App.downloadFile(b.dataset.fdl).then(function () { b.disabled = false; }, function (e) { b.disabled = false; toast(e.message); }); }; });
    box.querySelectorAll('[data-fdel]').forEach(function (b) {
      b.onclick = function () {
        var id = b.dataset.fdel;
        if (dashState.fdel !== id) { dashState.fdel = id; dashState.filesOpen = true; renderDash(); return; }
        dashState.fdel = null;
        api('files/' + id, { method: 'DELETE' }).then(function () { App.files = App.files.filter(function (f) { return f.id !== id; }); dashState.filesOpen = true; renderDash(); toast('Файл удалён'); }, function (e) { toast(e.message); });
      };
    });
    box.querySelectorAll('#unitSeg button').forEach(function (b) { b.onclick = function () { dashState.unit = b.dataset.u; renderDash(); }; });
    box.querySelectorAll('#topSeg button').forEach(function (b) { b.onclick = function () { dashState.topBy = b.dataset.t; renderDash(); }; });
    box.querySelectorAll('[data-prod]').forEach(function (td) { td.onclick = function () { openProduct(td.dataset.prod); }; });
    $('prodQ').onchange = function () { var v = this.value.trim(); if (A.items.some(function (i) { return i.name === v; })) openProduct(v); };

    // график
    var mk = A.mkeys, isM = dashState.unit === 'money';
    var cats = mk.map(mLabel);
    var ser = [{ name: 'Реализация А', color: '--s1', values: mk.map(function (m) { return isM ? A.months[m].aS : A.months[m].a; }) },
               { name: 'Реал ВС', color: '--s2', values: mk.map(function (m) { return isM ? A.months[m].vsS : A.months[m].vs; }) }];
    var drawMonths = function () {
      barChart($('chMonths'), cats, ser, short, function (i) {
        var x = A.months[mk[i]];
        return '<b>' + esc(mFull(mk[i])) + '</b><br>А: ' + (isM ? (x.money ? money(x.aS) : 'нет сумм') : nf(x.a) + ' шт') + '<br>ВС: ' + (isM ? (x.money ? money(x.vsS) : 'нет сумм') : nf(x.vs) + ' шт');
      });
    };
    drawMonths();
    lastDraw = drawMonths;

    // топ
    var byM = dashState.topBy === 'money' && A.hasMoney;
    var top = A.items.slice().sort(function (a, b) { return byM ? b.rev - a.rev : b.sales - a.sales; }).slice(0, 10);
    var mx = top.length ? (byM ? top[0].rev : top[0].sales) : 1;
    $('top').innerHTML = top.map(function (i) {
      var v = byM ? i.rev : i.sales;
      return '<div class="hbar"><span class="nm" data-prod="' + esc(i.name) + '" title="' + esc(i.name) + '">' + esc(i.name) + '</span><div class="track"><div class="fill" style="width:' + Math.max(1, v / mx * 100) + '%"></div></div><span class="val">' + (byM ? short(v) : nf(v)) + '</span></div>';
    }).join('');
    $('top').querySelectorAll('[data-prod]').forEach(function (el) { el.onclick = function () { openProduct(el.dataset.prod); }; });

    // подсказки
    var order = { critical: 0, warning: 1, info: 3, good: 2 };
    var hs = A.hints.slice().sort(function (a, b) { return order[a.sev] - order[b.sev]; });
    var SEVN = { critical: 'срочно', warning: 'внимание', info: 'к сведению', good: 'хорошо' };
    var showN = dashState.allHints ? hs.length : 12;
    $('hints').innerHTML = hs.length ? hs.slice(0, showN).map(function (h, k) {
      return '<div class="hint ' + h.sev + '"><span class="ic" aria-hidden="true">' + h.ic + '</span><div style="min-width:0"><div class="row" style="gap:6px"><span class="sev ' + h.sev + '">' + SEVN[h.sev] + '</span><span class="h">' + esc(h.h) + '</span></div><div class="b">' + esc(h.b) + '</div></div>' +
        '<button type="button" class="ghost" data-ask="' + k + '">Спросить</button></div>';
    }).join('') + (hs.length > showN ? '<button type="button" id="moreHints">Показать все (' + hs.length + ')</button>' : (dashState.allHints && hs.length > 12 ? '<button type="button" id="moreHints">Свернуть</button>' : '')) : '<p class="small muted">Ничего срочного.</p>';
    var mh = $('moreHints'); if (mh) mh.onclick = function () { dashState.allHints = !dashState.allHints; renderDash(); };
    $('hints').querySelectorAll('[data-ask]').forEach(function (b) {
      b.onclick = function () { var h = hs[+b.dataset.ask]; askAI('Разбери ситуацию: «' + h.h + '». ' + h.b + ' Что посоветуешь сделать?'); };
    });
  }
  function kpi(l, v, d, cls) { return '<div class="kpi ' + (cls || '') + '"><span class="l">' + esc(l) + '</span><span class="v">' + v + '</span><span class="d">' + (d || '') + '</span></div>'; }
  var lastDraw = null, rz = null;
  window.addEventListener('resize', function () { clearTimeout(rz); rz = setTimeout(function () { if (lastDraw && !$('v-dash').hidden) lastDraw(); }, 150); });

  function openProduct(name) {
    var k = Core.key(name), hist = [];
    App.periods.forEach(function (p) {
      var r = p.rows.find(function (x) { return Core.key(x.name) === k; });
      if (r) hist.push({ p: p, r: r });
    });
    var mk = {};
    hist.forEach(function (h) { h.p.months.forEach(function (m) { mk[m] = { a: (h.r.a || {})[m] || 0, vs: (h.r.vs || {})[m] || 0, p: (h.r.p || {})[m] || 0, s: ((h.r.aS || {})[m] || 0) + ((h.r.vsS || {})[m] || 0) }; }); });
    var keys = Object.keys(mk).map(Number).sort(function (a, b) { return a - b; });
    var back = document.createElement('div'); back.className = 'dialog-back';
    back.innerHTML = '<div class="dialog" role="dialog" aria-modal="true" aria-label="' + esc(name) + '"><div class="row spread"><h2>' + esc(name) + '</h2><button type="button" class="ghost" id="dlgClose">Закрыть</button></div>' +
      '<div class="kpis">' + hist.map(function (h) { return kpi(h.p.label, nf(h.r.close) + ' шт', 'остаток на ' + (h.p.closeLabel || 'конец')); }).join('') + '</div>' +
      legend([{ name: 'Реализация А', color: '--s1' }, { name: 'Реал ВС', color: '--s2' }]) + '<div class="chart" id="pChart"></div>' +
      '<div class="scrollbox" style="max-height:300px"><table class="dtable"><thead><tr><th>Месяц</th><th class="n">Приход</th><th class="n">А</th><th class="n">ВС</th><th class="n">Выручка</th></tr></thead><tbody>' +
      keys.map(function (m) { var x = mk[m]; return '<tr><td>' + esc(mFull(m)) + '</td><td class="n">' + nf(x.p) + '</td><td class="n">' + nf(x.a) + '</td><td class="n">' + nf(x.vs) + '</td><td class="n">' + (x.s ? nf(x.s) : '—') + '</td></tr>'; }).join('') +
      '</tbody></table></div><div class="row"><button type="button" class="primary" id="dlgAsk">Спросить помощника про этот товар</button></div></div>';
    document.body.appendChild(back);
    function close() { back.remove(); document.removeEventListener('keydown', onKey); }
    function onKey(e) { if (e.key === 'Escape') close(); }
    document.addEventListener('keydown', onKey);
    back.addEventListener('click', function (e) { if (e.target === back) close(); });
    $('dlgClose').onclick = close;
    $('dlgAsk').onclick = function () { close(); askAI('Проанализируй товар «' + name + '»: динамика продаж по каналам, остаток, хватит ли до следующей поставки и сколько заказать.'); };
    barChart($('pChart'), keys.map(mLabel), [{ name: 'А', color: '--s1', values: keys.map(function (m) { return mk[m].a; }) }, { name: 'ВС', color: '--s2', values: keys.map(function (m) { return mk[m].vs; }) }], nf,
      function (i) { var x = mk[keys[i]]; return '<b>' + esc(mFull(keys[i])) + '</b><br>А: ' + nf(x.a) + ' шт<br>ВС: ' + nf(x.vs) + ' шт<br>Приход: ' + nf(x.p) + ' шт'; });
    $('dlgClose').focus();
  }

  // ======================= помощник =======================
  var chat = lsGet('ms.chat', []), sending = false;
  var SUGGEST = ['Что заказать в первую очередь и сколько?', 'Какие товары продаются хуже, чем в прошлом периоде?', 'Сравни выручку А и ВС по месяцам', 'Почему некоторые позиции ушли в минус?', 'Какие 10 товаров дают больше всего выручки?'];
  function buildContext() {
    var P = App.periods; if (!P.length) return 'Данных пока нет.';
    var A = analyze(), L = [];
    L.push('Сохранённые периоды: ' + P.map(function (p) { return p.label + ' (остаток на начало ' + (p.openLabel || '?') + ', на конец ' + (p.closeLabel || '?') + (p.source === 'import' ? ', без сумм' : '') + ')'; }).join('; '));
    if (App.settings.currency) L.push('Валюта продаж: ' + App.settings.currency);
    L.push('\nПОМЕСЯЧНО — месяц; А шт; ВС шт; приход шт; А сумма; ВС сумма; приход сумма (валюта накладных поставщика)');
    A.mkeys.forEach(function (m) { var x = A.months[m]; L.push(mFull(m) + '; ' + x.a + '; ' + x.vs + '; ' + x.p + '; ' + (x.money ? Math.round(x.aS) : '-') + '; ' + (x.money ? Math.round(x.vsS) : '-') + '; ' + (x.money ? Math.round(x.pS) : '-')); });
    var cur = A.cur;
    L.push('\nТОВАРЫ — последний период «' + cur.label + '». Колонки: название; остаток на начало; приход; продажи А; продажи ВС; выручка; остаток на ' + cur.closeLabel + '; продажи по месяцам ' + cur.months.map(mLabel).join('/') + ' (А+ВС)');
    A.items.forEach(function (i) {
      L.push(i.name + '; ' + nf(i.open) + '; ' + i.receipts + '; ' + i.a + '; ' + i.vs + '; ' + Math.round(i.rev) + '; ' + i.close + '; ' + cur.months.map(function (m) { return ((i.row.a || {})[m] || 0) + ((i.row.vs || {})[m] || 0); }).join('/'));
    });
    P.slice(0, -1).reverse().slice(0, 3).forEach(function (p) {
      L.push('\nТОВАРЫ — более ранний период «' + p.label + '»: название; продажи А+ВС; остаток на ' + (p.closeLabel || 'конец'));
      p.rows.forEach(function (r) { var s = sum(r.a) + sum(r.vs); if (s || r.close) L.push(r.name + '; ' + s + '; ' + r.close); });
    });
    if ((App.stock || []).length) {
      L.push('\nСКЛАД (ручной учёт партий со сроками окончания; сегодня ' + fmtDate(todayIso()) + '). Колонки: позиция; единица; всего; партии «количество до срока»:');
      App.stock.forEach(function (it) {
        L.push(it.name + '; ' + (it.unit || 'шт') + '; ' + nf(sumStock(it).qty) + '; ' + (perBoxOf(it) ? '[в коробке ' + perBoxOf(it) + '] ' : '') + (it.lots || []).map(function (l) { return nf(+l.qty || 0) + (l.exp ? ' до ' + fmtDate(l.exp) : ' без срока'); }).join(', '));
      });
    }
    L.push('\nПОДСКАЗКИ СИСТЕМЫ (запас ' + A.target + ' мес.):');
    A.hints.slice(0, 80).forEach(function (h) { L.push('- ' + h.h + ': ' + h.b); });
    return L.join('\n').slice(0, 140000);
  }
  function md(text) {
    var lines = esc(text).split('\n'), out = '', list = null, tbl = null;
    function flush() { if (list) { out += '</' + list + '>'; list = null; } if (tbl) { out += '<table>' + tbl + '</table>'; tbl = null; } }
    lines.forEach(function (l) {
      var t = l.replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/`([^`]+)`/g, '<code>$1</code>');
      var mUl = t.match(/^\s*[-*•]\s+(.*)/), mOl = t.match(/^\s*\d+[.)]\s+(.*)/);
      if (/^\s*\|.*\|\s*$/.test(t)) {
        if (/^\s*\|[\s:|-]+\|\s*$/.test(t)) return;
        if (list) { out += '</' + list + '>'; list = null; }
        tbl = (tbl || '') + '<tr>' + t.trim().replace(/^\||\|$/g, '').split('|').map(function (c) { return '<td>' + c.trim() + '</td>'; }).join('') + '</tr>';
        return;
      }
      if (tbl) { out += '<table>' + tbl + '</table>'; tbl = null; }
      if (mUl || mOl) { var tp = mUl ? 'ul' : 'ol'; if (list !== tp) { if (list) out += '</' + list + '>'; out += '<' + tp + '>'; list = tp; } out += '<li>' + (mUl || mOl)[1] + '</li>'; return; }
      if (list) { out += '</' + list + '>'; list = null; }
      var h = t.match(/^#{1,4}\s+(.*)/);
      if (h) out += '<p><b>' + h[1] + '</b></p>'; else if (t.trim()) out += '<p>' + t + '</p>';
    });
    flush();
    return out;
  }
  function renderAI() {
    var on = App.status && App.status.ai;
    var box = $('ai');
    box.innerHTML = '<div class="row spread"><div style="display:grid;gap:4px"><h1>Помощник</h1><p class="sub">' +
      (on ? 'Задайте вопрос о складе и продажах. Помощник видит все сохранённые сводные и подсказки дашборда. Модель: ' + esc(App.status.model) + '.'
          : 'Чат с ChatGPT не настроен: добавьте ключ OPENAI_API_KEY в настройках Netlify. Подсказки на дашборде работают и без него.') + '</p></div>' +
      (chat.length ? '<button type="button" class="ghost" id="chatClear">Очистить переписку</button>' : '') + '</div>' +
      '<div class="chat"><div class="msgs" id="msgs">' +
      (chat.length ? chat.map(function (m) { return m.role === 'user' ? '<div class="msg-u">' + esc(m.content) + '</div>' : '<div class="msg-a">' + md(m.content) + '</div>'; }).join('')
                   : '<div class="chips">' + SUGGEST.map(function (s, i) { return '<button type="button" data-sg="' + i + '">' + esc(s) + '</button>'; }).join('') + '</div>') +
      (sending ? '<div class="msg-a muted">Думаю…</div>' : '') + '</div>' +
      '<form class="chat-input" id="chatForm"><textarea id="chatIn" placeholder="' + (on ? 'Например: что заказать к следующему месяцу?' : 'Чат выключен') + '"' + (on ? '' : ' disabled') + '></textarea>' +
      '<button class="primary" type="submit"' + (on && !sending ? '' : ' disabled') + '>Отправить</button></form></div>';
    box.querySelectorAll('[data-sg]').forEach(function (b) { b.onclick = function () { askAI(SUGGEST[+b.dataset.sg]); }; });
    var cl = $('chatClear'); if (cl) cl.onclick = function () { chat = []; lsSet('ms.chat', chat); renderAI(); };
    $('chatForm').onsubmit = function (e) { e.preventDefault(); var v = $('chatIn').value.trim(); if (v) askAI(v); };
    $('chatIn').onkeydown = function (e) { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); $('chatForm').requestSubmit(); } };
    var last = box.querySelector('.msgs > :last-child'); if (last && chat.length) last.scrollIntoView({ block: 'end' });
  }
  function askAI(q) {
    if (location.hash !== '#ai') location.hash = '#ai';
    if (!(App.status && App.status.ai)) { renderAI(); toast('Чат не настроен: нужен ключ OpenAI'); return; }
    if (sending) return;
    chat.push({ role: 'user', content: q }); sending = true; lsSet('ms.chat', chat); renderAI();
    api('chat', { method: 'POST', body: { messages: chat.slice(-12), context: buildContext() } }).then(function (d) {
      chat.push({ role: 'assistant', content: d.reply });
    }, function (e) {
      if (e.message !== 'auth') chat.push({ role: 'assistant', content: 'Не получилось получить ответ: ' + e.message });
    }).then(function () { sending = false; lsSet('ms.chat', chat.slice(-40)); if (!$('v-ai').hidden) renderAI(); });
  }
  App.askAI = askAI;

  // ======================= страницы =======================
  var pageEdit = null, pageDel = null;
  function slug(s) {
    var T = { а:'a',б:'b',в:'v',г:'g',д:'d',е:'e',ё:'e',ж:'zh',з:'z',и:'i',й:'y',к:'k',л:'l',м:'m',н:'n',о:'o',п:'p',р:'r',с:'s',т:'t',у:'u',ф:'f',х:'h',ц:'ts',ч:'ch',ш:'sh',щ:'sch',ъ:'',ы:'y',ь:'',э:'e',ю:'yu',я:'ya' };
    return String(s).toLowerCase().replace(/[а-яё]/g, function (c) { return T[c] || ''; }).replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 40) || 'page';
  }
  // ======================= карта склада =======================
  // Сама карта (товары и остатки) лежит в хранилище как обычная страница, а не в коде: репозиторий публичный.
  var MAP_ID = 'karta-sklada-spetsiy';
  function renderMap() {
    var box = $('map'), meta = App.pages.find(function (p) { return p.id === MAP_ID; });
    var lots = '<a href="#lots">Учёт партий и сроков</a>';
    if (!meta) {
      box.innerHTML = '<div class="row spread"><h1 style="margin:0">Склад</h1>' + lots + '</div>' +
        '<label class="drop" id="mapDrop" for="mapFile"><strong>Загрузить карту склада</strong><span class="small muted">Нажмите и выберите файл «Карта склада специй.html»</span><input type="file" id="mapFile" accept=".html,.htm"></label>';
      var drop = $('mapDrop');
      ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
      ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
      drop.addEventListener('drop', function (e) { uploadMap(e.dataTransfer.files[0]); });
    } else {
      box.innerHTML = '<div class="row spread"><h1 style="margin:0">Склад</h1><div class="row">' + lots +
        '<button type="button" class="ghost" id="mapNew">Обновить карту</button><input type="file" id="mapFile" accept=".html,.htm" hidden></div></div>' +
        '<p class="small muted" id="mapState" role="status">Загружаю карту…</p><iframe class="frame" id="mapFrame" title="Карта склада" sandbox="allow-scripts allow-same-origin"></iframe>';
      $('mapNew').onclick = function () { $('mapFile').click(); };
      api('pages/' + MAP_ID).then(function (p) { if (!$('mapFrame')) return; $('mapFrame').srcdoc = p.html; $('mapState').hidden = true; },
        function (e) { if ($('mapState')) $('mapState').textContent = 'Карта не загрузилась: ' + e.message; });
    }
    $('mapFile').onchange = function () { var f = this.files[0]; this.value = ''; uploadMap(f); };
  }
  function uploadMap(f) {
    if (!f) return;
    if (!/\.html?$/i.test(f.name)) { toast('Нужен файл .html'); return; }
    f.text().then(function (html) {
      if (!/<title>[^<]*Карта склада/i.test(html)) throw new Error('Это не карта склада. Выберите файл «Карта склада специй.html»');
      var dm = new DOMParser().parseFromString(html, 'text/html').querySelector('meta[name="description"]');
      return api('pages/' + MAP_ID, { method: 'PUT', body: { title: 'Карта склада специй', desc: dm ? dm.getAttribute('content') || '' : '', html: html } });
    }).then(function (r) {
      var i = App.pages.findIndex(function (p) { return p.id === MAP_ID; });
      if (i >= 0) App.pages[i] = r.page; else App.pages.push(r.page);
      toast('Карта загружена'); renderMap();
    }).catch(function (e) { if (e.message !== 'auth') toast(e.message); });
  }

  function renderPages(openId) {
    var box = $('pages');
    if (openId) {
      var meta = App.pages.find(function (p) { return p.id === openId; });
      box.innerHTML = '<div class="row spread"><div class="row"><a href="#pages">← Все страницы</a><b>' + esc(meta ? meta.title : openId) + '</b></div><span class="small muted" id="pgState">Загружаю…</span></div><iframe class="frame" id="pgFrame" title="' + esc(meta ? meta.title : '') + '" sandbox="allow-scripts allow-same-origin allow-downloads allow-forms allow-modals allow-popups"></iframe>';
      api('pages/' + encodeURIComponent(openId)).then(function (p) { $('pgFrame').srcdoc = p.html; $('pgState').textContent = ''; }, function (e) { $('pgState').textContent = e.message; });
      return;
    }
    box.innerHTML = '<div style="display:grid;gap:6px"><h1>Страницы</h1><p class="sub">Свои расчётные страницы в формате .html. Они хранятся на сайте и видны всем, у кого есть пароль.</p></div>' +
      '<div class="cards">' + App.pages.map(function (p) {
        if (pageEdit === p.id) return '<form class="pcard" data-form="' + esc(p.id) + '"><div class="field"><label for="pe_t">Название</label><input id="pe_t" value="' + esc(p.title) + '" maxlength="120" required></div>' +
          '<div class="field"><label for="pe_d">Описание</label><textarea id="pe_d" maxlength="400">' + esc(p.desc) + '</textarea></div><div class="row"><button class="primary" type="submit">Сохранить</button><button type="button" class="ghost" data-pa="cancel">Отмена</button></div></form>';
        return '<div class="pcard">' + (p.tag ? '<span class="badge">' + esc(p.tag) + '</span>' : '<span class="badge">страница</span>') +
          '<a class="t" href="#pages/' + esc(p.id) + '">' + esc(p.title) + '</a><span class="dd">' + esc(p.desc || '') + '</span>' +
          '<div class="menu"><button type="button" class="ghost" data-pa="edit" data-id="' + esc(p.id) + '">Изменить</button><button type="button" class="ghost" data-pa="replace" data-id="' + esc(p.id) + '">Заменить файл</button>' +
          '<button type="button" class="ghost danger" data-pa="del" data-id="' + esc(p.id) + '">' + (pageDel === p.id ? 'Точно удалить?' : 'Удалить') + '</button></div></div>';
      }).join('') +
      '<label class="pcard drop" id="pgDrop" for="pgFile" style="border-style:dashed;cursor:pointer"><span class="badge">новая</span><span class="t">Добавить .html-страницу</span><span class="dd">Перетащите файлы сюда или нажмите, чтобы выбрать.</span><span></span><input type="file" id="pgFile" accept=".html,.htm" multiple style="position:absolute;width:1px;height:1px;opacity:0"></label></div>' +
      '<input type="file" id="pgReplace" accept=".html,.htm" hidden>';
    var drop = $('pgDrop'), inp = $('pgFile');
    ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
    drop.addEventListener('drop', function (e) { uploadPages(e.dataTransfer.files); });
    inp.onchange = function () { uploadPages(inp.files); inp.value = ''; };
    $('pgReplace').onchange = function () {
      var f = this.files[0], id = this.dataset.id; this.value = ''; if (!f) return;
      var meta = App.pages.find(function (p) { return p.id === id; });
      f.text().then(function (html) { return api('pages/' + id, { method: 'PUT', body: { title: meta.title, desc: meta.desc, tag: meta.tag, html: html } }); })
        .then(function (r) { Object.assign(meta, r.page); toast('Страница заменена'); renderPages(); }, function (e) { toast(e.message); });
    };
    box.querySelectorAll('[data-pa]').forEach(function (b) {
      b.onclick = function () {
        var id = b.dataset.id, a = b.dataset.pa;
        if (a !== 'del') pageDel = null;
        if (a === 'edit') { pageEdit = id; renderPages(); }
        if (a === 'cancel') { pageEdit = null; renderPages(); }
        if (a === 'replace') { $('pgReplace').dataset.id = id; $('pgReplace').click(); }
        if (a === 'del') {
          if (pageDel !== id) { pageDel = id; renderPages(); return; }
          pageDel = null;
          api('pages/' + id, { method: 'DELETE' }).then(function () { App.pages = App.pages.filter(function (p) { return p.id !== id; }); renderPages(); toast('Страница удалена'); }, function (e) { toast(e.message); });
        }
      };
    });
    var form = box.querySelector('[data-form]');
    if (form) form.onsubmit = function (e) {
      e.preventDefault();
      var id = form.dataset.form, meta = App.pages.find(function (p) { return p.id === id; });
      api('pages/' + id).then(function (p) { return api('pages/' + id, { method: 'PUT', body: { title: $('pe_t').value.trim(), desc: $('pe_d').value.trim(), tag: meta.tag, html: p.html } }); })
        .then(function (r) { Object.assign(meta, r.page); pageEdit = null; renderPages(); }, function (er) { toast(er.message); });
    };
  }
  function uploadPages(list) {
    var fs = Array.prototype.filter.call(list, function (f) { return /\.html?$/i.test(f.name); });
    if (!fs.length) { toast('Нужны файлы .html'); return; }
    Promise.all(fs.map(function (f) {
      return f.text().then(function (html) {
        var doc = new DOMParser().parseFromString(html, 'text/html');
        var title = (doc.querySelector('title') && doc.querySelector('title').textContent.trim()) || f.name.replace(/\.html?$/i, '');
        var dm = doc.querySelector('meta[name="description"]'), desc = dm ? dm.getAttribute('content') || '' : '';
        var id = slug(title), n = 2; while (App.pages.some(function (p) { return p.id === id; })) id = slug(title) + '-' + n++;
        return api('pages/' + id, { method: 'PUT', body: { title: title, desc: desc, html: html } }).then(function (r) { App.pages.push(r.page); });
      });
    })).then(function () { toast(fs.length === 1 ? 'Страница добавлена' : 'Добавлено: ' + fs.length); renderPages(); }, function (e) { toast(e.message); renderPages(); });
  }

  // ======================= настройки =======================
  var perDel = null, imported = null, impName = '', impBuf = null;
  function renderSettings() {
    var box = $('settings');
    box.innerHTML = '<h1>Настройки</h1>' +
      '<section class="panel"><h2>Сохранённые сводные</h2><p class="small muted">По ним строятся дашборд и ответы помощника. Сводные из вкладки «Сводный» сохраняются вместе с суммами продаж; импорт готового Excel даёт только количества.</p>' +
      (App.periods.length ? '<div class="scrollbox" style="max-height:none"><table class="dtable"><thead><tr><th>Период</th><th>Источник</th><th class="n">Позиций</th><th>Сохранён</th><th></th></tr></thead><tbody>' +
        App.periods.map(function (p) { return '<tr><td>' + esc(p.label) + '</td><td>' + (p.source === 'import' ? 'импорт Excel' : 'расчёт') + '</td><td class="n">' + p.rows.length + '</td><td>' + new Date(p.savedAt).toLocaleDateString('ru-RU') + '</td><td><button type="button" class="ghost danger" data-pd="' + esc(p.id) + '">' + (perDel === p.id ? 'Точно удалить?' : 'Удалить') + '</button></td></tr>'; }).join('') +
        '</tbody></table></div>' : '<p class="muted">Пока ничего не сохранено.</p>') +
      '<div class="field"><label for="impFile">Загрузить готовый сводный (.xlsx)</label><input type="file" id="impFile" accept=".xlsx,.xls"></div><div id="impBox"></div></section>' +
      '<section class="panel"><h2>Расчёты</h2><div class="field"><label for="setCur">Валюта продаж (как подписывать суммы)</label><input id="setCur" maxlength="6" placeholder="например ₸" value="' + esc(App.settings.currency || '') + '"></div>' +
      '<div class="field"><label for="setTarget">Запас для заказа, месяцев</label><input id="setTarget" type="number" min="0.5" max="12" step="0.5" value="' + esc(App.settings.targetMonths || 2) + '"></div></section>' +
      '<section class="panel"><h2>Доступ</h2><p class="small muted">Пароль сайта задаётся в Netlify (переменная SITE_PASSWORD). Чат: ' + (App.status && App.status.ai ? 'включён, модель ' + esc(App.status.model) : 'выключен — нет OPENAI_API_KEY') + '.</p><div class="row"><button type="button" id="logout2">Выйти на этом устройстве</button></div></section>';
    box.querySelectorAll('[data-pd]').forEach(function (b) {
      b.onclick = function () {
        var id = b.dataset.pd;
        if (perDel !== id) { perDel = id; renderSettings(); return; }
        perDel = null;
        api('periods/' + id, { method: 'DELETE' }).then(function () { App.periods = App.periods.filter(function (p) { return p.id !== id; }); renderSettings(); toast('Удалено'); }, function (e) { toast(e.message); });
      };
    });
    $('setCur').onchange = function () { App.saveSettings({ currency: this.value.trim() }); };
    $('setTarget').onchange = function () { var v = parseFloat(this.value); if (v > 0) App.saveSettings({ targetMonths: v }); };
    $('logout2').onclick = function () { $('logout').click(); };
    $('impFile').onchange = function () {
      var f = this.files[0]; if (!f) return;
      f.arrayBuffer().then(function (buf) {
        impName = f.name; impBuf = buf;
        var ps = [];
        try { ps = Core.readPeriods(new Uint8Array(buf), f.name); } catch (e) { $('impBox').innerHTML = '<p class="err">Не удалось прочитать: ' + esc(e.message) + '</p>'; return; }
        if (!ps.length) { $('impBox').innerHTML = '<p class="err">Не нашёл в файле сводный: нужна таблица с «Номенклатура» и «Остатки на …».</p>'; return; }
        imported = ps;
        $('impBox').innerHTML = ps.map(function (p, i) {
          var ex = App.periods.some(function (x) { return x.id === p.id; });
          var tq = function (k) { return p.rows.reduce(function (a, r) { return a + sum(r[k]); }, 0); };
          return '<div class="row" style="justify-content:space-between;padding:8px 0;border-top:1px solid var(--line)"><span><b>' + esc(p.label) + '</b> · ' + p.rows.length + ' позиций · приход ' + nf(tq('p')) + ' · А ' + nf(tq('a')) + ' · ВС ' + nf(tq('vs')) + ' · остаток на ' + esc(p.closeLabel) + ' ' + nf(p.rows.reduce(function (a, r) { return a + r.close; }, 0)) + '</span>' +
            '<button type="button" class="primary" data-imp="' + i + '">' + (ex ? 'Заменить сохранённый' : 'Сохранить') + '</button></div>';
        }).join('');
        $('impBox').querySelectorAll('[data-imp]').forEach(function (b) {
          b.onclick = function () { b.disabled = true; var ip = imported[+b.dataset.imp]; App.savePeriod(ip).then(function () { return App.uploadFile(ip.id, 'svodny', impName, impBuf).catch(function (e) { toast('Файл не сохранился в архив: ' + e.message); }); }).then(function () { toast('Сохранено'); renderSettings(); }, function (e) { b.disabled = false; toast(e.message); }); };
        });
      });
    };
  }

  // ======================= склад =======================
  var stockState = Object.assign({ q: '', f: 'all', sort: 'name', open: {}, del: null }, lsGet('ms.stockui', {}));
  stockState.open = {}; stockState.del = null; stockState.q = '';
  var saveTimers = {}, pending = 0;
  function rid(p) { return p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }
  function todayIso() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
  function setSaveState(t) { var e = $('stSave'); if (e) e.textContent = t; }
  function saveStockItem(it, now) {
    clearTimeout(saveTimers[it.id]); pending++; setSaveState('Сохраняю…');
    function go() {
      return api('stock/' + encodeURIComponent(it.id), { method: 'PUT', body: { name: it.name, unit: it.unit, perBox: it.perBox == null ? null : it.perBox, lots: it.lots } })
        .then(function () { pending--; if (pending <= 0) { pending = 0; setSaveState('Всё сохранено'); } },
          function (e) { pending--; setSaveState('Не сохранилось'); if (e.message !== 'auth') toast('Склад не сохранился: ' + e.message); });
    }
    if (now) return go();
    saveTimers[it.id] = setTimeout(go, 500);
  }
  function perBoxOf(it) { if (it.perBox === 0) return 0; if (it.perBox != null && it.perBox > 0) return it.perBox; var n = packOf(it.name); return n > 1 ? n : 0; }
  function boxTxt(it, q) { var pb = perBoxOf(it); return pb ? nf(q / pb, 2) + ' кор.' : ''; }
  function stockItem(id) { return App.stock.find(function (x) { return x.id === id; }); }
  function latestClose() { var m = {}, P = App.periods[App.periods.length - 1]; if (P) P.rows.forEach(function (r) { m[Core.key(r.name)] = r.close; }); return m; }
  function newItem(name, unit, qty, exp) { return { id: rid('i'), name: name, unit: unit || 'шт', perBox: null, lots: [{ id: rid('l'), qty: qty || 0, exp: exp || '', note: '' }], updated: Date.now() }; }
  var STF = [['all', 'Все'], ['expired', 'Просрочено'], ['soon', '≤ 30 дн.'], ['watch', '≤ 90 дн.'], ['none', 'Без срока'], ['empty', 'Нет в наличии']];
  var inpCss = 'font:inherit;padding:5px 7px;border:1px solid var(--line);border-radius:6px;background:var(--surface);color:var(--ink);';

  function renderStock() {
    var box = $('stock');
    box.innerHTML = '<div class="periodbar"><div style="display:grid;gap:4px"><a href="#stock">← Карта склада</a><h1 style="margin:0">Учёт партий</h1></div><span class="small muted" id="stSave" aria-live="polite"></span></div>' +
      '<div class="kpis" id="stKpis"></div>' +
      '<section class="panel"><p class="small muted" style="margin:0 0 10px">Здесь вы сами ведёте остатки: у каждой позиции есть количество и срок окончания. Если товар пришёл несколькими партиями с разными сроками, откройте позицию (▸) и добавьте партии. Правки сохраняются сразу и видны всем.</p>' +
      '<div class="row" style="margin-bottom:10px;gap:8px">' +
      '<input id="stQ" type="search" placeholder="Найти позицию" style="' + inpCss + 'padding:8px 10px;min-width:180px;flex:1 1 180px">' +
      '<div class="seg" id="stF">' + STF.map(function (x) { return '<button type="button" data-f="' + x[0] + '">' + x[1] + '</button>'; }).join('') + '</div>' +
      '<label class="small muted row" style="gap:6px">Сортировать<select id="stS" style="' + inpCss + '"><option value="name">по названию</option><option value="exp">по сроку окончания</option><option value="qtyd">по количеству (больше сверху)</option><option value="qtya">по количеству (меньше сверху)</option></select></label></div>' +
      '<div class="row" style="margin-bottom:12px;gap:8px"><button type="button" class="primary" id="stAdd">+ Позиция</button><button type="button" id="stQuick" title="Вставьте строку вида: Приправа для рыбы лимонная 24 коробок 27.06, 5 коробок 24.05">Быстрый ввод партий</button><button type="button" id="stImp"></button><button type="button" id="stXlsx">Скачать .xlsx</button></div>' +
      '<div class="scrollbox" style="max-height:none"><table class="dtable"><thead><tr><th style="width:34px"></th><th>Позиция</th><th class="n">Количество</th><th>Срок окончания</th><th>Статус</th><th class="n">По сводному</th></tr></thead><tbody id="stBody"></tbody></table></div></section>';
    $('stQ').value = stockState.q; $('stS').value = stockState.sort;
    $('stQ').oninput = function () { stockState.q = this.value; drawStock(); };
    $('stS').onchange = function () { stockState.sort = this.value; lsSet('ms.stockui', { f: stockState.f, sort: stockState.sort }); drawStock(); };
    $('stF').onclick = function (e) { var b = e.target.closest('button[data-f]'); if (!b) return; stockState.f = b.dataset.f; lsSet('ms.stockui', { f: stockState.f, sort: stockState.sort }); drawStock(); };
    $('stAdd').onclick = openAddItem;
    $('stQuick').onclick = openQuickEntry;
    $('stImp').onclick = importFromSummary;
    $('stXlsx').onclick = exportStock;
    $('stBody').addEventListener('change', onStockChange);
    $('stBody').addEventListener('click', onStockClick);
    drawStock();
  }

  function missingFromSummary() {
    var P = App.periods[App.periods.length - 1]; if (!P) return [];
    var have = {}; App.stock.forEach(function (it) { have[Core.key(it.name)] = 1; });
    return P.rows.filter(function (r) { return r.close > 0 && !have[Core.key(r.name)]; });
  }

  function drawKpis() {
    var tot = 0, exp = 0, expQ = 0, soon = 0, none = 0;
    App.stock.forEach(function (it) { var sm = sumStock(it); tot += Math.max(sm.qty, 0); if (sm.expiredQty > 0) { exp++; expQ += sm.expiredQty; } if (sm.soonQty > 0) soon++; if (sm.noDate) none++; });
    $('stKpis').innerHTML = kpi('Позиций', String(App.stock.length), 'на складе') + kpi('Всего единиц', nf(tot), '') +
      kpi('Просрочено', String(exp), exp ? nf(expQ) + ' ед. — спишите' : 'нет', exp ? 'alert' : '') + kpi('Истекает за 30 дней', String(soon), soon ? 'позиций' : 'нет') + kpi('Срок не указан', String(none), none ? 'заполните даты' : 'у всех есть');
    var n = missingFromSummary().length, b = $('stImp');
    if (b) { b.textContent = n ? 'Добавить из сводного (' + n + ')' : 'Добавить из сводного'; b.disabled = !n; b.title = App.periods.length ? (n ? 'Добавит позиции с остатком из последнего сводного, которых ещё нет на складе' : 'Все позиции из сводного уже есть на складе') : 'Сначала сохраните сводный в дашборд'; }
  }

  function statusBadge(sm) { return '<span class="st-badge ' + sm.status + '">' + esc(statusText(sm)) + '</span>'; }

  function itemRow(it, close) {
    var sm = sumStock(it), single = it.lots.length === 1, l0 = it.lots[0] || {}, open = !!stockState.open[it.id], u = esc(it.unit || 'шт');
    var h = '<tr data-id="' + esc(it.id) + '"><td><button type="button" class="ghost" data-act="toggle" aria-expanded="' + open + '" aria-label="Партии и настройки позиции" title="Партии и настройки">' + (open ? '▾' : '▸') + '</button></td>' +
      '<td data-act="toggle" style="cursor:pointer">' + esc(it.name) + (it.lots.length > 1 ? ' <span class="badge">' + it.lots.length + ' парт.</span>' : '') + '</td>';
    if (single) {
      h += '<td class="n"><input type="number" step="any" data-f="qty" data-lot="' + esc(l0.id) + '" value="' + (l0.qty === 0 ? '0' : esc(l0.qty)) + '" aria-label="Количество: ' + esc(it.name) + '" style="' + inpCss + 'width:92px;text-align:right"> <span class="small muted">' + u + '</span><div class="small muted" data-role="box">' + esc(boxTxt(it, +l0.qty || 0)) + '</div></td>' +
        '<td><input type="date" data-f="exp" data-lot="' + esc(l0.id) + '" value="' + esc(l0.exp || '') + '" aria-label="Срок окончания: ' + esc(it.name) + '" style="' + inpCss + '"> <button type="button" class="ghost" data-act="split" title="Часть коробок — с другой датой окончания">+ другая дата</button></td>';
    } else {
      h += '<td class="n" data-role="qty"><b>' + nf(sm.qty) + '</b> <span class="small muted">' + u + '</span><div class="small muted">' + esc(boxTxt(it, sm.qty)) + '</div></td><td data-role="exp">' + (sm.minExp ? 'ближайший: ' + fmtDate(sm.minExp) : '<span class="muted">—</span>') + '</td>';
    }
    h += '<td data-role="st">' + statusBadge(sm) + '</td><td class="n muted" data-role="sv">' + svCell(it, sm, close) + '</td></tr>';
    if (open) h += editorRow(it);
    return h;
  }
  function svCell(it, sm, close) {
    var c = close[Core.key(it.name)];
    if (c == null) return '—';
    var d = sm.qty - c;
    return nf(c) + (Math.abs(d) > 1e-9 ? ' <span class="badge" title="Разница между складом и сводным">' + (d > 0 ? '+' : '') + nf(d, 2) + '</span>' : '');
  }
  function editorRow(it) {
    var h = '<tr class="st-ed" data-ed="' + esc(it.id) + '"><td></td><td colspan="5"><div style="display:grid;gap:10px;padding:6px 0 10px">' +
      '<div class="row" style="gap:8px"><label class="small muted">Название <input data-f="name" value="' + esc(it.name) + '" style="' + inpCss + 'min-width:260px"></label><label class="small muted">Единица <input data-f="unit" value="' + esc(it.unit || 'шт') + '" maxlength="12" style="' + inpCss + 'width:70px"></label><label class="small muted">Штук в коробке <input type="number" min="0" step="1" data-f="perbox" value="' + (perBoxOf(it) || '') + '" placeholder="не задано" style="' + inpCss + 'width:110px"></label></div>' +
      '<table class="dtable" style="max-width:720px"><thead><tr><th class="n">Коробок</th><th class="n">Количество</th><th>Срок окончания</th><th>Комментарий (партия, поставщик)</th><th></th></tr></thead><tbody>';
    var pbx = perBoxOf(it);
    it.lots.forEach(function (l) {
      h += '<tr data-lotrow="' + esc(l.id) + '"><td class="n"><input type="number" step="any" min="0" data-f="boxes" data-lot="' + esc(l.id) + '" value="' + (pbx ? Math.round((+l.qty || 0) / pbx * 100) / 100 : '') + '"' + (pbx ? '' : ' disabled title="Укажите, сколько штук в коробке"') + ' aria-label="Коробок в партии" style="' + inpCss + 'width:80px;text-align:right"></td><td class="n"><input type="number" step="any" data-f="qty" data-lot="' + esc(l.id) + '" value="' + esc(l.qty) + '" aria-label="Количество партии" style="' + inpCss + 'width:92px;text-align:right"></td>' +
        '<td><input type="date" data-f="exp" data-lot="' + esc(l.id) + '" value="' + esc(l.exp || '') + '" aria-label="Срок окончания партии" style="' + inpCss + '"> <span class="small muted" data-lotst="' + esc(l.id) + '">' + lotStatus(l) + '</span></td>' +
        '<td><input data-f="note" data-lot="' + esc(l.id) + '" value="' + esc(l.note || '') + '" maxlength="120" style="' + inpCss + 'width:100%;min-width:140px"></td>' +
        '<td><button type="button" class="ghost" data-act="rmlot" data-lot="' + esc(l.id) + '">Убрать</button></td></tr>';
    });
    h += '</tbody></table><div class="row" style="gap:8px"><button type="button" data-act="addlot">+ Партия</button><button type="button" class="ghost danger" data-act="delitem">' + (stockState.del === it.id ? 'Точно удалить позицию?' : 'Удалить позицию') + '</button></div></div></td></tr>';
    return h;
  }
  function lotStatus(l) {
    if (!l.exp) return '';
    var d = daysLeft(l.exp); if (d == null) return '';
    return d < 0 ? 'просрочено ' + (-d) + ' дн.' : d === 0 ? 'истекает сегодня' : 'через ' + d + ' дн.';
  }

  function drawStock() {
    drawKpis();
    var close = latestClose(), q = stockState.q.trim().toLowerCase();
    document.querySelectorAll('#stF button').forEach(function (b) { b.setAttribute('aria-pressed', String(b.dataset.f === stockState.f)); });
    var rows = App.stock.map(function (it) { return { it: it, sm: sumStock(it) }; }).filter(function (x) {
      if (q && x.it.name.toLowerCase().indexOf(q) < 0) return false;
      var f = stockState.f;
      if (f === 'expired') return x.sm.expiredQty > 0;
      if (f === 'soon') return x.sm.status === 'soon' || x.sm.status === 'expired';
      if (f === 'watch') return x.sm.status === 'watch' || x.sm.status === 'soon' || x.sm.status === 'expired';
      if (f === 'none') return x.sm.noDate;
      if (f === 'empty') return x.sm.status === 'empty';
      return true;
    });
    var cmp = {
      name: function (a, b) { return a.it.name.localeCompare(b.it.name, 'ru'); },
      exp: function (a, b) { var x = a.sm.minD == null ? 1e9 : a.sm.minD, y = b.sm.minD == null ? 1e9 : b.sm.minD; return x - y || a.it.name.localeCompare(b.it.name, 'ru'); },
      qtyd: function (a, b) { return b.sm.qty - a.sm.qty || a.it.name.localeCompare(b.it.name, 'ru'); },
      qtya: function (a, b) { return a.sm.qty - b.sm.qty || a.it.name.localeCompare(b.it.name, 'ru'); }
    }[stockState.sort] || null;
    if (cmp) rows.sort(cmp);
    $('stBody').innerHTML = rows.length ? rows.map(function (x) { return itemRow(x.it, close); }).join('') :
      '<tr><td colspan="6" class="muted" style="padding:18px">' + (App.stock.length ? 'Ничего не найдено.' : 'Склад пока пуст. Нажмите «Добавить из сводного», чтобы взять позиции и остатки из последнего сводного, или «+ Позиция», чтобы добавить вручную.') + '</td></tr>';
  }

  function refreshRow(it) {
    var tr = document.querySelector('#stBody tr[data-id="' + it.id + '"]'); if (!tr) return;
    var sm = sumStock(it), close = latestClose();
    tr.querySelector('[data-role="st"]').innerHTML = statusBadge(sm);
    tr.querySelector('[data-role="sv"]').innerHTML = svCell(it, sm, close);
    var qc = tr.querySelector('[data-role="qty"]'); if (qc) qc.innerHTML = '<b>' + nf(sm.qty) + '</b> <span class="small muted">' + esc(it.unit || 'шт') + '</span><div class="small muted">' + esc(boxTxt(it, sm.qty)) + '</div>';
    var bx = tr.querySelector('[data-role="box"]'); if (bx && it.lots[0]) bx.textContent = boxTxt(it, +it.lots[0].qty || 0);
    var ec = tr.querySelector('[data-role="exp"]'); if (ec) ec.innerHTML = sm.minExp ? 'ближайший: ' + fmtDate(sm.minExp) : '<span class="muted">—</span>';
    drawKpis();
  }

  function onStockChange(e) {
    var inp = e.target.closest('[data-f]'); if (!inp) return;
    var tr = inp.closest('tr[data-id], tr[data-ed]'), id = tr && (tr.dataset.id || tr.dataset.ed), it = id && stockItem(id); if (!it) return;
    var f = inp.dataset.f;
    if (f === 'name') {
      var nm = inp.value.trim(); if (!nm) { inp.value = it.name; return; }
      var dup = App.stock.find(function (x) { return x !== it && Core.key(x.name) === Core.key(nm); });
      if (dup) { toast('Позиция с таким названием уже есть'); inp.value = it.name; return; }
      it.name = nm;
    } else if (f === 'unit') { it.unit = inp.value.trim().slice(0, 12) || 'шт'; }
    else if (f === 'perbox') { var pv = parseFloat(String(inp.value).replace(',', '.')); it.perBox = isFinite(pv) && pv > 0 ? pv : 0; }
    else {
      var lot = it.lots.find(function (l) { return l.id === inp.dataset.lot; }); if (!lot) return;
      if (f === 'qty') {
        var v = parseFloat(String(inp.value).replace(',', '.')); lot.qty = isFinite(v) ? v : 0; if (!isFinite(v)) inp.value = '0';
        var bi = tr.querySelector('input[data-f="boxes"][data-lot="' + lot.id + '"]'), pb0 = perBoxOf(it); if (bi && pb0) bi.value = Math.round(lot.qty / pb0 * 100) / 100;
      }
      if (f === 'boxes') {
        var bv = parseFloat(String(inp.value).replace(',', '.')), pb1 = perBoxOf(it); if (!pb1) return;
        lot.qty = isFinite(bv) ? Math.round(bv * pb1 * 1000) / 1000 : 0;
        var qi = tr.querySelector('input[data-f="qty"][data-lot="' + lot.id + '"]'); if (qi) qi.value = lot.qty;
      }
      if (f === 'exp') { lot.exp = inp.value || ''; var ls = document.querySelector('[data-lotst="' + lot.id + '"]'); if (ls) ls.textContent = lotStatus(lot); }
      if (f === 'note') lot.note = inp.value.trim();
    }
    saveStockItem(it); refreshRow(it);
    if (f === 'name' || f === 'unit' || f === 'perbox') drawStock();
  }

  function onStockClick(e) {
    var b = e.target.closest('[data-act]'); if (!b) return;
    var tr = b.closest('tr[data-id], tr[data-ed]'), id = tr && (tr.dataset.id || tr.dataset.ed), it = id && stockItem(id); if (!it) return;
    var act = b.dataset.act;
    if (act === 'toggle') { stockState.open[id] = !stockState.open[id]; stockState.del = null; drawStock(); return; }
    if (act === 'split') { it.lots.push({ id: rid('l'), qty: 0, exp: '', note: '' }); stockState.open[id] = true; saveStockItem(it); drawStock(); toast('Добавлена вторая партия: укажите, сколько коробок с другой датой, и уменьшите количество в первой.'); return; }
    if (act === 'addlot') { it.lots.push({ id: rid('l'), qty: 0, exp: '', note: '' }); saveStockItem(it); drawStock(); return; }
    if (act === 'rmlot') {
      if (it.lots.length <= 1) { toast('У позиции должна остаться хотя бы одна партия. Чтобы убрать позицию целиком, нажмите «Удалить позицию».'); return; }
      it.lots = it.lots.filter(function (l) { return l.id !== b.dataset.lot; }); saveStockItem(it); drawStock(); return;
    }
    if (act === 'delitem') {
      if (stockState.del !== id) { stockState.del = id; drawStock(); return; }
      stockState.del = null; pending++; setSaveState('Удаляю…');
      api('stock/' + encodeURIComponent(id), { method: 'DELETE' }).then(function () {
        pending--; App.stock = App.stock.filter(function (x) { return x.id !== id; }); delete stockState.open[id]; setSaveState('Всё сохранено'); drawStock(); toast('Позиция удалена');
      }, function (er) { pending--; if (er.message !== 'auth') toast('Не удалилось: ' + er.message); });
    }
  }

  function openAddItem() {
    var back = document.createElement('div'); back.className = 'dialog-back';
    back.innerHTML = '<form class="dialog" style="max-width:460px"><h2 style="margin:0">Новая позиция</h2>' +
      '<label class="field"><span class="small muted">Название</span><input id="niName" required maxlength="200" autocomplete="off"></label>' +
      '<div class="row" style="gap:10px"><label class="field" style="max-width:150px"><span class="small muted">Количество</span><input id="niQty" type="number" step="any" value="0"></label>' +
      '<label class="field" style="max-width:110px"><span class="small muted">Единица</span><input id="niUnit" value="шт" maxlength="12"></label>' +
      '<label class="field" style="max-width:190px"><span class="small muted">Срок окончания</span><input id="niExp" type="date"></label></div>' +
      '<div class="row" style="justify-content:flex-end;gap:8px"><button type="button" id="niCancel">Отмена</button><button type="submit" class="primary">Добавить</button></div></form>';
    document.body.appendChild(back);
    var close = function () { back.remove(); };
    back.querySelector('#niCancel').onclick = close;
    back.addEventListener('mousedown', function (e) { if (e.target === back) close(); });
    back.querySelector('#niName').focus();
    back.querySelector('form').onsubmit = function (e) {
      e.preventDefault();
      var name = back.querySelector('#niName').value.trim(); if (!name) return;
      var dup = App.stock.find(function (x) { return Core.key(x.name) === Core.key(name); });
      if (dup) { stockState.open[dup.id] = true; stockState.q = name; $('stQ').value = name; close(); drawStock(); toast('Такая позиция уже есть — откройте её и добавьте партию'); return; }
      var q = parseFloat(back.querySelector('#niQty').value.replace(',', '.'));
      var it = newItem(name, back.querySelector('#niUnit').value.trim() || 'шт', isFinite(q) ? q : 0, back.querySelector('#niExp').value);
      App.stock.push(it); saveStockItem(it, true); close(); stockState.q = ''; $('stQ').value = ''; stockState.f = 'all'; drawStock(); toast('Позиция добавлена');
    };
  }


  // ---- быстрый ввод партий одной строкой ----
  function stems(t) {
    return String(t).toLowerCase().replace(/ё/g, 'е').split(/[^a-zа-я]+/).filter(function (w) { return w.length > 1; }).map(function (w) { return w.slice(0, 5); });
  }
  function bestMatches(text, n) {
    var q = stems(text); if (!q.length) return [];
    return App.stock.map(function (it) {
      var st = stems(it.name), hit = q.filter(function (w) { return st.indexOf(w) >= 0; }).length;
      return { it: it, score: hit / q.length, extra: st.filter(function (w) { return q.indexOf(w) < 0; }).length };
    }).filter(function (x) { return x.score >= 0.5; }).sort(function (a, b) { return b.score - a.score || a.extra - b.extra; }).slice(0, n || 8);
  }
  function parseBatches(text) {
    var re = /(\d+(?:[.,]\d+)?)\s*(коробк\S*|короб\S*|кор\.?|ящик\S*|шт\.?|штук\S*)?\s*(?:до|по|—|–|-|:)?\s*(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?(?!\d)/gi;
    var m, first = -1, lots = [], now = new Date(), t0 = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    while ((m = re.exec(text))) {
      if (first < 0) first = m.index;
      var d = +m[3], mo = +m[4], y = m[5] ? +m[5] : 0; if (y && y < 100) y += 2000;
      if (!y) y = t0.getFullYear();
      var dt = new Date(y, mo - 1, d);
      if (mo < 1 || mo > 12 || d < 1 || dt.getMonth() !== mo - 1) continue;
      lots.push({ qty: parseFloat(m[1].replace(',', '.')), units: /^(шт|штук)/i.test(m[2] || ''), exp: y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2), yearGiven: !!m[5] });
    }
    var name = (first < 0 ? text : text.slice(0, first)).replace(/[\s,;:—–-]+$/, '').trim();
    return { name: name, lots: lots };
  }
  function openQuickEntry() {
    var back = document.createElement('div'); back.className = 'dialog-back';
    back.innerHTML = '<form class="dialog" style="max-width:640px"><h2 style="margin:0">Быстрый ввод партий</h2>' +
      '<p class="small muted" style="margin:0">Вставьте одну строку: название, затем «количество коробок и дата окончания» через запятую. Например:<br><i>Приправа для рыбы лимонная 24 коробок 27.06, 5 коробок 24.05, 1 коробка 07.03, 20 коробок 08.09</i><br>Если год не указан, берётся текущий. Дальше проверьте разбор и нажмите «Записать».</p>' +
      '<label class="field" style="max-width:none"><span class="small muted">Строка</span><textarea id="qeText" rows="3" style="font:inherit;padding:8px 10px;border:1px solid var(--line);border-radius:8px;background:var(--surface);color:var(--ink);width:100%"></textarea></label>' +
      '<label class="field" style="max-width:none"><span class="small muted">Позиция на складе</span><input id="qeItem" list="qeList" autocomplete="off"><datalist id="qeList">' + App.stock.map(function (x) { return '<option value="' + esc(x.name) + '">'; }).join('') + '</datalist></label>' +
      '<div id="qeInfo" class="small"></div><div id="qeLots"></div>' +
      '<div class="row" style="gap:14px"><label class="small row" style="gap:6px"><input type="radio" name="qeMode" value="replace" checked> Заменить все партии позиции</label><label class="small row" style="gap:6px"><input type="radio" name="qeMode" value="add"> Добавить к существующим</label></div>' +
      '<div class="row" style="justify-content:flex-end;gap:8px"><button type="button" id="qeCancel">Отмена</button><button type="submit" class="primary" id="qeOk">Записать</button></div></form>';
    document.body.appendChild(back);
    var $q = function (id) { return back.querySelector('#' + id); }, rows = [], itemTouched = false;
    function close() { back.remove(); }
    $q('qeCancel').onclick = close; back.addEventListener('mousedown', function (e) { if (e.target === back) close(); });
    function curItem() { var v = $q('qeItem').value.trim().toLowerCase(); return App.stock.find(function (x) { return x.name.toLowerCase() === v; }); }
    function drawLots() {
      var it = curItem(), pb = it ? perBoxOf(it) : 0, needPb = rows.some(function (r) { return !r.units; }) && !pb;
      $q('qeInfo').innerHTML = !it ? '<span style="color:var(--neg-ink)">Позиция не выбрана: начните вводить название в поле выше.</span>' :
        'Позиция: <b>' + esc(it.name) + '</b>' + (pb ? ' · в коробке ' + pb + ' шт' : ' · <label>штук в коробке <input type="number" min="1" id="qePb" style="' + inpCss + 'width:80px"></label>');
      $q('qeLots').innerHTML = rows.length ? '<table class="dtable"><thead><tr><th class="n">Количество</th><th>Единица</th><th>Срок окончания</th><th>Штук</th><th></th></tr></thead><tbody>' + rows.map(function (r, i) {
        return '<tr><td class="n"><input type="number" step="any" min="0" data-i="' + i + '" data-k="qty" value="' + r.qty + '" style="' + inpCss + 'width:80px;text-align:right"></td>' +
          '<td><select data-i="' + i + '" data-k="units" style="' + inpCss + '"><option value="0"' + (r.units ? '' : ' selected') + '>коробок</option><option value="1"' + (r.units ? ' selected' : '') + '>штук</option></select></td>' +
          '<td><input type="date" data-i="' + i + '" data-k="exp" value="' + esc(r.exp) + '" style="' + inpCss + '"></td>' +
          '<td class="n muted">' + (r.units ? nf(r.qty) : pb ? nf(r.qty * pb) : '—') + '</td><td><button type="button" class="ghost" data-rm="' + i + '">Убрать</button></td></tr>';
      }).join('') + '</tbody></table>' : '<p class="small muted" style="margin:0">Партий пока не найдено: после названия нужны пары «количество … дата», например «5 коробок 24.05».</p>';
      var pbi = $q('qePb'); if (pbi) pbi.onchange = function () { var v = parseFloat(pbi.value); if (v > 0) { it.perBox = v; drawLots(); } };
      $q('qeLots').querySelectorAll('[data-i]').forEach(function (el) {
        el.onchange = function () { var r = rows[+el.dataset.i], k = el.dataset.k; if (k === 'qty') r.qty = parseFloat(el.value) || 0; else if (k === 'units') r.units = el.value === '1'; else r.exp = el.value; drawLots(); };
      });
      $q('qeLots').querySelectorAll('[data-rm]').forEach(function (b) { b.onclick = function () { rows.splice(+b.dataset.rm, 1); drawLots(); }; });
    }
    function parse() {
      var r = parseBatches($q('qeText').value); rows = r.lots;
      if (!itemTouched) { var m = bestMatches(r.name, 1); $q('qeItem').value = m.length ? m[0].it.name : r.name; }
      drawLots();
    }
    $q('qeText').oninput = parse; $q('qeItem').oninput = function () { itemTouched = true; drawLots(); };
    $q('qeText').focus();
    back.querySelector('form').onsubmit = function (e) {
      e.preventDefault();
      var it = curItem(); if (!it) { toast('Выберите позицию из списка'); return; }
      var pb = perBoxOf(it), good = rows.filter(function (r) { return r.exp && r.qty > 0; });
      if (!good.length) { toast('Нет партий для записи'); return; }
      if (good.some(function (r) { return !r.units; }) && !pb) { toast('Укажите, сколько штук в коробке'); return; }
      var lots = good.map(function (r) { return { id: rid('l'), qty: r.units ? r.qty : Math.round(r.qty * pb * 1000) / 1000, exp: r.exp, note: '' }; });
      var mode = back.querySelector('input[name="qeMode"]:checked').value;
      var old = mode === 'add' ? it.lots.filter(function (l) { return (+l.qty || 0) > 0 || l.exp; }) : [];
      it.lots = old.concat(lots).sort(function (a, b) { return (a.exp || '9') < (b.exp || '9') ? -1 : 1; });
      saveStockItem(it, true); stockState.open[it.id] = true; stockState.q = it.name; stockState.f = 'all'; $('stQ').value = it.name; close(); drawStock();
      toast('Записано партий: ' + lots.length + ' — ' + it.name);
    };
  }

  function importFromSummary() {
    var list = missingFromSummary(); if (!list.length) return;
    var b = $('stImp'); b.disabled = true;
    var items = list.map(function (r) { return newItem(r.name, r.unit || 'шт', r.close, ''); }), done = 0, i = 0, fail = 0;
    setSaveState('Добавляю ' + items.length + '…');
    function worker() {
      if (i >= items.length) return Promise.resolve();
      var it = items[i++];
      return api('stock/' + encodeURIComponent(it.id), { method: 'PUT', body: { name: it.name, unit: it.unit, perBox: null, lots: it.lots } })
        .then(function () { App.stock.push(it); done++; }, function () { fail++; })
        .then(function () { setSaveState('Добавлено ' + done + ' из ' + items.length); return worker(); });
    }
    Promise.all([worker(), worker(), worker(), worker(), worker()]).then(function () {
      setSaveState(fail ? 'Не добавилось: ' + fail : 'Всё сохранено'); drawStock();
      toast('Добавлено позиций: ' + done + '. Теперь впишите сроки окончания.');
      stockState.f = 'none'; lsSet('ms.stockui', { f: 'all', sort: stockState.sort }); drawStock();
    });
  }

  function exportStock() {
    if (!App.stock.length) { toast('Склад пуст'); return; }
    if (!window.ExcelJS) { toast('Библиотека Excel не загрузилась'); return; }
    var wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('Склад', { views: [{ state: 'frozen', ySplit: 1 }] });
    ws.columns = [{ header: 'Позиция', key: 'n', width: 56 }, { header: 'Ед.', key: 'u', width: 7 }, { header: 'Количество', key: 'q', width: 13 }, { header: 'Срок окончания', key: 'e', width: 16 }, { header: 'Дней до конца', key: 'd', width: 14 }, { header: 'Статус', key: 's', width: 18 }, { header: 'Комментарий', key: 'c', width: 28 }];
    ws.getRow(1).font = { bold: true }; ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE9EDEF' } };
    var FILL = { expired: 'FFFDE0E3', soon: 'FFFFF2C2', watch: 'FFFFF9E0', none: 'FFEDEDED' };
    App.stock.slice().sort(function (a, b) { return a.name.localeCompare(b.name, 'ru'); }).forEach(function (it) {
      (it.lots.length ? it.lots : [{ qty: 0, exp: '' }]).forEach(function (l) {
        var q = +l.qty || 0, d = l.exp ? daysLeft(l.exp) : null, st = q <= 0 ? 'empty' : d == null ? 'none' : d < 0 ? 'expired' : d <= 30 ? 'soon' : d <= 90 ? 'watch' : 'ok';
        var row = ws.addRow({ n: it.name, u: it.unit || 'шт', q: q, e: l.exp ? new Date(l.exp + 'T00:00:00Z') : null, d: d, s: statusText({ status: st, minD: d }), c: l.note || '' });
        row.getCell('e').numFmt = 'dd.mm.yyyy';
        if (FILL[st]) row.getCell('s').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: FILL[st] } };
      });
    });
    ws.autoFilter = { from: 'A1', to: 'G1' };
    wb.xlsx.writeBuffer().then(function (buf) {
      var url = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      var a = document.createElement('a'); a.href = url; a.download = 'Sklad_' + todayIso() + '.xlsx'; a.style.display = 'none';
      document.body.appendChild(a); a.click(); setTimeout(function () { a.remove(); URL.revokeObjectURL(url); }, 1500);
    }, function (e) { toast('Не удалось собрать файл: ' + e.message); });
  }

  // кнопка выбора файла на русском (родная подпись зависит от языка браузера)
  function ruFile(inp) {
    if (inp.dataset.ru) return; inp.dataset.ru = '1';
    inp.style.cssText = 'position:absolute;width:1px;height:1px;opacity:0;pointer-events:none';
    var b = document.createElement('button'), n = document.createElement('span');
    b.type = 'button'; b.textContent = 'Выбрать файл'; n.className = 'small muted'; n.textContent = ' Файл не выбран'; n.style.marginLeft = '8px';
    b.onclick = function () { inp.click(); };
    inp.addEventListener('change', function () { n.textContent = ' ' + (inp.files.length > 1 ? 'Файлов: ' + inp.files.length : inp.files[0] ? inp.files[0].name : 'Файл не выбран'); });
    inp.parentNode.insertBefore(b, inp); inp.parentNode.insertBefore(n, inp);
  }
  new MutationObserver(function () { document.querySelectorAll('#settings input[type=file], #dash input[type=file]').forEach(ruFile); })
    .observe(document.body, { childList: true, subtree: true });

  // ======================= запуск =======================
  fetch('/api/status').then(function (r) { return r.json(); }).then(function (st) {
    App.status = st;
    if (st.passwordSet && !App.key) { showLogin(''); return; }
    loadAll();
  }).catch(function () { showLogin('Сервер не отвечает. Проверьте, что сайт развёрнут вместе с функциями Netlify.'); });
})();
