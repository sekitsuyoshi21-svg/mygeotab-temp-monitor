/*
 * 温度モニター MyGeotab Add-In
 * Didcom TPM+ で設定した BLE 温度センサー（診断項目 "Remote probe 1〜4 temperature"）の
 * StatusData を MyGeotab API から読み、車両一覧・温度推移・逸脱履歴を表示する。
 * MyGeotab 外（ローカルでファイルを開いた場合）はデモデータで動作する。
 */
/* global geotab */
var geotab = window.geotab || { addin: {} };
geotab.addin = geotab.addin || {};

geotab.addin.didcomTemp = function () {
  'use strict';

  var PROFILES = {
    frozen: { min: -25, max: -18 },
    chilled: { min: 0, max: 10 },
    constant: { min: 15, max: 25 }
  };
  var DEFAULTS = { groupId: '', profile: 'frozen', min: -25, max: -18, minExcursionMin: 5, staleMinutes: 30, diagnostics: [], doorDiagnostics: [], doorInvert: false,
    riseRate: 3, riseWindowMin: 60, listW: 0, listCollapsed: false, cautionWidth: 8 };   // cautionWidth：上限の上の「注意」帯の幅（℃、冷凍なら -18〜-10℃）
  var CAUTION_FILL = 'rgba(250,204,21,.22)', CAUTION_SWATCH = 'rgba(250,204,21,.6)';   // listW：車両一覧の幅（0＝標準）   // 急上昇：過去60分の変化が +3℃/時 以上
  var RISE_COLOR = 'rgba(234,88,12,.35)';
  var DOOR_COLOR = 'rgba(234,179,8,.28)', DOOR_LOOKBACK_MS = 15 * 60000; // 逸脱開始の15分前までのドア開を関連ありとみなす
  var COLORS = ['#2563eb', '#ea580c', '#16a34a', '#9333ea'];
  var AUTO_MS = 5 * 60 * 1000;
  var VERSION = '0.19.1';

  var api = null, demo = false, storageKey = 'didcomTemp:demo';
  var settings = Object.assign({}, DEFAULTS);
  var data = null;            // { vehicles, diagnostics, series: {devId: {diagId: [{t, v}]}} }
  var selectedId = null, timer = null, loading = false;
  var root, $ = function (id) { return document.getElementById(id); };

  // ---------- ユーティリティ ----------
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function fmtT(d) { return d ? d.toLocaleString('ja-JP', { timeZone: 'Asia/Tokyo', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' }) : '-'; }
  function fmtDur(ms) {
    var m = Math.round(ms / 60000);
    if (m < 60) return m + '分';
    if (m < 1440) return Math.floor(m / 60) + '時間' + (m % 60) + '分';
    return Math.floor(m / 1440) + '日' + Math.floor((m % 1440) / 60) + '時間' + (m % 60) + '分';   // 24時間以上は日数で
  }
  function fmtV(v) { return v == null ? '-' : v.toFixed(1) + '℃'; }
  function ago(d) { if (!d) return '-'; var m = Math.round((Date.now() - d) / 60000); return m < 1 ? 'たった今' : m < 60 ? m + '分前' : m < 1440 ? Math.floor(m / 60) + '時間前' : Math.floor(m / 1440) + '日前'; }
  // 「Remote probe 1 temperature」/「リモートプローブ1温度」など英語・日本語どちらの名称にも対応
  var PROBE_RE = /(remote\s*probe|リモート\s*プローブ|プローブ)\s*#?\s*([1-4])/i;
  function isProbeTemp(name) { return PROBE_RE.test(name || '') && /(temperature|温度)/i.test(name || '') && !/(error|alarm|open|short|エラー|アラーム|断線|短絡)/i.test(name || ''); }
  function sensorLabel(name) {
    var m = PROBE_RE.exec(name || '') || /RemoteProbe([1-4])TemperatureId/.exec(name || '');
    return m ? '温度' + m[m.length - 1] : name;
  }
  function call(method, params) { return new Promise(function (res, rej) { api.call(method, params, res, rej); }); }
  function multi(calls) { return new Promise(function (res, rej) { api.multiCall(calls, res, rej); }); }
  function showMsg(text, info) { var el = $('dt-message'); el.textContent = text; el.className = 'dt-message' + (info ? ' info' : ''); el.hidden = !text; }

  function loadSettings() {
    try { var s = JSON.parse(localStorage.getItem(storageKey)); if (s) settings = Object.assign({}, DEFAULTS, s); } catch (e) { /* ignore */ }
  }
  function saveSettings() { try { localStorage.setItem(storageKey, JSON.stringify(settings)); } catch (e) { /* ignore */ } }

  // ---------- データ取得（ライブ） ----------
  function findDiagnostics(query) {
    var names = query ? ['%' + query + '%'] : ['%プローブ%', '%probe%'];
    return multi(names.map(function (n) { return ['Get', { typeName: 'Diagnostic', search: { name: n }, resultsLimit: 200 }]; }))
      .then(function (results) {
        var seen = {}, out = [];
        results.forEach(function (list) { list.forEach(function (d) { if (!seen[d.id]) { seen[d.id] = 1; out.push({ id: d.id, name: d.name }); } }); });
        return out.sort(function (a, b) { return a.name.localeCompare(b.name); });
      });
  }

  // GeotabのKnownId（言語に依存しない固定ID）で検出。失敗時は名称検索にフォールバック。
  var PROBE_IDS = ['RemoteProbe1TemperatureId', 'RemoteProbe2TemperatureId', 'RemoteProbe3TemperatureId', 'RemoteProbe4TemperatureId'];
  var detectInfo = '';
  function detectProbes() {
    var byId = Promise.all(PROBE_IDS.map(function (id) {
      return call('Get', { typeName: 'Diagnostic', search: { id: id } })
        .then(function (list) { return list && list.length ? { id: list[0].id || id, name: list[0].name || id } : null; },
              function () { return null; });
    })).then(function (r) { return r.filter(Boolean); });
    return byId.then(function (found) {
      if (found.length) { detectInfo = '固定ID ' + found.length + '件'; return found; }
      return findDiagnostics('プローブ').then(function (list) {
        var hit = list.filter(function (d) { return isProbeTemp(d.name); });
        detectInfo = '固定ID 0件 / 名称検索 ' + list.length + '件中 ' + hit.length + '件該当';
        return hit;
      }, function (e) { detectInfo = '固定ID 0件 / 名称検索エラー：' + (e && e.message || e); return []; });
    });
  }

  // TPM+の接点センサー（診断「Contact sensor 1/2」）を検出。固定IDは推定のため、名称検索でも補完。
  var DOOR_IDS = ['ContactSensor1Id', 'ContactSensor2Id'];
  var DOOR_RE = /(contact\s*sensor|コンタクト\s*センサー?|接触\s*センサー?|接点\s*センサー?)\s*#?\s*([12])/i;
  function isDoorDiag(name) { return DOOR_RE.test(name || '') && !/(error|alarm|fault|battery|障害|エラー|アラーム|切断|電池|バッテリ)/i.test(name || ''); }
  function detectDoors() {
    return Promise.all(DOOR_IDS.map(function (id) {
      return call('Get', { typeName: 'Diagnostic', search: { id: id } })
        .then(function (l) { return l && l.length ? { id: l[0].id || id, name: l[0].name || id } : null; }, function () { return null; });
    })).then(function (found) {
      found = found.filter(Boolean);
      if (found.length) return found;
      return multi(['%Contact sensor%', '%コンタクト%', '%接触センサー%', '%接点センサー%'].map(function (n) {
        return ['Get', { typeName: 'Diagnostic', search: { name: n }, resultsLimit: 200 }];
      })).then(function (results) {
        var seen = {}, out = [];
        results.forEach(function (l) { l.forEach(function (d) { if (!seen[d.id] && isDoorDiag(d.name)) { seen[d.id] = 1; out.push({ id: d.id, name: d.name }); } }); });
        return out;
      }, function () { return []; });
    });
  }

  function loadLive(range) {
    var ready = settings.diagnostics.length ? Promise.resolve() :
      detectProbes().then(function (list) {
        // 初回: リモートプローブ1〜4温度（KnownId: RemoteProbeNTemperatureId）を自動選択
        settings.diagnostics = list;
        if (list.length) saveSettings();
      });
    // ドアセンサーは未設定かつ一度も自動設定していない場合のみ自動検出（利用者が外した選択は尊重）
    if (!(settings.doorDiagnostics || []).length && !settings.doorAutoDone) {
      ready = ready.then(detectDoors).then(function (list) {
        if (list.length) { settings.doorDiagnostics = list; settings.doorAutoDone = true; saveSettings(); }
      });
    }
    return ready.then(function () {
      if (!settings.diagnostics.length) { var e = new Error('温度センサーの診断項目が自動検出できませんでした（' + detectInfo + '）。「設定」から対象の診断項目を検索して選んでください。'); e.info = true; throw e; }
      var now = new Date(range.to), from = new Date(range.from);   // now は期間の終わり（過去の期間ではその時刻）
      var calls = [['Get', { typeName: 'Device', search: { fromDate: from.toISOString() }, resultsLimit: 5000 }]];
      var groupsP = call('Get', { typeName: 'Group' }).then(null, function () { return []; });   // グループ（会社・営業所など）。取れなくても動作は続ける
      settings.diagnostics.forEach(function (d) {
        calls.push(['Get', { typeName: 'StatusData', search: { diagnosticSearch: { id: d.id }, fromDate: from.toISOString(), toDate: now.toISOString() }, resultsLimit: 50000 }]);
      });
      var doorDiags = settings.doorDiagnostics || [], nT = settings.diagnostics.length;
      doorDiags.forEach(function (d) {
        calls.push(['Get', { typeName: 'StatusData', search: { diagnosticSearch: { id: d.id }, fromDate: from.toISOString(), toDate: now.toISOString() }, resultsLimit: 50000 }]);
      });
      // エンジン（イグニッション）を全車両分まとめて取得：一覧の状態（エンジンOFF）とグラフのエンジンの段に使う。失敗しても動作は続ける
      var IGN_LIMIT = 50000;
      var ignP = call('Get', { typeName: 'StatusData', search: { diagnosticSearch: { id: 'DiagnosticIgnitionId' },
        fromDate: new Date(+from - 24 * 3600e3).toISOString(), toDate: now.toISOString() }, resultsLimit: IGN_LIMIT }).then(null, function () { return null; });
      return multi(calls).then(function (r) {
        var devices = r[0], series = {}, door = {};
        function collect(target, list, diagId) {
          list.forEach(function (s) {
            var dev = s.device && s.device.id; if (!dev || typeof s.data !== 'number') return;
            target[dev] = target[dev] || {};
            (target[dev][diagId] = target[dev][diagId] || []).push({ t: new Date(s.dateTime), v: s.data });
          });
        }
        settings.diagnostics.forEach(function (d, i) { collect(series, r[i + 1], d.id); });
        doorDiags.forEach(function (d, j) { collect(door, r[nT + 1 + j], d.id); });
        [series, door].forEach(function (obj) {
          Object.keys(obj).forEach(function (dev) { Object.keys(obj[dev]).forEach(function (k) { obj[dev][k].sort(function (a, b) { return a.t - b.t; }); }); });
        });
        var vehicles = devices.filter(function (dv) { return series[dv.id]; })
          .map(function (dv) { return { id: dv.id, name: dv.name, groups: (dv.groups || []).map(function (g) { return g.id; }) }; });
        return Promise.all([groupsP, ignP]).then(function (res) {
          var groups = res[0], ignList = res[1], ign = {};
          // 上限に達した（一部しか取れていない）場合は使わず、車両選択時の個別読み込みに任せる
          if (ignList && ignList.length < IGN_LIMIT) {
            vehicles.forEach(function (v) { ign[v.id] = []; });
            ignList.forEach(function (s) {
              var dev = s.device && s.device.id; if (!ign[dev] || typeof s.data !== 'number') return;
              ign[dev].push({ t: +new Date(s.dateTime), v: s.data });
            });
            Object.keys(ign).forEach(function (k) { ign[k].sort(function (a, b) { return a.t - b.t; }); });
          }
          return { vehicles: vehicles, groups: groups || [], diagnostics: settings.diagnostics, series: series, door: door, doorDiags: doorDiags, from: from, to: now, ign: ign };
        });
      });
    });
  }

  // ---------- デモデータ ----------
  function loadDemo(range) {
    var now = range.to, from = range.from, step = (now - from > 3 * 24 * 3600e3 ? 15 : 5) * 60000;
    var diags = [{ id: 'd1', name: 'Remote probe 1 temperature' }, { id: 'd2', name: 'Remote probe 2 temperature' }];
    var names = ['名古屋 800 い 25-01', '名古屋 800 い 25-02', '品川 800 か 10-11', '品川 800 か 10-12', '大阪 800 さ 31-07', '大阪 800 さ 31-08', '福岡 800 た 44-20', '札幌 800 な 52-03'];
    var seed = 7; function rnd() { seed = (seed * 9301 + 49297) % 233280; return seed / 233280; }
    var vehicles = [], series = {}, door = {};
    names.forEach(function (n, vi) {
      var id = 'v' + vi, gmap = { '名古屋': 'gNagoya', '品川': 'gTokyo', '大阪': 'gOsaka', '福岡': 'gFukuoka', '札幌': 'gSapporo' };
      vehicles.push({ id: id, name: n, groups: [gmap[n.slice(0, 2)] || 'gNagoya'] }); series[id] = {};
      diags.forEach(function (d, di) {
        var arr = [], end = vi === 7 ? now - 3 * 3600e3 : now;
        for (var t = from; t <= end; t += step) {
          var v = -21 + di * 0.6 + (rnd() - 0.5) * 1.6;
          var h = (now - t) / 3600e3;
          if (vi === 2 && h > 5 && h < 5.6) v += 9;                 // 荷積み時の逸脱（35分）
          if (vi === 4 && Math.abs(h - 9) < 0.06) v += 7;           // ドア開閉の一瞬（除外される）
          if (vi === 0 && h > 24 && h % 97 < 0.7) v += 6;           // 長い期間用：約4日ごとに40分の逸脱
          if (vi === 5 && h < 1.2) v += (1.2 - h) * 8;               // 現在も上昇中
          if (vi === 1) {                                            // 範囲内だが急上昇中（冷凍機の故障の兆候）
            if (h < 0.9) v += -3 + (0.9 - h) * 4;                    // 直近54分で +4℃/時
            else if (h < 3) v -= 3;
            else if (h < 3.5) v -= 3 * (3.5 - h) / 0.5;
          }
          arr.push({ t: new Date(t), v: Math.round(v * 10) / 10 });
        }
        series[id][d.id] = arr;
      });
      // ドア開閉（[何時間前に開いたか, 開いていた分数(null=開いたまま)]）
      var opens = [[12 + vi * 0.7, 6]];               // 荷下ろし
      if (vi === 2) opens.push([5.62, 25]);           // 荷積み → 逸脱の原因
      if (vi === 4) opens.push([9.05, 4]);
      if (vi === 5) opens.push([1.25, null]);         // 開いたまま → 温度上昇中
      if (vi % 3 === 0) opens.push([3 + vi * 0.1, 8]);
      var dArr = [];
      opens.forEach(function (o) {
        var st = now - o[0] * 3600e3; if (st < from) return;
        dArr.push({ t: new Date(st), v: 1 });
        if (o[1] != null) dArr.push({ t: new Date(st + o[1] * 60000), v: 0 });
      });
      dArr.sort(function (a, b) { return a.t - b.t; });
      door[id] = { door1: dArr };
    });
    // デモ用のグループ（会社 → 運送会社 → 営業所）
    var groups = [
      { id: 'GroupCompanyId', name: '', children: [{ id: 'gA' }, { id: 'gB' }] },
      { id: 'gA', name: 'A冷凍運輸', children: [{ id: 'gNagoya' }, { id: 'gTokyo' }] },
      { id: 'gB', name: 'B食品物流', children: [{ id: 'gOsaka' }, { id: 'gFukuoka' }, { id: 'gSapporo' }] },
      { id: 'gNagoya', name: '名古屋営業所', children: [] }, { id: 'gTokyo', name: '東京営業所', children: [] },
      { id: 'gOsaka', name: '大阪営業所', children: [] }, { id: 'gFukuoka', name: '福岡営業所', children: [] }, { id: 'gSapporo', name: '札幌営業所', children: [] }];
    return Promise.resolve({ vehicles: vehicles, groups: groups, diagnostics: diags, series: series, door: door, doorDiags: [{ id: 'door1', name: '接点センサー1（ドア）' }], from: new Date(from), to: new Date(now),
      // 大阪 800 さ 31-08 は1.5時間前にエンジンを切っている（逸脱中だが一覧の状態は「エンジンOFF」）
      ign: { v5: [{ t: now - 14 * 3600e3, v: 1 }, { t: now - 1.5 * 3600e3, v: 0 }] } });
  }

  // ---------- 集計 ----------
  function isOut(v) { return v < settings.min || v > settings.max; }
  function hasDoor() { return !!(data && data.doorDiags && data.doorDiags.length); }
  // その車両に期間内のドアセンサーの記録があるか（無ければセンサー未接続の可能性。「閉」「0回」と誤解されないよう区別して表示）
  function doorData(devId) {
    var s = (data && data.door || {})[devId] || {};
    return Object.keys(s).some(function (k) { return s[k] && s[k].length; });
  }
  var DOOR_NONE = 'データなし';
  var DOOR_NONE_NOTE = 'この期間にドアセンサーのデータがありません（ドアセンサーが付いていない可能性があります）';

  // ドアが開いていた区間 [{start, end, ongoing}]。値が0以外を「開」とし、doorInvert で反転。
  function doorIntervals(devId) {
    var out = [], s = (data.door || {})[devId] || {};
    Object.keys(s).forEach(function (k) {
      var cur = null;
      s[k].forEach(function (p) {
        var open = (p.v !== 0) !== !!settings.doorInvert;
        if (open && !cur) cur = { start: p.t, end: null };
        else if (!open && cur) { cur.end = p.t; out.push(cur); cur = null; }
      });
      if (cur) { cur.end = data.to; cur.ongoing = true; out.push(cur); }
    });
    return out.sort(function (a, b) { return a.start - b.start; });
  }

  function excursions(devId) {
    var out = [], s = data.series[devId] || {};
    data.diagnostics.forEach(function (d) {
      var arr = s[d.id] || [], cur = null;
      arr.forEach(function (p, i) {
        if (isOut(p.v)) {
          if (!cur) cur = { devId: devId, diag: d, start: p.t, end: null, peak: p.v };
          if (Math.abs(p.v - (settings.min + settings.max) / 2) > Math.abs(cur.peak - (settings.min + settings.max) / 2)) cur.peak = p.v;
        } else if (cur) { cur.end = p.t; out.push(cur); cur = null; }
        if (cur && i === arr.length - 1) { cur.lastT = p.t; out.push(cur); }
      });
    });
    return out.filter(function (e) {
      e.duration = (e.end || e.lastT) - e.start;
      return e.duration >= settings.minExcursionMin * 60000 || !e.end;
    });
  }

  // ---------- 温度の変化の速さ（℃/時） ----------
  // 各計測点に p.r（過去 riseWindowMin 分の変化を1時間あたりに換算）を付与。期間が短すぎる場合は null。
  function computeRates(a) {
    var win = Math.max(10, settings.riseWindowMin || 60) * 60000, j = 0;
    for (var i = 0; i < a.length; i++) {
      var ti = +a[i].t;
      while (j < i && +a[j].t < ti - win) j++;
      var k = j < i ? j : i - 1;                                  // 期間内に前の点が無ければ直前の点（2倍の期間まで）
      if (k < 0 || ti - +a[k].t > 2 * win || ti - +a[k].t < 10 * 60000) { a[i].r = null; continue; }
      a[i].r = (a[i].v - a[k].v) / (ti - +a[k].t) * 3600e3;
    }
  }
  function riseOn() { return (settings.riseRate || 0) > 0; }
  function isRise(r) { return riseOn() && r != null && r >= settings.riseRate; }
  function fmtRate(r) { return r == null ? '-' : (r >= 0 ? '+' : '') + r.toFixed(1) + '℃/時'; }

  function vehicleState(v) {
    var s = data.series[v.id] || {}, latest = [], last = null;
    data.diagnostics.forEach(function (d) {
      var arr = s[d.id]; if (!arr || !arr.length) return;
      var p = arr[arr.length - 1]; latest.push({ diag: d, v: p.v, t: p.t, r: p.r });
      if (!last || p.t > last) last = p.t;
    });
    if (data.past) {   // 過去の期間：エンジンON中の逸脱があれば「逸脱あり」、OFF中の逸脱だけなら「エンジンOFF」
      var evs = (data.events || []).filter(function (e) { return e.devId === v.id; }), eng = engineIntervals(v.id);
      var onEv = evs.some(function (e) {
        return !eng || eng.some(function (g) { return +g.start < +(e.end || e.lastT) && +g.end > +e.start; });
      });
      return { latest: latest, last: last, status: !latest.length ? 'none' : onEv ? 'ng' : evs.length ? 'engoff' : 'ok' };
    }
    var status = !latest.length ? 'none'
      : (Date.now() - last > settings.staleMinutes * 60000) ? 'stale'
      : latest.some(function (l) { return isOut(l.v); }) ? 'ng'
      : latest.some(function (l) { return isRise(l.r); }) ? 'rise' : 'ok';
    // エンジンを切っている間の逸脱・急上昇は冷凍機が止まっているためで異常ではない → 「エンジンOFF」として目立たせない
    if ((status === 'ng' || status === 'rise') && engineOffNow(v.id)) status = 'engoff';
    return { latest: latest, last: last, status: status };
  }
  // エンジンONの区間（最初の記録がOFFなら、それより前はONだったとして区間を足す）
  function engineOnIntervals(devId) {
    var eng = engineIntervals(devId); if (!eng) return null;
    var ign = data.ign[devId];
    return ign && ign.length && ign[0].v === 0 ? [{ start: -Infinity, end: ign[0].t }].concat(eng) : eng;
  }
  // 逸脱のうちエンジンONの部分だけを取り出す。配送先などでの45分未満のエンジン停止ははさんでも1件につなげる
  // （終了は基準内に戻った時刻、またはエンジンOFFが45分以上続く前の最後のOFF）。1分未満は除く。古い順
  var ON_JOIN = 45 * 60000;
  function onExcursions(events) {
    var out = [];
    events.forEach(function (e) {
      var eng = engineOnIntervals(e.devId); if (!eng) return;
      var a = +e.start, b = +(e.end || e.lastT), arr = (data.series[e.devId] || {})[e.diag.id] || [];
      var parts = [];
      eng.forEach(function (g) {
        var s = Math.max(a, +g.start), t = Math.min(b, +g.end); if (t <= s) return;
        var last = parts[parts.length - 1];
        if (last && s - last.t < ON_JOIN) { last.t = t; last.g = g; } else parts.push({ s: s, t: t, g: g });
      });
      parts.forEach(function (pt) {
        var s = pt.s, t = pt.t, g = pt.g; if (t - s < 60000) return;
        // その間の最高/最低（基準の中央から一番離れた値）。区間の両端の値も含める
        var mid = (settings.min + settings.max) / 2, peak = null;
        [valAt(arr, s), valAt(arr, t)].concat(arr.filter(function (p) { return +p.t >= s && +p.t <= t; }).map(function (p) { return p.v; }))
          .forEach(function (v) { if (v != null && (peak == null || Math.abs(v - mid) > Math.abs(peak - mid))) peak = v; });
        out.push({ ev: e, s: s, e: t, dur: t - s, peak: peak, ongoing: !e.end && t >= b && !!g.ongoing });
      });
    });
    return out.sort(function (x, y) { return x.s - y.s; });
  }
  // エンジンONの区間を、45分未満の停止をはさんで1回の運行にまとめる（配送先などでの短いエンジン停止で運行が分かれないように）
  function engineSessions(devId) {
    var eng = engineOnIntervals(devId); if (!eng) return null;
    var out = [];
    eng.slice().sort(function (a, b) { return a.start - b.start; }).forEach(function (g) {
      var last = out[out.length - 1];
      if (last && +g.start - +last.end < ON_JOIN) { last.end = Math.max(+last.end, +g.end); last.ongoing = !!g.ongoing; }
      else out.push({ start: g.start, end: +g.end, ongoing: !!g.ongoing });
    });
    return out;
  }
  // 基準到達後の逸脱：運行（45分未満のエンジン停止はつなげたエンジンON）ごとに、温度が一度基準の範囲内に入った（冷え切った）後、
  // エンジンOFFまでの間に範囲外へ出た時間。立ち上がりの冷却中（まだ範囲に入っていない時間）は含めない。最短継続（設定）未満は除く。古い順
  function reachExcursions(devIds) {
    var out = [], minMs = (settings.minExcursionMin || 0) * 60000;
    devIds.forEach(function (devId) {
      var eng = engineSessions(devId); if (!eng) return;
      var s = data.series[devId] || {};
      data.diagnostics.forEach(function (dg) {
        var arr = s[dg.id] || []; if (!arr.length) return;
        eng.forEach(function (g) {
          var g0 = Math.max(+g.start, +data.from), g1 = Math.min(+g.end, +data.to);
          var pts = arr.filter(function (p) { return +p.t >= g0 && +p.t <= g1; });
          var i = 0; while (i < pts.length && isOut(pts[i].v)) i++;
          if (i >= pts.length) return;                       // エンジンON中に一度も範囲に入らなかった
          var reach = +pts[i].t, cur = null;
          var close = function (endT, byOff) {
            cur.end = endT; cur.dur = endT - cur.start; cur.byOff = byOff;
            if (cur.dur >= Math.max(minMs, 60000)) out.push(cur);
            cur = null;
          };
          for (; i < pts.length; i++) {
            var p = pts[i], o = isOut(p.v);
            if (o && !cur) cur = { devId: devId, diag: dg, engStart: g.start, engEnd: g.end, engOngoing: !!g.ongoing, reach: reach, start: +p.t, peak: p.v };
            else if (o && cur) { var mid = (settings.min + settings.max) / 2; if (Math.abs(p.v - mid) > Math.abs(cur.peak - mid)) cur.peak = p.v; }
            else if (!o && cur) close(+p.t, false);
          }
          if (cur) { cur.ongoing = !!g.ongoing; close(g.ongoing ? +pts[pts.length - 1].t : g1, !g.ongoing); }   // エンジンOFFまで戻らなかった
        });
      });
    });
    return out.sort(function (a, b) { return a.start - b.start; });
  }
  // 逸脱中のエンジンの状態 { k: on/part/off/none, t: 表示, onMs }
  function evEngine(e) {
    var eng = engineOnIntervals(e.devId);
    if (!eng) return { k: 'none', t: '記録なし', onMs: null };
    var a = +e.start, b = +(e.end || e.lastT), on = clipMs(eng, a, b);
    if (on <= 0) return { k: 'off', t: 'エンジンOFF時', onMs: 0 };
    if (on >= b - a - 60000) return { k: 'on', t: 'エンジンON時', onMs: on };
    return { k: 'part', t: '一部ON（' + fmtDur(on) + '）', onMs: on };
  }
  // 最新のイグニッション記録がOFFか（記録が無ければ false）
  function engineOffNow(devId) {
    var a = data && data.ign && data.ign[devId];
    return !!(a && a.length && a[a.length - 1].v === 0);
  }
  var STATUS_TEXT = { ok: '正常', ng: '逸脱', rise: '急上昇', stale: 'データ未受信', engoff: 'エンジンOFF', none: 'データなし' };
  var STATUS_ORDER = { ng: 0, rise: 1, stale: 2, engoff: 3, ok: 4, none: 5 };

  // ---------- グループ（会社・営業所など）での絞り込み ----------
  var SYSTEM_GROUP = /^Group\w*Id$/;   // 「会社」など MyGeotab の標準グループは一覧に出さない（中の子グループはたどる）
  function buildGroups() {
    var byId = {}, parent = {}, count = {};
    (data.groups || []).forEach(function (g) { byId[g.id] = g; });
    (data.groups || []).forEach(function (g) { (g.children || []).forEach(function (c) { parent[c.id] = g.id; }); });
    data.vehicles.forEach(function (v) {   // 車両が属するグループと、その上位のグループすべて
      v.allGroups = {};
      (v.groups || []).forEach(function (gid) { for (var x = gid, n = 0; x && n < 50; x = parent[x], n++) v.allGroups[x] = true; });
      Object.keys(v.allGroups).forEach(function (gid) { count[gid] = (count[gid] || 0) + 1; });
    });
    var opts = [], seen = {};
    function walk(gid, depth) {
      var g = byId[gid]; if (!g || seen[gid]) return; seen[gid] = true;
      var listed = !SYSTEM_GROUP.test(gid) && count[gid];
      if (listed) opts.push({ id: gid, name: g.name || gid, depth: depth, n: count[gid] });
      (g.children || []).map(function (c) { return byId[c.id]; }).filter(Boolean)
        .sort(function (a, b) { return (a.name || '').localeCompare(b.name || '', 'ja'); })
        .forEach(function (c) { walk(c.id, depth + (listed ? 1 : 0)); });
    }
    (data.groups || []).filter(function (g) { return !parent[g.id]; }).forEach(function (g) { walk(g.id, 0); });
    // 階層がたどれないグループ（権限で親が見えない等）も、車両がいれば最後に並べる
    Object.keys(count).forEach(function (gid) { if (!seen[gid] && byId[gid] && !SYSTEM_GROUP.test(gid)) opts.push({ id: gid, name: byId[gid].name || gid, depth: 0, n: count[gid] }); });
    data.groupOpts = opts;
  }
  function inGroup(v) { return !settings.groupId || !!(v.allGroups && v.allGroups[settings.groupId]); }
  function renderGroupSelect() {
    var sel = $('dt-group'), opts = data.groupOpts || [];
    if (settings.groupId && !opts.some(function (o) { return o.id === settings.groupId; })) settings.groupId = '';
    sel.innerHTML = '<option value="">すべてのグループ（' + data.vehicles.length + '台）</option>' + opts.map(function (o) {
      return '<option value="' + esc(o.id) + '">' + new Array(o.depth + 1).join('　') + esc(o.name) + '（' + o.n + '台）</option>';
    }).join('');
    sel.value = settings.groupId || '';
    $('dt-group-wrap').hidden = !opts.length;
  }
  function renderVehicleSelect(rows) {
    var sel = $('dt-vehicle');
    var list = rows.slice().sort(function (a, b) { return a.v.name.localeCompare(b.v.name, 'ja'); });
    sel.innerHTML = list.length ? list.map(function (r) {
      return '<option value="' + esc(r.v.id) + '">' + esc(r.v.name) + '</option>';
    }).join('') : '<option value="">（車両なし）</option>';
    sel.value = selectedId || '';
  }

  // ---------- 描画 ----------
  function render() {
    var filter = ($('dt-filter').value || '').trim();
    Object.keys(data.series).forEach(function (dev) { Object.keys(data.series[dev]).forEach(function (k) { computeRates(data.series[dev][k]); }); });
    buildGroups(); renderGroupSelect();
    var vis = data.vehicles.filter(inGroup);   // 選んだグループの車両だけで集計・表示
    var events = [];
    vis.forEach(function (v) {
      var doors = doorIntervals(v.id), exs = excursions(v.id);
      // センターでエンジンOFFの間（帰着〜次の出発）は業務外として逸脱から差し引く。判定に位置記録が要るので、逸脱がある車両だけ読み込む
      if (exs.length) { ensureLogs(v.id); exs = clipNonWorking(exs, v.id); }
      exs.forEach(function (e) {
        var eEnd = e.end || e.lastT;
        e.door = doors.some(function (iv) { return iv.start < eEnd && iv.end > e.start - DOOR_LOOKBACK_MS; });
        events.push(e);
      });
    });
    events.sort(function (a, b) { return a.start - b.start; });   // 上が古い、下が新しい（CSV・レポートも同じ順）
    data.events = events;
    var rows = vis.map(function (v) { return Object.assign({ v: v }, vehicleState(v)); })
      .sort(function (a, b) { return STATUS_ORDER[a.status] - STATUS_ORDER[b.status] || a.v.name.localeCompare(b.v.name); });

    $('kpi-total').textContent = rows.length;
    $('kpi-stale').parentNode.title = settings.staleMinutes + '分以上、温度データが届いていない車両';
    // 過去の期間は「今の状態」ではなく「期間内に逸脱があったか」を表示
    $('kpi-ng').previousElementSibling.textContent = data.past ? '逸脱あり（期間内）' : '温度逸脱中';
    ['ok', 'ng', 'rise', 'stale'].forEach(function (k) {
      var n = rows.filter(function (r) { return r.status === k; }).length, na = data.past && (k === 'rise' || k === 'stale');
      $('kpi-' + k).textContent = na ? '-' : n;
      // 温度逸脱中・急上昇は1件以上でカードを塗りつぶして警告
      if (k === 'ng' || k === 'rise' || k === 'stale') $('kpi-' + k).parentNode.classList.toggle('active', !na && n > 0);
    });
    $('kpi-events').textContent = events.length;

    if (!rows.some(function (r) { return r.v.id === selectedId; })) selectedId = rows.length ? rows[0].v.id : null;   // グループ外になったら先頭の車両に
    renderVehicleSelect(rows);
    $('dt-vehicles').innerHTML = rows.filter(function (r) { return !filter || r.v.name.indexOf(filter) >= 0; }).map(function (r) {
      var temps = r.latest.map(function (l) {
        var rate = !data.past && r.status !== 'stale' && l.r != null
          ? ' <span class="dt-rate' + (isRise(l.r) ? ' up' : '') + '">' + (l.r >= 0 ? '↑' : '↓') + fmtRate(l.r) + '</span>' : '';
        return '<span class="dt-temp' + (isOut(l.v) ? ' ng' : '') + '"><small>' + esc(sensorLabel(l.diag.name)) + '</small>' + fmtV(l.v) + rate + '</span>';
      }).join('');
      return '<tr data-id="' + esc(r.v.id) + '"' + (r.v.id === selectedId ? ' class="selected"' : '') + '>' +
        '<td><span class="dt-status ' + r.status + '">' + (data.past && r.status === 'ng' ? '逸脱あり' : STATUS_TEXT[r.status]) + '</span></td>' +
        '<td>' + esc(r.v.name) + '</td><td>' + (temps || '-') + '</td><td title="' + fmtT(r.last) + '">' + (data.past ? fmtT(r.last) : ago(r.last)) + '</td></tr>';
    }).join('') || '<tr><td colspan="4" class="dt-muted">温度データのある車両がありません</td></tr>';

    renderEvents();
    renderDetail();
  }

  // 逸脱履歴の表（「ON/OFFでの逸脱」（すべて）／「ONでの逸脱」（エンジンON中の部分））
  var evView = 'all';
  function vehicleNames() { var n = {}; data.vehicles.forEach(function (v) { n[v.id] = v.name; }); return n; }
  function doorCell(e) {
    return !hasDoor() ? '<span class="dt-muted">未設定</span>' : !doorData(e.devId) ? '<span class="dt-muted" title="' + DOOR_NONE_NOTE + '">' + DOOR_NONE + '</span>'
      : e.door ? '<span class="dt-door-tag">あり</span>' : '-';
  }
  function renderEvents() {
    var names = vehicleNames(), events = data.events || [];
    $('dt-ev-all').classList.toggle('on', evView === 'all'); $('dt-ev-on').classList.toggle('on', evView === 'on'); $('dt-ev-reach').classList.toggle('on', evView === 'reach');
    if (evView === 'reach') {
      var rl = reachExcursions(data.vehicles.filter(inGroup).map(function (v) { return v.id; })), rt = rl.reduce(function (a, x) { return a + x.dur; }, 0);
      var noEng = !data.vehicles.filter(inGroup).some(function (v) { return engineOnIntervals(v.id); });
      $('dt-events-head').innerHTML = '<tr><th>車両</th><th>センサー</th><th>エンジンON</th><th title="エンジンONの後、温度が初めて基準の範囲内に入った時刻">基準到達</th><th>逸脱開始</th><th>逸脱終了</th><th>継続時間</th><th>最高/最低</th></tr>';
      $('dt-ev-sum').innerHTML = rl.length ? '<b>' + rl.length + '件</b>　合計 <b class="ng">' + fmtDur(rt) + '</b>' : '';
      $('dt-events').innerHTML = rl.map(function (x) {
        return '<tr><td>' + esc(names[x.devId]) + '</td><td>' + esc(sensorLabel(x.diag.name)) + '</td>' +
          '<td class="dt-muted">' + (isFinite(x.engStart) ? fmtT(new Date(x.engStart)) : '期間前') + '〜' + (x.engOngoing ? 'ON中' : fmtT(new Date(x.engEnd))) + '</td>' +
          '<td>' + fmtT(new Date(x.reach)) + '</td><td><b>' + fmtT(new Date(x.start)) + '</b></td>' +
          '<td>' + (x.ongoing ? '<span class="dt-ongoing">継続中</span>' : fmtT(new Date(x.end)) + (x.byOff ? ' <span class="dt-muted">（エンジンOFF）</span>' : '')) + '</td>' +
          '<td><b class="dt-on-dur">' + fmtDur(x.dur) + '</b></td><td>' + fmtV(x.peak) + '</td></tr>';
      }).join('') || '<tr><td colspan="8" class="dt-muted">' + (noEng ? 'エンジンの記録がないため判定できません' : '期間内に、基準到達後の逸脱はありません') + '</td></tr>';
      return;
    }
    if (evView === 'on') {
      var list = onExcursions(events), tot = list.reduce(function (a, x) { return a + x.dur; }, 0);
      $('dt-events-head').innerHTML = '<tr><th>車両</th><th>センサー</th><th>逸脱の開始</th><th>逸脱の終了</th><th>継続時間</th><th>最高/最低</th><th>元の逸脱</th><th>ドア開</th></tr>';
      $('dt-ev-sum').innerHTML = list.length ? '<b>' + list.length + '件</b>　合計 <b class="ng">' + fmtDur(tot) + '</b>' : '';
      $('dt-events').innerHTML = list.map(function (x) {
        var e = x.ev;
        return '<tr><td>' + esc(names[e.devId]) + '</td><td>' + esc(sensorLabel(e.diag.name)) + '</td><td>' + fmtT(new Date(x.s)) + '</td>' +
          '<td>' + (x.ongoing ? '<span class="dt-ongoing">継続中</span>' : fmtT(new Date(x.e))) + '</td><td><b class="dt-on-dur">' + fmtDur(x.dur) + '</b></td><td>' + (x.peak == null ? '-' : fmtV(x.peak)) + '</td>' +
          '<td class="dt-muted">' + fmtT(e.start) + '〜' + (e.end ? fmtT(e.end) : '継続中') + '（' + fmtDur(e.duration) + '）</td><td>' + doorCell(e) + '</td></tr>';
      }).join('') || '<tr><td colspan="8" class="dt-muted">期間内にエンジンON中の逸脱はありません' + (events.length ? '（逸脱はすべてエンジンOFF時、またはエンジンの記録なし）' : '') + '</td></tr>';
      return;
    }
    $('dt-events-head').innerHTML = '<tr><th>車両</th><th>センサー</th><th>逸脱の開始</th><th>逸脱の終了</th><th>継続時間</th><th>最高/最低</th>' +
      '<th title="逸脱中のエンジンの状態（エンジンOFF時の上昇は冷凍機が止まっているためで異常ではありません）">エンジン</th><th title="逸脱開始の15分前〜逸脱終了までにドア開があったか">ドア開</th></tr>';
    $('dt-ev-sum').innerHTML = '';
    $('dt-events').innerHTML = events.map(function (e) {
      var es = evEngine(e);
      return '<tr' + (es.k === 'off' ? ' class="dt-ev-off"' : '') + '><td>' + esc(names[e.devId]) + '</td><td>' + esc(sensorLabel(e.diag.name)) + '</td><td>' + fmtT(e.start) +
        (e.cutStart ? ' <small class="dt-muted" title="センターでエンジンOFFの間（業務外）は除いています">（出発時）</small>' : '') + '</td>' +
        '<td>' + (e.end ? fmtT(e.end) + (e.cutEnd ? ' <small class="dt-muted" title="センターに帰着してエンジンOFFの後（業務外）は除いています">（センター着）</small>' : '')
          : '<span class="dt-ongoing">継続中</span>') + '</td><td>' + fmtDur(e.duration) + '</td><td>' + fmtV(e.peak) + '</td>' +
        '<td><span class="dt-eng-tag ' + es.k + '">' + es.t + '</span></td><td>' + doorCell(e) + '</td></tr>';
    }).join('') || '<tr><td colspan="8" class="dt-muted">期間内の逸脱はありません</td></tr>';
  }

  function renderDetail(forceW) {
    var v = data.vehicles.filter(function (x) { return x.id === selectedId; })[0];
    var vsel = $('dt-vehicle'); if (vsel && v && vsel.value !== v.id) vsel.value = v.id;
    var chart = $('dt-chart');
    if (!v) { chart.innerHTML = '<div class="empty">車両を選択してください</div>'; $('dt-legend').innerHTML = ''; $('dt-stats').innerHTML = ''; return; }
    if (!forceW) { ensureLogs(v.id); ensureIgn(v.id); }   // 吹き出しの「場所」用に位置記録、エンジンの帯用にイグニッションを先読み

    var s = data.series[v.id] || {}, lines = [];
    data.diagnostics.forEach(function (d, i) { var a = s[d.id]; if (a && a.length) lines.push({ d: d, a: a, c: COLORS[i % COLORS.length] }); });
    if (!lines.length) {
      chartCtx = null; zoom = null; updateZoomUi();
      chart.innerHTML = '<div class="empty">期間内のデータがありません</div>'; $('dt-legend').innerHTML = ''; $('dt-stats').innerHTML = ''; return;
    }

    // 表示範囲（拡大中はその範囲。車両が変わった・期間外になった場合は全体に戻す）
    var full0 = +data.from, full1 = +data.to;
    if (zoom && (zoom.devId !== v.id || zoom.t1 <= full0 || zoom.t0 >= full1)) zoom = null;
    var t0 = zoom ? Math.max(zoom.t0, full0) : full0, t1 = zoom ? Math.min(zoom.t1, full1) : full1;
    updateZoomUi(t0, t1);

    // 範囲内の点（線が途切れないよう前後1点も描画に含める）
    var all = [];
    lines.forEach(function (ln) {
      var a = ln.a, i0 = 0, i1 = a.length - 1;
      while (i0 < a.length && +a[i0].t < t0) i0++;
      while (i1 >= 0 && +a[i1].t > t1) i1--;
      ln.vis = i0 <= i1 ? a.slice(i0, i1 + 1) : [];
      ln.draw = a.slice(Math.max(0, i0 - 1), Math.min(a.length, Math.max(i1, i0 - 1) + 2));
      ln.vis.forEach(function (p) { all.push(p.v); });
    });
    // 範囲内に計測点が無い場合は、範囲の両端の値を前後の計測値から推定
    var estimated = !all.length, est = [], estAvgs = [];
    if (estimated) {
      lines.forEach(function (ln) {
        var a0 = interp(ln.a, t0), a1 = interp(ln.a, t1);
        if (a0 && a1) { est.push(a0.v, a1.v); estAvgs.push((a0.v + a1.v) / 2); }   // 直線区間の平均は両端の平均
      });
    }
    var scaleVals = all.length ? all : est.length ? est : [].concat.apply([], lines.map(function (ln) { return ln.draw.map(function (p) { return p.v; }); }));
    if (!scaleVals.length) scaleVals = [settings.min, settings.max];

    // 表示幅に合わせて描画（縮小で文字が小さくならないように）
    // 「大きく表示」中は画面の高さに合わせて縦も大きくする（レポート出力時は常に300）
    var H = forceW ? 300 : sizeMode === 'full' ? Math.max(300, Math.round(visibleHeight() - fullReserve()))
      : sizeMode === 'small' ? 190 : 300;
    var W = forceW || Math.max(360, Math.round(chart.clientWidth || 800)), bigY = !forceW && sizeMode === 'full', L = bigY ? 58 : 44, R = 12, T = 12;
    var engine = engineIntervals(v.id), E = engine ? 16 : 0;   // エンジンの帯は時間軸のすぐ上に別の段で表示
    var center = centerFor(v.id), C = center ? 16 : 0, B = 44 + E + C;   // センターの帯はエンジンの段のすぐ上
    var dmin = Math.min.apply(null, scaleVals), dmax = Math.max.apply(null, scaleVals), lo, hi;
    if (zoom) { var pad = Math.max(0.5, (dmax - dmin) * 0.1); lo = dmin - pad; hi = dmax + pad; }   // 拡大中はデータに合わせる
    else { lo = Math.min(dmin, settings.min) - 2; hi = Math.max(dmax, settings.max) + 2; }          // 全体表示はしきい値も含める
    var x = function (t) { return L + (t - t0) / (t1 - t0) * (W - L - R); };
    var y = function (val) { return T + (hi - val) / (hi - lo) * (H - T - B); };
    var PW = W - L - R, PH = H - T - B;
    var svg = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="温度推移グラフ">' +
      '<defs><clipPath id="dt-clip"><rect x="' + L + '" y="' + T + '" width="' + PW + '" height="' + PH + '"/></clipPath>';
    // しきい値の外側（上限より上・下限より下）の領域。線をここで切り抜いて赤く重ねる
    var yTop = Math.max(T, Math.min(H - B, y(settings.max))), yBot = Math.max(T, Math.min(H - B, y(settings.min)));
    var outRects = (yTop > T ? '<rect x="' + L + '" y="' + T + '" width="' + PW + '" height="' + (yTop - T).toFixed(1) + '"/>' : '') +
      (yBot < H - B ? '<rect x="' + L + '" y="' + yBot.toFixed(1) + '" width="' + PW + '" height="' + (H - B - yBot).toFixed(1) + '"/>' : '');
    svg += '<clipPath id="dt-clip-out">' + (outRects || '<rect x="0" y="0" width="0" height="0"/>') + '</clipPath></defs>';
    svg += '<g clip-path="url(#dt-clip)"><rect x="' + L + '" y="' + y(settings.max) + '" width="' + PW + '" height="' + (y(settings.min) - y(settings.max)) + '" fill="rgba(21,128,61,.08)"/></g>';
    // 範囲外の領域を薄い赤で塗る。上限のすぐ上（上限〜上限＋注意帯の幅）は「注意」として薄い黄色
    var cw = +settings.cautionWidth || 0, yC = cw > 0 ? Math.max(T, Math.min(yTop, y(settings.max + cw))) : yTop;
    var cautionShown = cw > 0 && yTop - yC > 0.5;
    svg += '<g fill="rgba(220,38,38,.07)">' + (yC > T ? '<rect x="' + L + '" y="' + T + '" width="' + PW + '" height="' + (yC - T).toFixed(1) + '"/>' : '') +
      (yBot < H - B ? '<rect x="' + L + '" y="' + yBot.toFixed(1) + '" width="' + PW + '" height="' + (H - B - yBot).toFixed(1) + '"/>' : '') + '</g>';
    if (cautionShown) svg += '<rect x="' + L + '" y="' + yC.toFixed(1) + '" width="' + PW + '" height="' + (yTop - yC).toFixed(1) + '" fill="' + CAUTION_FILL + '"/>';
    // ドア開の区間を背景に帯で表示（表示範囲と重なる部分だけ集計）
    var doors = hasDoor() ? doorIntervals(v.id) : [], doorsVis = [], doorMs = 0;
    doors.forEach(function (iv) {
      var s0 = Math.max(+iv.start, t0), s1 = Math.min(+iv.end, t1); if (s1 <= s0) return;
      doorsVis.push(iv); doorMs += s1 - s0;
      var w = Math.max(2, x(s1) - x(s0));
      svg += '<rect class="dt-door-band" x="' + x(s0).toFixed(1) + '" y="' + T + '" width="' + w.toFixed(1) + '" height="' + PH + '" fill="' + DOOR_COLOR + '"/>';
    });
    var stepV = niceStep((hi - lo) / 6), dec = stepV < 1 ? 1 : 0;
    for (var g = Math.ceil(lo / stepV) * stepV; g <= hi + 1e-9; g += stepV) {
      svg += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(g) + '" y2="' + y(g) + '" stroke="#e5e7eb"/>' +
        '<text x="' + (L - 6) + '" y="' + (y(g) + 4) + '" font-size="' + (bigY ? 13 : 11) + '" text-anchor="end" fill="' + (bigY ? '#374151' : '#6b7280') + '">' + g.toFixed(dec) + (bigY ? '℃' : '') + '</text>';
    }
    [settings.min, settings.max].forEach(function (th) {
      if (th < lo || th > hi) return;
      svg += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(th) + '" y2="' + y(th) + '" stroke="#dc2626" stroke-dasharray="4 3"/>';
    });
    // 時間軸：日本時間のきりのよい時刻に目盛り（間隔は表示範囲から自動選択）。日付は変わり目だけ2段目に表示
    var JST = 9 * 3600e3, MIN = 60000, HR = 3600e3;
    var STEPS = [5 * MIN, 10 * MIN, 15 * MIN, 30 * MIN, HR, 2 * HR, 3 * HR, 4 * HR, 6 * HR, 12 * HR, 24 * HR, 48 * HR];
    var maxTicks = Math.max(2, Math.floor(PW / 80)), step = STEPS[STEPS.length - 1];
    for (var si = 0; si < STEPS.length; si++) { if ((t1 - t0) / STEPS[si] <= maxTicks) { step = STEPS[si]; break; } }
    var axisY = H - B + E + C, engMs = 0, engVis = [], ctrVis = [];
    if (center) {   // センターの段：センターにいた時間を濃い灰色の帯で表示し、帯の中に「センター」、前後に「帰着」「出発」の時刻
      var cy = H - B + 3, ch = C - 4, cLabels = [];
      svg += '<text x="' + (L - 4) + '" y="' + (cy + ch - 2) + '" font-size="9" text-anchor="end" fill="' + CENTER_COLOR + '">センター</text>' +
        '<rect x="' + L + '" y="' + cy + '" width="' + PW + '" height="' + ch + '" fill="#f1f5f9" rx="2"/>';
      centerIv(center, v.id).forEach(function (iv) {
        var s0 = Math.max(+iv.start, t0), s1 = Math.min(+iv.end, t1); if (s1 <= s0) return;
        ctrVis.push(iv);
        var x0 = x(s0), w = Math.max(1.5, x(s1) - x0);
        svg += '<rect class="dt-ctr" x="' + x0.toFixed(1) + '" y="' + cy + '" width="' + w.toFixed(1) + '" height="' + ch + '" fill="' + CENTER_COLOR + '" rx="2"/>';
        if (w >= 52) svg += '<text x="' + (x0 + w / 2).toFixed(1) + '" y="' + (cy + ch - 3) + '" font-size="9" font-weight="700" text-anchor="middle" fill="#fff">センター</text>';
        if (+iv.start > t0) cLabels.push({ x: x0 - 3, anchor: 'end', text: '帰着 ' + fmtHM(new Date(+iv.start)) });
        if (!iv.ongoing && +iv.end < t1) cLabels.push({ x: x0 + w + 3, anchor: 'start', text: '出発 ' + fmtHM(new Date(+iv.end)) });
      });
      // 時刻の文字は重ならないものだけ表示
      var used = [];
      cLabels.forEach(function (lb) {
        var a = lb.anchor === 'end' ? lb.x - 50 : lb.x, b = a + 50;
        if (a < L || b > W - R || used.some(function (u) { return a < u[1] && b > u[0]; })) return;
        if (ctrVis.some(function (iv) { var p0 = x(Math.max(+iv.start, t0)), p1 = x(Math.min(+iv.end, t1)); return a < p1 - 1 && b > p0 + 1; })) return;
        used.push([a, b]);
        svg += '<text x="' + lb.x.toFixed(1) + '" y="' + (cy + ch - 3) + '" font-size="9" font-weight="600" text-anchor="' + lb.anchor + '" fill="' + CENTER_COLOR + '">' + lb.text + '</text>';
      });
    }
    if (engine) {   // エンジンの段：OFFは薄い灰色、ONは緑
      var ey = H - B + C + 3, eh = E - 6;
      svg += '<text x="' + (L - 4) + '" y="' + (ey + eh - 1) + '" font-size="9" text-anchor="end" fill="#374151">エンジン</text>' +
        '<rect x="' + L + '" y="' + ey + '" width="' + PW + '" height="' + eh + '" fill="#e5e7eb" rx="2"/>';
      engine.forEach(function (iv) {
        var s0 = Math.max(+iv.start, t0), s1 = Math.min(+iv.end, t1); if (s1 <= s0) return;
        engVis.push(iv); engMs += s1 - s0;
        svg += '<rect class="dt-eng" x="' + x(s0).toFixed(1) + '" y="' + ey + '" width="' + Math.max(1.5, x(s1) - x(s0)).toFixed(1) + '" height="' + eh + '" fill="' + ENGINE_ON + '" rx="2"/>';
      });
    }
    svg += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + axisY + '" y2="' + axisY + '" stroke="#9ca3af"/>';
    var prevDay = null;
    for (var tt = Math.ceil((t0 + JST) / step) * step - JST; tt <= t1; tt += step) {
      var tx = x(tt); if (tx < L + 14 || tx > W - R - 14) continue;   // 端で文字が切れないよう省略
      var jd = new Date(tt + JST).toISOString();                       // 日本時間の YYYY-MM-DDTHH:MM
      var day = jd.slice(5, 10).replace('-', '/'), hm = jd.slice(11, 16);
      svg += '<line x1="' + tx.toFixed(1) + '" x2="' + tx.toFixed(1) + '" y1="' + T + '" y2="' + axisY + '" stroke="#eef0f3"/>' +
        '<line x1="' + tx.toFixed(1) + '" x2="' + tx.toFixed(1) + '" y1="' + axisY + '" y2="' + (axisY + 5) + '" stroke="#9ca3af"/>' +
        '<text x="' + tx.toFixed(1) + '" y="' + (axisY + 18) + '" font-size="12" font-weight="600" text-anchor="middle" fill="#374151">' + (step >= 24 * HR ? day : hm) + '</text>';
      if (step < 24 * HR && day !== prevDay) {   // 1日以上の目盛りは日付だけ（「00:00」は省略）
        svg += '<text x="' + tx.toFixed(1) + '" y="' + (axisY + 33) + '" font-size="11" text-anchor="middle" fill="#6b7280">' + day + '</text>';
        prevDay = day;
      }
    }
    // エンジンOFF中の範囲外は冷凍機が止まっているためで異常ではない → 赤ではなく穏やかな色で描く
    // （イグニッションの記録が無い車両・記録より前の時間は従来どおり赤）
    // 最初の記録がONなら、それより前はOFFだった（長く停めていた車両は期間の最初に記録が無いため）。最初の記録がOFFなら、それより前は不明として赤
    var ignArr = engine ? (data.ign[v.id] || []) : [], ign0 = !ignArr.length ? Infinity : ignArr[0].v !== 0 ? -Infinity : ignArr[0].t;
    var engOff = function (t) { return !!engine && t >= ign0 && !engine.some(function (iv) { return t >= +iv.start && t < +iv.end; }); };
    var offIv = [];
    if (engine) {
      var cur0 = Math.max(t0, ign0);
      engine.slice().sort(function (a, b) { return a.start - b.start; }).forEach(function (iv) {
        if (+iv.start > cur0) offIv.push([cur0, Math.min(+iv.start, t1)]);
        cur0 = Math.max(cur0, +iv.end);
      });
      if (cur0 < t1) offIv.push([cur0, t1]);
      offIv = offIv.filter(function (p) { return p[1] > p[0]; });
    }
    var clipRects = function (ivs) {
      return ivs.map(function (p) { return '<rect x="' + x(p[0]).toFixed(1) + '" y="0" width="' + Math.max(0.5, x(p[1]) - x(p[0])).toFixed(1) + '" height="' + H + '"/>'; }).join('') || '<rect x="0" y="0" width="0" height="0"/>';
    };
    if (offIv.length) {   // 赤で描く範囲（OFF以外）と穏やかな色で描く範囲（OFF）
      var notOff = [], c0 = t0;
      offIv.forEach(function (p) { if (p[0] > c0) notOff.push([c0, p[0]]); c0 = p[1]; });
      if (c0 < t1) notOff.push([c0, t1]);
      svg += '<defs><clipPath id="dt-clip-red">' + clipRects(notOff) + '</clipPath><clipPath id="dt-clip-off">' + clipRects(offIv) + '</clipPath></defs>';
    }
    svg += '<g clip-path="url(#dt-clip)">';
    var markersShown = false, riseShown = false, outShown = false, offOutShown = false;
    lines.forEach(function (ln) {
      var pts = ln.draw.map(function (p) { return x(+p.t).toFixed(1) + ',' + y(p.v).toFixed(1); }).join(' ');
      // 急上昇の区間をオレンジの太い帯で強調（線の下に描く）
      if (!estimated) ln.draw.forEach(function (p, i) {
        if (i === 0 || !isRise(p.r) || engOff(+p.t)) return;   // エンジンOFF中の上昇は強調しない
        var q = ln.draw[i - 1]; riseShown = true;
        svg += '<line x1="' + x(+q.t).toFixed(1) + '" y1="' + y(q.v).toFixed(1) + '" x2="' + x(+p.t).toFixed(1) + '" y2="' + y(p.v).toFixed(1) +
          '" stroke="' + RISE_COLOR + '" stroke-width="8" stroke-linecap="round"/>';
      });
      var dash = estimated ? ' stroke-dasharray="6 4"' : '';
      svg += '<polyline points="' + pts + '" fill="none" stroke="' + ln.c + '" stroke-width="1.8"' + dash + '/>';
      // しきい値の外に出た部分だけ赤で重ね描き（またいだ位置で正確に切り替わる）
      if (ln.draw.some(function (p) { return isOut(p.v); })) {
        var redLine = '<polyline class="dt-out-line" points="' + pts + '" fill="none" stroke="#dc2626" stroke-width="2.6" stroke-linejoin="round" clip-path="url(#dt-clip-out)"' + dash + '/>';
        if (!offIv.length) { outShown = true; svg += redLine; }
        else {
          outShown = outShown || ln.draw.some(function (p) { return isOut(p.v) && !engOff(+p.t); });
          offOutShown = offOutShown || ln.draw.some(function (p) { return isOut(p.v) && engOff(+p.t); });
          svg += '<g clip-path="url(#dt-clip-red)">' + redLine + '</g>' +
            '<g clip-path="url(#dt-clip-off)"><polyline class="dt-out-line" points="' + pts + '" fill="none" stroke="' + OFF_OUT_COLOR + '" stroke-width="2.6" stroke-linejoin="round" clip-path="url(#dt-clip-out)"' + dash + '/></g>';
        }
      }
      // 計測点を常に表示（点が密集して線が見えにくくなる場合のみ省略）
      if (ln.vis.length && ln.vis.length <= PW / 4) {
        markersShown = true;
        ln.vis.forEach(function (p) { svg += '<circle class="dt-mpt" cx="' + x(+p.t).toFixed(1) + '" cy="' + y(p.v).toFixed(1) + '" r="2.6" fill="' + (isOut(p.v) ? (engOff(+p.t) ? OFF_OUT_COLOR : '#dc2626') : ln.c) + '"/>'; });
      }
    });
    svg += '</g>';
    if (estimated) {
      svg += '<rect x="' + (L + 6) + '" y="' + (T + 6) + '" width="168" height="20" rx="4" fill="#fef3c7" stroke="#f59e0b"/>' +
        '<text x="' + (L + 14) + '" y="' + (T + 20) + '" font-size="11" fill="#92400e">推定（範囲内に計測点なし）</text>';
    }
    // ドラッグ選択の範囲（初期は非表示）
    svg += '<rect class="dt-sel" x="0" y="' + T + '" width="0" height="' + PH + '" fill="rgba(37,99,235,.12)" stroke="rgba(37,99,235,.5)" style="display:none;pointer-events:none"/>';
    // ホバー用の縦線と点（初期は非表示）
    svg += '<g class="dt-hover" style="display:none;pointer-events:none"><line class="dt-hl" y1="' + T + '" y2="' + (H - B) + '" stroke="#6b7280" stroke-dasharray="3 3"/>' +
      lines.map(function (ln) { return '<circle r="4" fill="' + ln.c + '" stroke="#fff" stroke-width="1.5"/>'; }).join('') + '</g>';
    chart.innerHTML = svg + '</svg><div class="dt-tip" hidden></div>' +
      // 大きく表示中は、見出しが画面外に隠れても操作できるよう、グラフの右上にもボタンを置く
      (!forceW && sizeMode === 'full' ? '<div class="dt-chart-tools">' +
        '<button type="button" data-size="small" title="グラフを小さく表示">' + ICON_SHRINK + '小さく表示</button>' +
        '<button type="button" data-size="normal" title="標準の大きさに戻す（Esc）">' + ICON_SHRINK + '標準に戻す</button></div>' : '');
    chartCtx = { W: W, H: H, L: L, R: R, T: T, B: B, t0: t0, t1: t1, x: x, y: y, lines: lines, doors: doors, engine: engine, center: center };
    var cAddr = center ? addressFor({ lat: center.lat, lon: center.lon }, true) : null;
    $('dt-legend').innerHTML = lines.map(function (ln) { return '<span><i style="background:' + ln.c + '"></i>' + esc(sensorLabel(ln.d.name)) + '</span>'; }).join('') +
      '<span><i class="dt-th-swatch"></i>しきい値</span>' +
      (cautionShown ? '<span title="上限を少し超えた範囲（設定の「注意帯の幅」で変更）"><i class="dt-out-swatch" style="background:' + CAUTION_SWATCH + ';height:8px"></i>注意（' + settings.max + '〜' + (settings.max + cw) + '℃）</span>' : '') +
      (outShown ? '<span><i class="dt-out-swatch" style="background:#dc2626"></i>範囲外（危険）</span>' : '') +
      (offOutShown ? '<span title="エンジンを切っている間は冷凍機が止まるため、温度の上昇は異常ではありません"><i class="dt-out-swatch" style="background:' + OFF_OUT_COLOR + '"></i>範囲外（エンジンOFF中）</span>' : '') +
      (hasDoor() ? (doorData(v.id) ? '<span><i class="dt-door-swatch" style="background:' + DOOR_COLOR + '"></i>ドア開</span>'
        : '<span class="dt-door-none" title="' + DOOR_NONE_NOTE + '"><i class="dt-door-swatch dt-door-swatch-none"></i>ドア：センサーのデータなし（未接続の可能性）</span>') : '') +
      (engine ? '<span><i class="dt-eng-swatch" style="background:' + ENGINE_ON + '"></i>エンジンON</span>' : '') +
      (center ? '<span class="dt-center-leg" title="' + (center.estimated ? '停車時間が一番長い場所（半径300m）をセンターと推定しています。MyGeotabでセンターをゾーン登録すると名前で表示されます' : 'MyGeotabのゾーン「' + esc(center.name) + '」') + '">' +
        '<i class="dt-eng-swatch" style="background:' + CENTER_COLOR + '"></i>' + esc(centerLabel(center)) +
        (cAddr ? ' <small>' + esc(cAddr) + '</small>' : '') + '</span>' : '') +
      (markersShown ? '<span><i class="dt-dot"></i>計測点</span>' : '') +
      (riseShown ? '<span><i class="dt-rise-swatch" style="background:' + RISE_COLOR + '"></i>急上昇（+' + settings.riseRate + '℃/時以上）</span>' : '') +
      '<span class="dt-hint">' +
        '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="11" cy="11" r="6"/><path d="M20 20l-4.5-4.5M11 8v6M8 11h6"/></svg><em>ドラッグで拡大</em>' +
        '<b class="dt-hint-sep"></b>' +
        '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5"/></svg><em>ダブルクリックで全体表示</em>' +
      '</span>';

    // 統計は表示範囲で計算
    var avg = all.length ? all.reduce(function (a, b) { return a + b; }, 0) / all.length : null;
    var exList = data.events.filter(function (e) { return e.devId === v.id; });
    var exMs = exList.reduce(function (a, e) {
      return a + Math.max(0, Math.min(+(e.end || e.lastT), t1) - Math.max(+e.start, t0));
    }, 0);
    // 逸脱のうちエンジンONと重なる時間（エンジンOFFで冷凍機が止まっている間の上昇は除く）
    var exOnMs = !engine ? null : exList.reduce(function (a, e) {
      var s = Math.max(+e.start, t0), en = Math.min(+(e.end || e.lastT), t1);
      return a + engine.reduce(function (b, g) { return b + Math.max(0, Math.min(en, +g.end) - Math.max(s, +g.start)); }, 0);
    }, 0);
    // エンジンがある車両は「基準到達後の逸脱」：エンジンONで一度基準内に冷えた後、エンジンOFFまでに基準を外れた時間（表示範囲内）
    var reachMs = !engine ? null : reachExcursions([v.id]).reduce(function (a, x) { return a + Math.max(0, Math.min(x.end, t1) - Math.max(x.start, t0)); }, 0);
    var exStat = !engine ? ['逸脱時間合計', exMs ? fmtDur(exMs) : 'なし']
      : ['逸脱時間（基準到達後）', (reachMs ? fmtDur(reachMs) : 'なし') +
          (exMs ? ' <small class="dt-muted dt-sub">全体 ' + fmtDur(exMs) + '</small>' : '')];
    var tempStats;
    if (all.length) {
      tempStats = [['最低', fmtV(Math.min.apply(null, all))], ['最高', fmtV(Math.max.apply(null, all))], ['平均', fmtV(avg)]];
    } else if (est.length) {
      var eavg = estAvgs.reduce(function (a, b) { return a + b; }, 0) / estAvgs.length;
      tempStats = [['最低（推定）', '≈ ' + fmtV(Math.min.apply(null, est)), 1], ['最高（推定）', '≈ ' + fmtV(Math.max.apply(null, est)), 1], ['平均（推定）', '≈ ' + fmtV(eavg), 1]];
    } else {
      tempStats = [['最低', '-'], ['最高', '-'], ['平均', '-']];
    }
    // 表示範囲内の最大上昇速度
    var maxR = null, maxRT = null;
    lines.forEach(function (ln) { ln.vis.forEach(function (p) { if (p.r != null && (maxR == null || p.r > maxR)) { maxR = p.r; maxRT = p.t; } }); });
    var rateStat = ['最大上昇速度', maxR == null ? '-' : fmtRate(maxR) + ' <small class="dt-muted">' + fmtHM(maxRT) + '</small>' +
      (isRise(maxR) && engOff(+maxRT) ? ' <small class="dt-muted">エンジンOFF中</small>' : ''), 0, isRise(maxR) && !engOff(+maxRT)];
    $('dt-stats').innerHTML = tempStats.concat([rateStat, exStat])
      .concat(!hasDoor() ? [] : doorData(v.id) ? [['ドア開 回数', doorsVis.length + '回'], ['ドア開 合計', doorMs ? fmtDur(doorMs) : 'なし']]
        : [['ドア開', '<span class="dt-muted">センサーのデータなし</span>']])
      .concat(engine ? [['エンジンON 合計', engMs ? fmtDur(engMs) : 'なし']] : [])
      .concat(center ? [centerStat(center, t0, t1, v.id)] : [])
      .map(function (p) { return '<div' + (p[2] ? ' class="dt-est"' : p[3] ? ' class="dt-rise"' : '') + '><span>' + p[0] + '</span><strong>' + p[1] + '</strong></div>'; }).join('') +
      (estimated && est.length ? '<p class="dt-est-note">※ 表示範囲内に計測点がないため、最低・最高・平均は範囲の前後の計測値を直線で結んで推定した値です。</p>'
        : estimated ? '<p class="dt-est-note">※ 表示範囲内に計測点がなく、前後の計測値も離れすぎているため推定できません。</p>' : '');
  }

  // 時刻 t の温度を前後の計測値から直線補間で推定（前後どちらかが無い、または6時間以上空く場合は null）
  var INTERP_MAX_GAP = 6 * 3600e3;
  function interp(a, t) {
    if (!a.length || t < +a[0].t || t > +a[a.length - 1].t) return null;
    var lo = 0, hi = a.length - 1;
    while (hi - lo > 1) { var m = (lo + hi) >> 1; if (+a[m].t <= t) lo = m; else hi = m; }
    var p = a[lo], q = a[hi];
    if (+q.t - +p.t > INTERP_MAX_GAP) return null;
    var v = +q.t === +p.t ? p.v : p.v + (q.v - p.v) * (t - p.t) / (q.t - p.t);
    return { v: v, prev: p, next: q };
  }

  function niceStep(raw) {
    var steps = [0.1, 0.2, 0.5, 1, 2, 5, 10, 20, 50];
    for (var i = 0; i < steps.length; i++) if (steps[i] >= raw) return steps[i];
    return 100;
  }

  // ---------- 拡大表示 ----------
  var zoom = null, drag = null;   // zoom: {devId, t0, t1}

  // ---------- 表示サイズ（小さく表示 / 標準 / 大きく表示） ----------
  var sizeMode = 'normal';   // 'small' | 'normal' | 'full'
  var ICON_SHRINK = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 4v5H4"/><path d="M15 4v5h5"/><path d="M9 20v-5H4"/><path d="M15 20v-5h5"/></svg>';
  // 大きく表示する範囲：ブラウザ全体ではなく、Add-Inが見えている範囲（MyGeotabの左メニュー・上部バーを除く）
  function scrollParent(el) {
    for (var p = el.parentElement; p && p !== document.body && p !== document.documentElement; p = p.parentElement) {
      var oy = getComputedStyle(p).overflowY;
      if ((oy === 'auto' || oy === 'scroll') && p.clientHeight > 0) return p;
    }
    return null;
  }
  function fullBox() {
    var vw = window.innerWidth, vh = window.innerHeight, root = $('didcomTemp');
    var rr = root.getBoundingClientRect(), sp = scrollParent(root), ar = sp ? sp.getBoundingClientRect() : { left: 0, top: 0, right: vw, bottom: vh };
    var left = Math.max(0, ar.left, rr.left), right = Math.min(vw, ar.right, rr.right);
    var top = Math.max(0, ar.top), bottom = Math.min(vh, ar.bottom);
    if (right - left < 300 || bottom - top < 200) return { left: 0, top: 0, width: vw, height: vh };
    return { left: left, top: top, width: right - left, height: bottom - top };
  }
  function placeFull() {
    var card = document.querySelector('#didcomTemp .dt-detail'), b = fullBox();
    card.style.left = b.left + 'px'; card.style.top = b.top + 'px'; card.style.width = b.width + 'px'; card.style.height = b.height + 'px';
    return b;
  }
  function visibleHeight() {
    var h = sizeMode === 'full' ? fullBox().height : window.innerHeight || 800, sh = (window.screen && window.screen.availHeight) || h;
    return Math.min(h, sh - 150);
  }
  // グラフ以外（見出し・凡例・統計）に必要な高さ
  function fullReserve() {
    var card = document.querySelector('#didcomTemp .dt-detail');
    var head = card.querySelector('.dt-card-head'), leg = $('dt-legend'), st = $('dt-stats');
    return (head ? head.offsetHeight : 40) + (leg ? leg.offsetHeight : 24) + (st ? st.offsetHeight : 70) + 80;
  }
  function setSize(mode) {
    sizeMode = mode;
    var card = document.querySelector('#didcomTemp .dt-detail');
    card.classList.toggle('dt-full', mode === 'full');
    card.classList.toggle('dt-small', mode === 'small');
    var bf = $('dt-full'), bs = $('dt-small');
    bf.querySelector('span').textContent = mode === 'full' ? '元に戻す' : '大きく表示';
    bf.title = mode === 'full' ? '通常の表示に戻す（Esc）' : 'グラフを画面いっぱいに大きく表示（Escで戻る）';
    bf.classList.toggle('on', mode === 'full');
    bs.querySelector('span').textContent = mode === 'small' ? '元に戻す' : '小さく表示';
    bs.title = mode === 'small' ? '通常の大きさに戻す' : 'グラフを低く小さく表示';
    bs.classList.toggle('on', mode === 'small');
    if (mode === 'full') placeFull();
    else { card.style.left = card.style.top = card.style.width = card.style.height = ''; }
    hideHover();
    if (data) renderDetail();
    if (mode === 'full') card.scrollTop = 0;
  }
  function updateZoomUi(t0, t1) {
    var btn = $('dt-zoom-reset'); if (btn) btn.hidden = !zoom;
    $('dt-range-label').innerHTML = (data && data.rangeLabel ? '<span class="dt-past-badge">' + esc(data.rangeLabel) + (data.past ? '' : '（途中まで）') + '</span> ' : '') +
      (zoom ? '表示範囲 ' + fmtT(new Date(t0)) + '〜' + fmtT(new Date(t1)) + '（' + fmtDur(t1 - t0) + '）・' : '') +
      '基準 ' + settings.min + '〜' + settings.max + '℃';
  }
  function resetZoom() { if (!zoom) return; zoom = null; hideHover(); renderDetail(); }
  function plotPx(ev) {
    var c = chartCtx, svgEl = $('dt-chart').querySelector('svg'); if (!c || !svgEl) return null;
    var r = svgEl.getBoundingClientRect();
    return (ev.clientX - r.left) * c.W / r.width;
  }
  function clampPx(px) { var c = chartCtx; return Math.max(c.L, Math.min(c.W - c.R, px)); }
  function onDown(ev) {
    if (!chartCtx || (ev.pointerType === 'mouse' && ev.button !== 0)) return;
    if (ev.target.closest && ev.target.closest('.dt-chart-tools')) return;   // グラフ上のボタンはドラッグ扱いしない
    var px = plotPx(ev); if (px == null || px < chartCtx.L || px > chartCtx.W - chartCtx.R) return;
    drag = { x0: px, cx0: ev.clientX, moved: false };
    try { $('dt-chart').setPointerCapture(ev.pointerId); } catch (e) { /* ignore */ }
    onHover(ev);
  }
  function onMove(ev) {
    if (drag && chartCtx) {
      if (Math.abs(ev.clientX - drag.cx0) > 5) drag.moved = true;
      if (drag.moved) {
        var px = clampPx(plotPx(ev)), sel = $('dt-chart').querySelector('.dt-sel');
        sel.setAttribute('x', Math.min(drag.x0, px).toFixed(1)); sel.setAttribute('width', Math.abs(px - drag.x0).toFixed(1));
        sel.style.display = ''; hideHover(); ev.preventDefault(); return;
      }
    }
    onHover(ev);
  }
  function onUp(ev) {
    if (!drag) return;
    var d = drag; drag = null;
    var sel = $('dt-chart').querySelector('.dt-sel'); if (sel) sel.style.display = 'none';
    if (!d.moved || !chartCtx) return;
    var c = chartCtx, px = clampPx(plotPx(ev)), a = Math.min(d.x0, px), b = Math.max(d.x0, px);
    if (b - a < 8) return;
    var toT = function (p) { return c.t0 + (p - c.L) / (c.W - c.L - c.R) * (c.t1 - c.t0); };
    var ta = toT(a), tb = toT(b), MIN = 5 * 60000;
    if (tb - ta < MIN) { var mid = (ta + tb) / 2; ta = mid - MIN / 2; tb = mid + MIN / 2; }   // 最小5分
    zoom = { devId: selectedId, t0: ta, t1: tb };
    hideHover(); renderDetail();
  }

  // ---------- グラフのホバー表示 ----------
  var chartCtx = null;
  function nearest(a, t) {
    if (!a.length) return null;
    var lo = 0, hi = a.length - 1;
    while (hi - lo > 1) { var m = (lo + hi) >> 1; if (+a[m].t < t) lo = m; else hi = m; }
    return Math.abs(a[lo].t - t) <= Math.abs(a[hi].t - t) ? a[lo] : a[hi];
  }
  function fmtHM(d) { return d.toLocaleTimeString('ja-JP', { timeZone: 'Asia/Tokyo', hour: '2-digit', minute: '2-digit' }); }
  function hideHover() {
    lastHoverEv = null;
    var chart = $('dt-chart'), g = chart.querySelector('.dt-hover'), tip = chart.querySelector('.dt-tip');
    if (g) g.style.display = 'none'; if (tip) tip.hidden = true;
  }

  // ---------- 測定場所（GPS位置と住所） ----------
  var addrCache = {}, addrPending = {}, logsLoading = {}, lastHoverEv = null;

  // 選択中の車両の位置記録（LogRecord）を期間分まとめて1回だけ読み込む
  function ensureLogs(devId) {
    if (!data || !devId) return;
    data.logs = data.logs || {};
    if (data.logs[devId] || logsLoading[devId]) return;
    if (demo) { data.logs[devId] = demoLogs(devId); return; }
    var d = data; logsLoading[devId] = true;
    // 期間開始の時点でどこにいたか（センターにいたか）が分かるよう12時間前から
    call('Get', { typeName: 'LogRecord', search: { deviceSearch: { id: devId }, fromDate: new Date(+d.from - 12 * 3600e3).toISOString(), toDate: d.to.toISOString() }, resultsLimit: 100000 })
      .then(function (list) {
        d.logs[devId] = (list || []).filter(function (r) { return r.latitude || r.longitude; })
          .map(function (r) { return { t: +new Date(r.dateTime), lat: r.latitude, lon: r.longitude, spd: r.speed || 0 }; })
          .sort(function (a, b) { return a.t - b.t; });
      }, function () { d.logs[devId] = []; })
      .then(function () {
        logsLoading[devId] = false;
        if (d !== data) return;
        render();   // センターの段・業務外（センターでエンジンOFF）の判定を反映
        if (lastHoverEv) onHover(lastHoverEv);
      });
  }

  // ---------- エンジンのON/OFF（GOデバイスのイグニッション） ----------
  var ignLoading = {}, ENGINE_ON = '#16a34a', OFF_OUT_COLOR = '#94a3b8';   // エンジンOFF中の範囲外（穏やかな灰色）
  // 選択中の車両のイグニッション記録を期間分1回だけ読み込む（期間開始時点の状態を知るため1日前から）
  function ensureIgn(devId) {
    if (!data || !devId) return;
    data.ign = data.ign || {};
    if (data.ign[devId] || ignLoading[devId]) return;
    if (demo) { data.ign[devId] = demoIgn(devId); setTimeout(function () { if (data) render(); }, 0); return; }   // 逸脱履歴のエンジン列も更新
    var d = data; ignLoading[devId] = true;
    call('Get', { typeName: 'StatusData', search: { deviceSearch: { id: devId }, diagnosticSearch: { id: 'DiagnosticIgnitionId' },
      fromDate: new Date(+d.from - 24 * 3600e3).toISOString(), toDate: d.to.toISOString() }, resultsLimit: 50000 })
      .then(function (list) {
        d.ign[devId] = (list || []).filter(function (s) { return typeof s.data === 'number'; })
          .map(function (s) { return { t: +new Date(s.dateTime), v: s.data }; }).sort(function (a, b) { return a.t - b.t; });
      }, function () { d.ign[devId] = []; })
      .then(function () { ignLoading[devId] = false; if (d === data && selectedId === devId) render(); });   // 逸脱履歴のエンジン列も更新
  }
  // エンジンONの区間 [{start, end, ongoing}]。記録が無ければ null（帯を出さない）
  function engineIntervals(devId) {
    var a = data && data.ign && data.ign[devId];
    if (!a || !a.length) return null;
    var out = [], cur = null;
    a.forEach(function (p) {
      if (p.v !== 0 && !cur) cur = { start: p.t };
      else if (p.v === 0 && cur) { cur.end = p.t; out.push(cur); cur = null; }
    });
    if (cur) { cur.end = +data.to; cur.ongoing = true; out.push(cur); }
    return out;
  }
  // デモ用：走行中はON、納品停車は半分ほどエンジンを止める、夜間はOFF
  function demoIgn(devId) {
    var logs = (data.logs && data.logs[devId]) || [], out = [], on = null;
    logs.forEach(function (r, i) {
      var h = new Date(r.t + 9 * 3600e3).getUTCHours(), want = r.spd > 0 || (h >= 6 && h < 19 && i % 2 === 0);
      if (want !== on) { out.push({ t: r.t - (want ? 2 * 60000 : -3 * 60000), v: want ? 1 : 0 }); on = want; }
    });
    return out;
  }

  // 時刻 t の位置：直前の記録（停車中は記録が止まるため）。直後10分以内の記録の方が近ければそちら
  function positionAt(devId, t) {
    var a = data && data.logs && data.logs[devId];
    if (!a) return undefined;                  // 読み込み中
    var lo = 0, hi = a.length;
    while (lo < hi) { var m = (lo + hi) >> 1; if (a[m].t <= t) lo = m + 1; else hi = m; }
    var p = lo > 0 ? a[lo - 1] : null, n = lo < a.length ? a[lo] : null;
    if (n && n.t - t <= 10 * 60000 && (!p || n.t - t < t - p.t)) return n;
    return p && t - p.t <= 12 * 3600e3 ? p : null;
  }

  // ---------- センター（出発・帰着する拠点） ----------
  // 1) MyGeotab のゾーンのうち、この車両が一番長く停車しているもの（種類「事業所」や名前に「センター」「営業所」などを含むゾーンを優先）
  // 2) ゾーンが無ければ、停車時間が一番長い場所（半径300m）を「センター（推定）」とする
  var zones = null, zonesLoading = false, CENTER_COLOR = '#334155', CENTER_R = 300;
  var CENTER_WORD = /センター|営業所|事業所|倉庫|物流|拠点|本社|支店|デポ|車庫|depot|center|centre|office|warehouse|yard/i;
  function ensureZones() {
    if (zones || zonesLoading) return;
    if (demo) { zones = demoZones(); return; }
    zonesLoading = true;
    call('Get', { typeName: 'Zone', resultsLimit: 20000 }).then(function (list) {
      zones = (list || []).filter(function (z) { return z.points && z.points.length >= 3; }).map(function (z) {
        var types = (z.zoneTypes || []).map(function (t) { return typeof t === 'string' ? t : t && t.id; });
        var xs = z.points.map(function (p) { return p.x; }), ys = z.points.map(function (p) { return p.y; });
        return { name: z.name || '', pts: z.points, office: types.indexOf('ZoneTypeOfficeId') >= 0 || CENTER_WORD.test(z.name || ''),
          box: [Math.min.apply(null, xs), Math.min.apply(null, ys), Math.max.apply(null, xs), Math.max.apply(null, ys)] };
      });
    }, function () { zones = []; }).then(function () {
      zonesLoading = false; if (data) { data.center = {}; render(); }
    });
  }
  function inPoly(z, lon, lat) {
    if (lon < z.box[0] || lon > z.box[2] || lat < z.box[1] || lat > z.box[3]) return false;
    var p = z.pts, inside = false;
    for (var i = 0, j = p.length - 1; i < p.length; j = i++) {
      if ((p[i].y > lat) !== (p[j].y > lat) && lon < (p[j].x - p[i].x) * (lat - p[i].y) / (p[j].y - p[i].y) + p[i].x) inside = !inside;
    }
    return inside;
  }
  function zoneAt(pos) {
    if (!zones || !pos) return null;
    for (var i = 0; i < zones.length; i++) if (inPoly(zones[i], pos.lon, pos.lat)) return zones[i];
    return null;
  }
  function distM(a, b) {
    var k = Math.PI / 180, dx = (a.lon - b.lon) * k * Math.cos((a.lat + b.lat) / 2 * k), dy = (a.lat - b.lat) * k;
    return Math.sqrt(dx * dx + dy * dy) * 6371000;
  }
  // 車両のセンター { name, lat, lon, zone, estimated, iv:[{start,end,ongoing}] }。読み込み中は undefined、見つからなければ null
  function centerFor(devId) {
    var a = data && data.logs && data.logs[devId];
    ensureZones();
    if (!a || !zones) return undefined;
    data.center = data.center || {};
    if (data.center[devId] !== undefined) return data.center[devId];
    // 停車点ごとの停車時間（次の記録まで）
    var stops = [];
    a.forEach(function (p, i) {
      if (p.spd > 3) return;
      var dur = (i + 1 < a.length ? a[i + 1].t : +data.to) - p.t;
      if (dur > 0) stops.push({ p: p, dur: dur });
    });
    var c = null;
    // 1) ゾーン
    var score = new Map();
    stops.forEach(function (s) { var z = zoneAt(s.p); if (z) score.set(z, (score.get(z) || 0) + s.dur); });
    var bestZ = null, bestS = 0;
    score.forEach(function (v, z) { var sc = v * (z.office ? 3 : 1); if (sc > bestS) { bestS = sc; bestZ = z; } });
    if (bestZ && score.get(bestZ) >= 60 * 60000) {
      c = { name: bestZ.name, zone: bestZ, inside: function (p) { return inPoly(bestZ, p.lon, p.lat); } };
      var mid = stops.filter(function (s) { return zoneAt(s.p) === bestZ; })[0].p; c.lat = mid.lat; c.lon = mid.lon;
    } else {
      // 2) 停車時間が一番長い場所（半径300m）
      var groups = [];
      stops.forEach(function (s) {
        var g = groups.filter(function (g) { return distM(g, s.p) <= CENTER_R; })[0];
        if (g) { g.dur += s.dur; } else groups.push({ lat: s.p.lat, lon: s.p.lon, dur: s.dur });
      });
      groups.sort(function (x, y) { return y.dur - x.dur; });
      if (groups[0] && groups[0].dur >= 2 * 3600e3) {
        var g0 = groups[0];
        c = { name: '', estimated: true, lat: g0.lat, lon: g0.lon, inside: function (p) { return distM(g0, p) <= CENTER_R; } };
      }
    }
    if (c) {   // センターにいた区間（センター内の最初の記録〜センター外の最初の記録）
      var iv = [], cur = null;
      a.forEach(function (p) {
        var inC = c.inside(p);
        if (inC && !cur) cur = { start: p.t };
        else if (!inC && cur) { cur.end = p.t; iv.push(cur); cur = null; }
      });
      if (cur) { cur.end = +data.to; cur.ongoing = true; iv.push(cur); }
      c.iv = iv;
    }
    return (data.center[devId] = c);
  }
  // センターにいた区間を運行に合わせて補正（グラフの帯・統計・日別一覧で共通）
  // 1) 10分未満のセンター外（GPSのぶれ・敷地まわりの移動）はつなげる
  // 2) エンジンの記録があれば、出発＝センターを出たときのエンジンONの始まり（出発前のエンジン始動）、
  //    帰着＝戻ってからのエンジンONを（45分未満の停止をはさんで）たどった最後のエンジンOFF
  // 3) 15分未満しかセンターにいなかった区間（近くを通っただけ・範囲のふちに一瞬入っただけ）は帰着とみなさない（今いる区間は残す）
  var CTR_GAP = 10 * 60000, CTR_MIN_STAY = 15 * 60000, ENG_CHAIN = 45 * 60000;
  function centerIv(c, devId) {
    var iv = [];
    c.iv.forEach(function (x) {
      var last = iv[iv.length - 1];
      if (last && +x.start - last.end < CTR_GAP) { last.end = +x.end; last.ongoing = !!x.ongoing; }
      else iv.push({ start: +x.start, end: +x.end, ongoing: !!x.ongoing });
    });
    iv = iv.filter(function (x) { return x.ongoing || x.end - x.start >= CTR_MIN_STAY; });
    var eng = engineIntervals(devId);
    if (!eng || !eng.length) return iv;
    var at = function (t) { return eng.filter(function (g) { return +g.start <= t && +g.end > t; })[0]; };
    return iv.map(function (x) {
      var y = { start: x.start, end: x.end, ongoing: x.ongoing };
      if (!x.ongoing) {   // 出発：センターを出たとき動いていたエンジンONの始まり（センターに着く前から動きっぱなしなら補正しない）
        var dg = at(x.end);
        if (dg && +dg.start > x.start) y.end = +dg.start;
      }
      // 帰着：着いたときのエンジンON（なければ到着時刻）から、45分未満の停止をはさむエンジンONをたどった最後のOFF
      var ga = at(x.start), t = x.start;
      if (ga && !ga.ongoing && +ga.end <= y.end) t = +ga.end;
      if (!ga || t > x.start) {
        eng.forEach(function (g) {
          if (!g.ongoing && +g.start >= t && +g.start - t < ENG_CHAIN && +g.end <= y.end) t = +g.end;
        });
      }
      if (t < y.end) y.start = t;
      return y;
    });
  }
  // 業務外の時間：センターに帰着して（戻ってからの最後の）エンジンOFF〜次にエンジンをかけて出発するまで。
  // エンジンの記録が無い車両・センターが分からない車両は判定しない（空）
  function nonWorking(devId) {
    var c = centerFor(devId); if (!c || !engineIntervals(devId)) return [];
    var a = data.logs[devId], first = a && a.length ? a[0].t : null;
    return centerIv(c, devId).map(function (x) {
      // 位置記録の最初からセンターにいた場合は、それより前もセンターで停めていたとみなす
      return { s: first != null && x.start <= first ? -Infinity : x.start, e: x.ongoing ? Infinity : x.end };
    });
  }
  // 逸脱から業務外の時間を差し引く。残った部分ごとに1件（最高/最低は残った部分で計算し直す）
  function clipNonWorking(evs, devId) {
    var nw = nonWorking(devId); if (!nw.length) return evs;
    var minMs = (settings.minExcursionMin || 0) * 60000, mid = (settings.min + settings.max) / 2, out = [];
    evs.forEach(function (e) {
      var a = +e.start, b = +(e.end || e.lastT), parts = [[a, b]];
      nw.forEach(function (w) {
        var next = [];
        parts.forEach(function (p) {
          if (w.e <= p[0] || w.s >= p[1]) { next.push(p); return; }
          if (w.s > p[0]) next.push([p[0], w.s]);
          if (w.e < p[1]) next.push([w.e, p[1]]);
        });
        parts = next;
      });
      if (parts.length === 1 && parts[0][0] === a && parts[0][1] === b) { out.push(e); return; }   // 業務外と重ならない
      var arr = (data.series[devId] || {})[e.diag.id] || [];
      parts.forEach(function (p) {
        var s = p[0], t = p[1], tail = !e.end && t === b;
        if (!(t - s >= Math.max(minMs, 60000) || (tail && t > s))) return;
        var peak = null;
        arr.forEach(function (q) { if (+q.t >= s && +q.t <= t && (peak == null || Math.abs(q.v - mid) > Math.abs(peak - mid))) peak = q.v; });
        if (peak == null) peak = valAt(arr, s);
        out.push(Object.assign({}, e, { start: new Date(s), end: t === b ? e.end : new Date(t), lastT: tail ? e.lastT : new Date(t),
          duration: t - s, peak: peak == null ? e.peak : peak, cutStart: s > a, cutEnd: t < b }));
      });
    });
    return out;
  }
  // 統計：表示範囲内で最後にセンターを出発した時刻と、次に帰着した時刻（日付をまたぐときは日付も表示）
  function centerStat(c, t0, t1, devId) {
    var iv = centerIv(c, devId), dep = null, ret = null;
    for (var i = 0; i < iv.length; i++) {
      if (!iv[i].ongoing && +iv[i].end >= t0 && +iv[i].end <= t1) { dep = +iv[i].end; ret = iv[i + 1] ? +iv[i + 1].start : null; }
    }
    if (dep == null) {
      var now = iv.some(function (x) { return x.ongoing && +x.start <= t1; });
      return ['センター 出発→帰着', '<span class="dt-muted">' + (now ? 'センターに停車中' : '範囲内の出発なし') + '</span>'];
    }
    var md = function (ms) { var s = jstYmd(ms); return (+s.slice(5, 7)) + '/' + (+s.slice(8, 10)) + ' '; };
    var cross = ret != null ? jstYmd(ret) !== jstYmd(dep) : jstYmd(dep) !== jstYmd(t1);
    var f = function (ms) { return (cross ? '<small class="dt-muted">' + md(ms) + '</small>' : '') + fmtHM(new Date(ms)); };
    return ['センター 出発→帰着', f(dep) + ' → ' + (ret != null ? f(ret) + ' <small class="dt-muted dt-sub">' + fmtDur(ret - dep) + '</small>' : '<span class="dt-muted">運行中</span>')];
  }
  function centerLabel(c) { return c.estimated ? 'センター（推定）' : 'センター：' + c.name; }
  // デモ用のゾーン：名古屋だけ「名古屋センター」をゾーン登録済み、ほかは推定
  function demoZones() {
    var c = DEMO_CITIES['名古屋'], lat = c[0] + DEMO_DEPOT[0], lon = c[1] + DEMO_DEPOT[1], d = 0.002;
    var pts = [{ x: lon - d, y: lat - d }, { x: lon + d, y: lat - d }, { x: lon + d, y: lat + d }, { x: lon - d, y: lat + d }];
    return [{ name: '名古屋センター', pts: pts, office: true, box: [lon - d, lat - d, lon + d, lat + d] }];
  }

  function cleanAddr(s) { return String(s || '').replace(/,?\s*(Japan|日本)\s*$/i, '').replace(/〒?\s*\d{3}-\d{4}\s*/, '').trim(); }
  // 住所を「〜県〜市」程度に短縮（政令市は区まで、郡は町村まで）。日本の住所形式でなければそのまま返す
  var PREF_RE = /(東京都|北海道|京都府|大阪府|[^\s,、]{2,3}県)/;
  function shortAddr(s) {
    var orig = cleanAddr(s);
    s = orig.replace(/\s+/g, '');
    var pm = PREF_RE.exec(s);
    if (!pm) {   // 英語表記など：末尾の「市, 県」だけを残す（例：Toyohashi, Aichi）
      var parts = orig.split(',').map(function (p) { return p.replace(/\d{3}-?\d{4}/, '').trim(); }).filter(Boolean);
      return parts.slice(-2).join(', ');
    }
    var pref = pm[1], rest = s.slice(pm.index + pref.length), m;
    if ((m = /^(.+?市)(?!市)(.+?区)?/.exec(rest))) return pref + m[1] + (m[2] && m[2].length <= 5 ? m[2] : '');  // 〇〇市（〇〇区）
    if ((m = /^(.+?郡.+?[町村])/.exec(rest))) return pref + m[1];                                               // 〇〇郡〇〇町
    if ((m = /^(.+?[区町村])/.exec(rest))) return pref + m[1];                                                  // 東京23区など
    return pref;
  }
  // GetAddresses の結果から短い住所を作る（都道府県・市区町村の項目があれば優先）
  function shortFromResult(a) {
    if (!a) return '';
    var region = a.region || a.state || '', city = a.city || '';
    // 住所全文に都道府県があればそこから切り出す（city 項目は政令市の区だけのことがあるため）
    if (a.formattedAddress && PREF_RE.test(a.formattedAddress.replace(/\s+/g, ''))) return shortAddr(a.formattedAddress);
    if (region && city && PREF_RE.test(region)) return shortAddr(region + city);
    return shortAddr(a.formattedAddress || [region, city, a.street].filter(Boolean).join(' '));
  }
  // GetAddresses の結果から番地までの住所を作る（郵便番号・国名は除く）。納品先の特定用
  function fullFromResult(a) {
    if (!a) return '';
    var f = a.formattedAddress || [a.region || a.state, a.city, a.street].filter(Boolean).join(' ');
    f = cleanAddr(String(f).replace(/^\s*(日本|Japan)\s*[、,]?\s*/i, ''));
    var nospace = f.replace(/\s+/g, ''), pm = PREF_RE.exec(nospace);
    return pm ? nospace.slice(pm.index) : f;    // 日本語表記は都道府県から。英語表記などはそのまま
  }
  // 時刻 t を含む停車区間（位置記録の速度から判定）。走行中なら null
  function stopAt(devId, pos) {
    var a = data && data.logs && data.logs[devId];
    if (!a || !pos || pos.spd > 3) return null;
    var i = a.indexOf(pos); if (i < 0) return null;
    var s = i; while (s > 0 && a[s - 1].spd <= 3) s--;
    var e = i + 1; while (e < a.length && a[e].spd <= 3) e++;
    return { start: a[s].t, end: e < a.length ? a[e].t : null };
  }
  // 時刻 t の温度（計測点の間は直線で結んだ値、なければ45分以内の最寄りの計測値）
  function valAt(arr, t) {
    var ip = interp(arr, t); if (ip) return ip.v;
    var p = nearest(arr, t); return p && Math.abs(p.t - t) <= 45 * 60000 ? p.v : null;
  }
  function stopRow(st) {
    var end = st.end || +data.to, dur = end - st.start;
    if (dur < 3 * 60000) return '';
    var c = chartCtx, chg = [];
    (c ? c.lines : []).forEach(function (ln) {
      var v0 = valAt(ln.a, st.start), v1 = valAt(ln.a, end); if (v0 == null || v1 == null) return;
      var d = v1 - v0, cls = d >= 1 ? ' up' : d <= -1 ? ' down' : '';
      chg.push('<span class="dt-stop-sensor">' + esc(sensorLabel(ln.d.name)) + ' ' + v0.toFixed(1) + '→' + v1.toFixed(1) + '℃' +
        ' <span class="dt-stop-chg' + cls + '">' + (d >= 0 ? '+' : '') + d.toFixed(1) + '℃</span></span>');
    });
    // 日をまたぐ停車は日付も表示（例：11/20 05:20〜11/21 18:28）
    var jd = function (ms) { return new Date(ms + 9 * 3600e3).toISOString().slice(0, 10); };
    var multiDay = jd(st.start) !== jd(end), fmt = multiDay ? function (ms) { return fmtT(new Date(ms)); } : function (ms) { return fmtHM(new Date(ms)); };
    return '<div class="dt-tip-stop"><span class="dt-tip-place-label">停車</span>' + fmt(st.start) + '〜' +
      (st.end ? fmt(st.end) : '停車中') + '（' + fmtDur(dur) + '）' +
      (chg.length ? '<div class="dt-stop-temps"><span class="dt-tip-place-label">停車中の変化</span>' + chg.join('　') + '</div>' : '') + '</div>';
  }
  // 住所（キャッシュ済みなら文字列、取得中なら null）
  function addressFor(pos, forDetail) {
    var key = pos.lat.toFixed(4) + ',' + pos.lon.toFixed(4);
    if (addrCache[key] !== undefined) return addrCache[key];
    if (demo) return (addrCache[key] = demoAddress(pos));
    if (!addrPending[key]) {
      addrPending[key] = true;
      call('GetAddresses', { coordinates: [{ x: pos.lon, y: pos.lat }] }).then(function (r) {
        var a = r && r[0];
        addrCache[key] = fullFromResult(a) || shortFromResult(a);   // 吹き出しでは番地まで表示
      }, function () { addrCache[key] = ''; })
        .then(function () {
          delete addrPending[key];
          if (forDetail && data && selectedId) renderDetail();   // 凡例のセンターの住所
          if (lastHoverEv) onHover(lastHoverEv);
        });
    }
    return null;
  }

  function placeRow(t) {
    var pos = positionAt(selectedId, t), body;
    if (pos === undefined) body = '<span class="dt-muted">取得中…</span>';
    else if (!pos) body = '<span class="dt-muted">位置データなし</span>';
    else {
      var ad = addressFor(pos), ctr = centerFor(selectedId), zn = zoneAt(pos);
      // センターにいる時は「センター」、ほかのゾーン（納品先など）内ならゾーン名を先頭に表示
      body = (ctr && ctr.inside(pos) ? '<b class="dt-tip-center">' + esc(ctr.estimated ? 'センター（推定）' : ctr.name || 'センター') + '</b> '
          : zn ? '<b class="dt-tip-zone">' + esc(zn.name) + '</b> ' : '') +
        (ad === null ? '<span class="dt-muted">住所を取得中…</span>' : esc(ad || (pos.lat.toFixed(5) + ', ' + pos.lon.toFixed(5)))) +
        ' <span class="dt-muted">（' + (pos.spd > 3 ? '走行中 ' + Math.round(pos.spd) + 'km/h' : '停車中') + '）</span>' +
        (Math.abs(pos.t - t) > 30 * 60000 ? ' <span class="dt-muted">' + fmtT(new Date(pos.t)) + ' 時点の位置</span>' : '');
      var st = stopAt(selectedId, pos); if (st) body += stopRow(st);
    }
    return '<div class="dt-tip-place"><span class="dt-tip-place-label">場所</span>' + body + '</div>';
  }

  // デモ用の位置記録（車両名の地名を中心に、日中は走行・夜間は停車）
  var DEMO_CITIES = { '名古屋': [35.170, 136.882, '愛知県名古屋市', ['中区', '中村区', '港区', '熱田区', '北区']],
    '品川': [35.609, 139.730, '東京都品川区', ['東品川', '大井', '八潮', '南品川', '勝島']],
    '大阪': [34.693, 135.502, '大阪府大阪市', ['北区', '此花区', '住之江区', '西淀川区', '中央区']],
    '福岡': [33.590, 130.402, '福岡県福岡市', ['博多区', '東区', '中央区', '南区', '西区']],
    '札幌': [43.062, 141.354, '北海道札幌市', ['中央区', '白石区', '東区', '北区', '豊平区']] };
  var DEMO_DEPOT = [-0.065, -0.02];   // デモのセンター（各都市の中心からの位置のずれ）
  function demoCity(devId) {
    var v = data.vehicles.filter(function (x) { return x.id === devId; })[0], key = v ? v.name.slice(0, 2) : '名古屋';
    return DEMO_CITIES[key] || DEMO_CITIES['名古屋'];
  }
  function demoLogs(devId) {
    var c = demoCity(devId), out = [], seed = devId.length * 31 + devId.charCodeAt(devId.length - 1);
    for (var t = +data.from; t <= +data.to; t += 10 * 60000) {
      var h = (new Date(t + 9 * 3600e3).getUTCHours()), driving = h >= 6 && h < 19;
      var prev = out[out.length - 1], stop = !driving || (Math.floor(t / 600000) + seed) % 12 < 2;   // 日中も2時間ごとに20分の納品停車
      if (!driving) {   // 夜間はセンターに戻って停車
        if (!(prev && prev.depot)) out.push({ t: t, lat: c[0] + DEMO_DEPOT[0], lon: c[1] + DEMO_DEPOT[1], spd: 0, depot: true });
        continue;
      }
      if (stop && prev && prev.spd === 0) continue;   // 停車中は記録しない
      if (stop && prev) { out.push({ t: t, lat: prev.lat, lon: prev.lon, spd: 0 }); continue; }
      var k = (t / 3600e3 + seed) * 0.35;
      out.push({ t: t, lat: c[0] + Math.sin(k) * 0.05, lon: c[1] + Math.cos(k * 1.3) * 0.06, spd: driving ? 25 + Math.round(Math.abs(Math.sin(k * 3)) * 35) : 0 });
    }
    return out;
  }
  function demoAddress(pos) {
    var best = null;
    Object.keys(DEMO_CITIES).forEach(function (k) {
      var c = DEMO_CITIES[k], d = Math.abs(c[0] - pos.lat) + Math.abs(c[1] - pos.lon);
      if (!best || d < best.d) best = { c: c, d: d };
    });
    var wards = best.c[3], i = Math.abs(Math.round(pos.lat * 1000 + pos.lon * 1000)) % wards.length;
    var n = Math.abs(Math.round(pos.lat * 1e4 + pos.lon * 1e4));
    return best.c[2] + wards[i] + (n % 5 + 1) + '丁目' + (n % 23 + 1) + '-' + (n % 9 + 1) + '（デモ）';
  }

  function onHover(ev) {
    lastHoverEv = ev;
    ensureLogs(selectedId);
    var c = chartCtx, chart = $('dt-chart'), svgEl = chart.querySelector('svg'), g = chart.querySelector('.dt-hover'), tip = chart.querySelector('.dt-tip');
    if (!c || !svgEl || !g || !tip) return;
    var rect = svgEl.getBoundingClientRect(), scale = c.W / rect.width;
    var px = (ev.clientX - rect.left) * scale;
    if (px < c.L || px > c.W - c.R || ev.clientY < rect.top || ev.clientY > rect.bottom) { hideHover(); return; }
    var tc = c.t0 + (px - c.L) / (c.W - c.L - c.R) * (c.t1 - c.t0);
    // マウス位置から40px相当（最低30分）以内の計測値だけを対象にする
    var maxGap = Math.max(30 * 60000, (c.t1 - c.t0) * 40 / (c.W - c.L - c.R));
    // 表示範囲内で一番近い「実際の計測点」に吸着する。無ければ推定表示（範囲内に計測点が無い拡大時など）
    var best = null;
    c.lines.forEach(function (ln) {
      var p = nearest(ln.a, tc);
      if (p && +p.t >= c.t0 && +p.t <= c.t1 && (!best || Math.abs(p.t - tc) < Math.abs(best.t - tc))) best = p;
    });
    var snapped = !!(best && Math.abs(best.t - tc) <= maxGap);
    var t = snapped ? +best.t : tc;
    var sx = c.x(t);
    g.style.display = '';
    var hl = g.querySelector('.dt-hl'); hl.setAttribute('x1', sx); hl.setAttribute('x2', sx);
    var circles = g.querySelectorAll('circle'), rows = [];
    c.lines.forEach(function (ln, i) {
      var p = nearest(ln.a, t), cir = circles[i], label = esc(sensorLabel(ln.d.name));
      var sw = '<i style="background:' + ln.c + '"></i>';
      var ip = snapped ? null : interp(ln.a, t);
      if (ip) {
        // 近くに計測点が無い → 前後の計測値から推定（白抜きの点で表示）
        cir.style.display = ''; cir.setAttribute('cx', c.x(t).toFixed(1)); cir.setAttribute('cy', c.y(ip.v).toFixed(1));
        cir.setAttribute('fill', '#fff'); cir.setAttribute('stroke', ln.c); cir.setAttribute('stroke-width', '2');
        rows.push('<div>' + sw + label + '<b class="dt-est-val' + (isOut(ip.v) ? ' ng' : '') + '">≈ ' + fmtV(ip.v) + '</b><span class="dt-est-tag">推定</span>' +
          ' <span class="dt-muted">(' + fmtHM(ip.prev.t) + ' / ' + fmtHM(ip.next.t) + ' の計測から)</span></div>');
        return;
      }
      cir.setAttribute('fill', ln.c); cir.setAttribute('stroke', '#fff'); cir.setAttribute('stroke-width', '1.5');
      if (!snapped || !p || Math.abs(p.t - t) > maxGap) { cir.style.display = 'none'; rows.push('<div>' + sw + label + '<span class="dt-muted">データなし</span></div>'); return; }
      cir.style.display = ''; cir.setAttribute('cx', c.x(+p.t).toFixed(1)); cir.setAttribute('cy', c.y(p.v).toFixed(1));
      var off = Math.abs(p.t - t) > 2 * 60000 ? ' <span class="dt-muted">(' + fmtHM(p.t) + ' 計測)</span>' : '';
      var rt = p.r != null ? ' <span class="dt-rate' + (isRise(p.r) ? ' up' : '') + '">' + fmtRate(p.r) + '</span>' : '';
      rows.push('<div>' + sw + label + '<b' + (isOut(p.v) ? ' class="ng"' : '') + '>' + fmtV(p.v) + '</b>' + rt + off + '</div>');
    });
    if (hasDoor() && !doorData(selectedId)) {
      rows.push('<div><i class="dt-door-swatch dt-door-swatch-none"></i>ドア<span class="dt-muted" style="margin-left:8px">センサーのデータなし</span></div>');
    } else if (hasDoor()) {
      var iv = c.doors.filter(function (d) { return t >= +d.start && t <= +d.end; })[0];
      rows.push('<div><i class="dt-door-swatch" style="background:' + DOOR_COLOR + '"></i>ドア<b>' + (iv ? '開' : '閉') + '</b>' +
        (iv ? ' <span class="dt-muted">(' + fmtHM(iv.start) + '〜' + (iv.ongoing ? '開いたまま' : fmtHM(iv.end) + '・' + fmtDur(iv.end - iv.start)) + ')</span>' : '') + '</div>');
    }
    if (c.engine) {
      var eng = c.engine.filter(function (d) { return t >= +d.start && t <= +d.end; })[0];
      rows.push('<div><i style="background:' + (eng ? ENGINE_ON : '#d1d5db') + '"></i>エンジン<b>' + (eng ? 'ON' : 'OFF') + '</b>' +
        (eng ? ' <span class="dt-muted">(' + fmtHM(new Date(eng.start)) + '〜' + (eng.ongoing ? 'ON のまま' : fmtHM(new Date(eng.end)) + '・' + fmtDur(eng.end - eng.start)) + ')</span>' : '') + '</div>');
    }
    rows.push(placeRow(t));
    tip.innerHTML = '<div class="dt-tip-time">' + fmtT(new Date(t)) + (snapped ? ' <span class="dt-muted">計測</span>' : ' <span class="dt-est-tag">計測点なし</span>') + '</div>' + rows.join('');
    tip.hidden = false;
    // 吹き出しは縦線の右側、はみ出す場合は左側に表示
    var cx = rect.left + sx / scale - chart.getBoundingClientRect().left, cw = chart.clientWidth, tw = tip.offsetWidth;
    tip.style.left = (cx + 14 + tw > cw ? Math.max(0, cx - 14 - tw) : cx + 14) + 'px';
    tip.style.top = Math.max(0, ev.clientY - chart.getBoundingClientRect().top - tip.offsetHeight / 2) + 'px';
  }

  // ---------- 期間（直近◯時間／日付を指定／月を指定） ----------
  var DAY = 24 * 3600e3;
  function jstYmd(ms) { return new Date(ms + 9 * 3600e3).toISOString().slice(0, 10); }
  function jstMidnight(ymd) { return Date.parse(ymd + 'T00:00:00+09:00'); }
  function addMonth(ym, n) { var y = +ym.slice(0, 4), m = +ym.slice(5, 7) - 1 + n; y += Math.floor(m / 12); m = ((m % 12) + 12) % 12; return y + '-' + ('0' + (m + 1)).slice(-2); }
  function ymdW(ms) { return jstYmd(ms).replace(/-/g, '/') + '（' + '日月火水木金土'[new Date(ms + 9 * 3600e3).getUTCDay()] + '）'; }
  // その日を含む週（月曜始まり）の月曜0時
  function weekStart(ymd) { var m0 = jstMidnight(ymd); return m0 - ((new Date(m0 + 9 * 3600e3).getUTCDay() + 6) % 7) * DAY; }
  var PICK_MODES = { day: 1, week: 1, month: 1 };
  // 期間レポートの種類（日次は時間別一覧、週次・月次は日別一覧）
  var REPORT_KIND = { day: { name: '日次', w: 'この日' }, week: { name: '週次', w: 'この週' }, month: { name: '月次', w: 'この月' } };
  // 期間 { from, to, past(過去の期間＝現在を含まない), mode, label }
  function getRange() {
    var mode = $('dt-hours').value, now = Date.now(), from, to, label;
    if (mode === 'day') {
      var d = $('dt-date').value || jstYmd(now - DAY);
      from = jstMidnight(d); to = from + DAY;
      label = ymdW(from);
    } else if (mode === 'week') {
      from = weekStart($('dt-date').value || jstYmd(now - 7 * DAY)); to = from + 7 * DAY;
      label = ymdW(from) + '〜' + ymdW(to - DAY).slice(5);
    } else if (mode === 'month') {
      var m = $('dt-month').value || addMonth(jstYmd(now).slice(0, 7), -1);
      from = jstMidnight(m + '-01'); to = jstMidnight(addMonth(m, 1) + '-01');
      label = m.slice(0, 4) + '年' + (+m.slice(5, 7)) + '月';
    } else {
      to = now; from = now - (+mode || 24) * 3600e3; label = '';
    }
    var past = to <= now - 60000;
    if (to > now) to = now;
    return { from: from, to: to, past: past && !!PICK_MODES[mode], mode: mode, label: label };
  }
  function updatePeriodUi() {
    var mode = $('dt-hours').value, now = Date.now(), pick = !!PICK_MODES[mode];
    $('dt-past').hidden = !pick;
    $('dt-date').hidden = mode !== 'day' && mode !== 'week'; $('dt-month').hidden = mode !== 'month';
    if (mode === 'day' && !$('dt-date').value) $('dt-date').value = jstYmd(now - DAY);          // 初期値は昨日
    if (mode === 'week' && !$('dt-date').value) $('dt-date').value = jstYmd(now - 7 * DAY);     // 初期値は先週
    if (mode === 'month' && !$('dt-month').value) $('dt-month').value = addMonth(jstYmd(now).slice(0, 7), -1);   // 初期値は先月
    $('dt-date').max = jstYmd(now); $('dt-month').max = jstYmd(now).slice(0, 7);
    $('dt-date').title = mode === 'week' ? 'この日を含む週（月曜〜日曜）' : '';
    $('dt-next').disabled = mode === 'day' ? $('dt-date').value >= jstYmd(now)
      : mode === 'week' ? jstYmd(weekStart($('dt-date').value || jstYmd(now)) + 7 * DAY) > jstYmd(now)
      : mode === 'month' ? $('dt-month').value >= jstYmd(now).slice(0, 7) : true;
    $('dt-month-report').hidden = !pick;
    if (pick) $('dt-report-label').textContent = REPORT_KIND[mode].name + 'レポート';
  }
  function stepPeriod(n) {
    var mode = $('dt-hours').value;
    if (mode === 'day' || mode === 'week') $('dt-date').value = jstYmd(jstMidnight($('dt-date').value || jstYmd(Date.now())) + n * (mode === 'week' ? 7 : 1) * DAY + 12 * 3600e3);
    else if (mode === 'month') $('dt-month').value = addMonth($('dt-month').value || jstYmd(Date.now()).slice(0, 7), n);
    else return;
    updatePeriodUi(); zoom = null; refresh();
  }

  // ---------- 更新・CSV ----------
  function refresh() {
    if (loading) return; loading = true;
    $('dt-refresh').disabled = true;
    var range = getRange();
    (demo ? loadDemo(range) : loadLive(range)).then(function (d) {
      d.past = range.past; d.rangeLabel = range.label; d.mode = range.mode;
      data = d;
      showMsg(demo ? 'MyGeotab外で開いているため、デモデータを表示しています。'
        : !d.vehicles.length ? '監視対象：' + d.diagnostics.map(function (x) { return x.name; }).join('、') + '。期間内にデータがある車両はまだありません（センサーの有効化・MAC登録後に表示されます）。'
        : '', true);
      render();
    }).catch(function (e) {
      if (e && e.info) showMsg(e.message, true);
      else showMsg('データ取得に失敗しました：' + (e && e.message ? e.message : e));
    }).then(function () { loading = false; $('dt-refresh').disabled = false; });
  }
  function schedule() {
    clearInterval(timer); timer = null;
    if ($('dt-auto').checked) timer = setInterval(function () { if (!getRange().past) refresh(); }, AUTO_MS);   // 過去の期間は自動更新しない
  }

  function exportCsv() {
    if (!data || !data.events) return;
    var names = {}; data.vehicles.forEach(function (v) { names[v.id] = v.name; });
    var q = function (s) { return '"' + String(s).replace(/"/g, '""') + '"'; };
    var dl = function (lines, name) {
      var blob = new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }); // BOM付き: Excelで文字化けしない
      var a = document.createElement('a'); a.href = URL.createObjectURL(blob);
      a.download = name + '_' + jstYmd(Date.now()) + '.csv'; a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); }, 1000);
    };
    if (evView === 'reach') {   // 「基準到達後の逸脱」を表示中はその一覧を出力
      var rc = [['車両', 'センサー', 'エンジンON', 'エンジンOFF', '基準到達', '逸脱開始', '逸脱終了', '継続時間(分)', '最高/最低(℃)', '下限(℃)', '上限(℃)', '備考'].map(q).join(',')];
      reachExcursions(data.vehicles.filter(inGroup).map(function (v) { return v.id; })).forEach(function (x) {
        rc.push([names[x.devId], sensorLabel(x.diag.name), isFinite(x.engStart) ? fmtFull(new Date(x.engStart)) : '期間前', x.engOngoing ? 'ON中' : fmtFull(new Date(x.engEnd)),
          fmtFull(new Date(x.reach)), fmtFull(new Date(x.start)), x.ongoing ? '継続中' : fmtFull(new Date(x.end)), Math.round(x.dur / 60000), x.peak,
          settings.min, settings.max, x.byOff ? 'エンジンOFFまで範囲外' : ''].map(q).join(','));
      });
      return dl(rc, '基準到達後の温度逸脱');
    }
    if (evView === 'on') {   // 「エンジンON中の逸脱」を表示中はその一覧を出力
      var on = [['車両', 'センサー', '逸脱の開始', '逸脱の終了', '継続時間(分)', '最高/最低(℃)', '下限(℃)', '上限(℃)', '元の逸脱 開始', '元の逸脱 終了', '元の逸脱 継続時間(分)', 'ドア開'].map(q).join(',')];
      onExcursions(data.events).forEach(function (x) {
        var e = x.ev;
        on.push([names[e.devId], sensorLabel(e.diag.name), fmtFull(new Date(x.s)), x.ongoing ? '継続中' : fmtFull(new Date(x.e)), Math.round(x.dur / 60000),
          x.peak == null ? '' : Math.round(x.peak * 10) / 10, settings.min, settings.max, fmtFull(e.start), e.end ? fmtFull(e.end) : '継続中', Math.round(e.duration / 60000),
          !hasDoor() ? '未設定' : !doorData(e.devId) ? DOOR_NONE : e.door ? 'あり' : 'なし'].map(q).join(','));
      });
      return dl(on, 'エンジンON中の温度逸脱');
    }
    var lines = [['車両', 'センサー', '逸脱の開始', '逸脱の終了', '継続時間(分)', '最高/最低(℃)', '下限(℃)', '上限(℃)', 'エンジン', 'うちエンジンON(分)', 'ドア開'].map(q).join(',')];
    data.events.forEach(function (e) {
      var es = evEngine(e);
      lines.push([names[e.devId], sensorLabel(e.diag.name), fmtT(e.start), e.end ? fmtT(e.end) : '継続中', Math.round(e.duration / 60000), e.peak, settings.min, settings.max,
        es.t.replace(/（.*）/, ''), es.onMs == null ? '' : Math.round(es.onMs / 60000),
        !hasDoor() ? '未設定' : !doorData(e.devId) ? DOOR_NONE : e.door ? 'あり' : 'なし'].map(q).join(','));
    });
    dl(lines, '温度逸脱履歴');
  }

  // ---------- レポート出力（PNG / PDF） ----------
  var FONT = '"Hiragino Kaku Gothic ProN","Yu Gothic UI","Meiryo",system-ui,sans-serif';
  function jstStamp() { return new Date(Date.now() + 9 * 3600e3).toISOString().slice(0, 16).replace(/[-:]/g, '').replace('T', '-'); }
  function fmtFull(d) { return d.toLocaleString('ja-JP', { timeZone: 'Asia/Tokyo', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' }); }
  function download(blob, name) {
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(a.href); }, 3000);
  }

  // 出力用の幅でグラフを描き直してSVG・凡例・統計を取り出し、画面表示は元に戻す
  function captureChart(width) {
    renderDetail(width);
    var svgEl = $('dt-chart').querySelector('svg'), ctx = chartCtx, out = null;
    if (svgEl) {
      var c = svgEl.cloneNode(true);
      Array.prototype.forEach.call(c.querySelectorAll('.dt-hover,.dt-sel'), function (n) { n.parentNode.removeChild(n); });
      c.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
      c.setAttribute('width', width); c.setAttribute('height', 300); c.setAttribute('font-family', FONT);
      out = new XMLSerializer().serializeToString(c);
    }
    var legend = Array.prototype.filter.call($('dt-legend').querySelectorAll('span'), function (s) { return !s.classList.contains('dt-hint'); })
      .map(function (s) {
        var i = s.querySelector('i');
        return { color: i ? getComputedStyle(i).backgroundColor : '#999', dot: !!(i && i.classList.contains('dt-dot')),
          dashed: !!(i && i.classList.contains('dt-th-swatch')), text: s.textContent.trim() };
      });
    var stats = Array.prototype.map.call($('dt-stats').querySelectorAll(':scope > div'), function (d) {
      return { label: d.querySelector('span').textContent, value: d.querySelector('strong').textContent.replace(/\s+/g, ' ').trim(), est: d.classList.contains('dt-est'), rise: d.classList.contains('dt-rise') };
    });
    var noteEl = $('dt-stats').querySelector('.dt-est-note');
    var res = { svg: out, legend: legend, stats: stats, note: noteEl ? noteEl.textContent : '', t0: ctx && ctx.t0, t1: ctx && ctx.t1,
      sensors: ctx ? ctx.lines.map(function (ln) { return sensorLabel(ln.d.name); }) : [] };
    renderDetail();
    return res;
  }
  function loadImage(svg) {
    return new Promise(function (res, rej) {
      var img = new Image();
      img.onload = function () { res(img); };
      img.onerror = function () { rej(new Error('グラフ画像の作成に失敗しました。')); };
      img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    });
  }

  function buildReportCanvas(opt) {
    opt = opt || {};
    var v = data && data.vehicles.filter(function (x) { return x.id === selectedId; })[0];
    if (!v || !chartCtx) return Promise.reject(new Error('出力するグラフがありません。車両を選択してください。'));
    var BW = 1100, PAD = 32, CW = BW - PAD * 2, S = 2;
    var info = captureChart(CW);
    if (!info.svg) return Promise.reject(new Error('出力するグラフがありません。'));
    return loadImage(info.svg).then(function (img) {
      var evs = (data.events || []).filter(function (e) { return e.devId === v.id && +e.start < info.t1 && +(e.end || e.lastT) > info.t0; });
      var shown = evs.slice(0, 12);
      var statCols = Math.max(1, Math.min(info.stats.length, 6)), statRows = Math.ceil(info.stats.length / statCols);
      var cv = document.createElement('canvas'); cv.width = BW * S; cv.height = 1400 * S;
      var g = cv.getContext('2d'); g.scale(S, S);
      g.fillStyle = '#fff'; g.fillRect(0, 0, BW, 1400);
      function text(s, x, yy, size, color, weight, align) {
        g.font = (weight || 400) + ' ' + size + 'px ' + FONT; g.fillStyle = color || '#1f2937'; g.textAlign = align || 'left'; g.fillText(s, x, yy);
      }
      var y = PAD;
      text(opt.title || '温度記録レポート', PAD, y + 22, 22, '#111827', 700);
      text('出力日時：' + fmtFull(new Date()), BW - PAD, y + 22, 12, '#6b7280', 400, 'right');
      y += 34; g.fillStyle = '#0b5cad'; g.fillRect(PAD, y, CW, 2); y += 24;
      text('車両：' + v.name + '　　センサー：' + info.sensors.join('、'), PAD, y, 14, '#1f2937', 700); y += 22;
      text('期間：' + fmtFull(new Date(info.t0)) + ' 〜 ' + fmtFull(new Date(info.t1)) + '（' + fmtDur(info.t1 - info.t0) + '）　　基準温度：' +
        settings.min + '〜' + settings.max + '℃' + (riseOn() ? '　　急上昇：+' + settings.riseRate + '℃/時以上' : ''), PAD, y, 13, '#374151'); y += 10;
      g.drawImage(img, PAD, y, CW, 300); y += 308;
      // 凡例
      var lx = PAD;
      info.legend.forEach(function (l) {
        g.font = '400 12px ' + FONT;
        if (lx > PAD && lx + 22 + g.measureText(l.text).width > BW - PAD) { lx = PAD; y += 22; }   // 幅に収まらなければ改行
        g.fillStyle = l.color;
        if (l.dot) { g.beginPath(); g.arc(lx + 4, y + 9, 3.5, 0, Math.PI * 2); g.fill(); lx += 12; }
        else if (l.dashed) {
          g.strokeStyle = '#dc2626'; g.lineWidth = 2; g.setLineDash([4, 3]);
          g.beginPath(); g.moveTo(lx, y + 9); g.lineTo(lx + 16, y + 9); g.stroke(); g.setLineDash([]); g.lineWidth = 1; lx += 22;
        }
        else { g.fillRect(lx, y + 6, 16, 6); lx += 22; }
        text(l.text, lx, y + 14, 12, '#374151'); lx += g.measureText(l.text).width + 18;
      });
      y += 30;
      // 統計
      var bw = (CW - (statCols - 1) * 10) / statCols;
      info.stats.forEach(function (s, i) {
        var cx = PAD + (i % statCols) * (bw + 10), cy = y + Math.floor(i / statCols) * 58;
        g.fillStyle = s.est ? '#fffbeb' : s.rise ? '#fff7ed' : '#f3f4f6'; g.fillRect(cx, cy, bw, 50);
        if (s.est || s.rise) {
          g.strokeStyle = s.est ? '#f59e0b' : '#fdba74'; if (s.est) g.setLineDash([4, 3]);
          g.strokeRect(cx + 0.5, cy + 0.5, bw - 1, 49); g.setLineDash([]);
        }
        text(s.label, cx + 10, cy + 18, 11, s.est ? '#92400e' : '#6b7280');
        var fs = 15; g.font = '700 15px ' + FONT;
        while (fs > 11 && g.measureText(s.value).width > bw - 16) { fs--; g.font = '700 ' + fs + 'px ' + FONT; }   // 枠に収まるよう文字を小さく
        text(s.value, cx + 10, cy + 39, fs, s.rise ? '#c2410c' : s.est ? '#78350f' : '#111827', 700);
      });
      y += statRows * 58;
      if (info.note) { text(info.note, PAD, y + 12, 11, '#92400e'); y += 22; }
      y += 22;
      if (opt.summary) {   // 期間レポート：逸脱履歴は後のページに全件出すので、ここは期間のまとめ
        text(opt.summaryTitle || 'この期間のまとめ', PAD, y, 14, '#111827', 700); y += 12;
        opt.summary.forEach(function (s) { text('・' + s, PAD + 6, y + 14, 13, '#1f2937'); y += 22; });
        y += 10;
        text('MyGeotab 温度モニター v' + VERSION + '　｜　時刻は日本時間　｜　' + (opt.tableName || '日別一覧') + '・温度逸脱履歴（全件）は次のページ以降', PAD, y, 10, '#9ca3af');
        var oh = y + PAD - 12, oc = document.createElement('canvas');
        oc.width = BW * S; oc.height = oh * S; oc.getContext('2d').drawImage(cv, 0, 0);
        return { canvas: oc, name: '' };
      }
      // 逸脱履歴
      text('温度逸脱履歴（この期間）', PAD, y, 14, '#111827', 700); y += 10;
      var cols = [['センサー', 0], ['逸脱の開始', 110], ['逸脱の終了', 290], ['継続時間', 470], ['最高/最低', 610], ['ドア開', 750]];
      g.fillStyle = '#f3f4f6'; g.fillRect(PAD, y, CW, 26);
      cols.forEach(function (c) { text(c[0], PAD + 10 + c[1], y + 17, 12, '#6b7280', 700); });
      y += 26;
      if (!shown.length) { text('この期間の逸脱はありません', PAD + 10, y + 17, 12, '#6b7280'); y += 26; }
      shown.forEach(function (e) {
        var vals = [sensorLabel(e.diag.name), fmtFull(e.start), e.end ? fmtFull(e.end) : '継続中', fmtDur(e.duration), fmtV(e.peak), !hasDoor() ? '未設定' : !doorData(e.devId) ? DOOR_NONE : e.door ? 'あり' : '-'];
        vals.forEach(function (s, i) { text(s, PAD + 10 + cols[i][1], y + 17, 12, (i === 2 && !e.end) || i === 4 ? '#dc2626' : '#1f2937'); });
        g.fillStyle = '#e5e7eb'; g.fillRect(PAD, y + 25, CW, 1); y += 26;
      });
      if (evs.length > shown.length) { text('ほか ' + (evs.length - shown.length) + ' 件（全件は「CSV出力」で確認できます）', PAD + 10, y + 16, 11, '#6b7280'); y += 22; }
      y += 24;
      text('MyGeotab 温度モニター v' + VERSION + '　｜　時刻は日本時間　｜　「（推定）」は計測点が無い範囲を前後の計測値から推定した値です', PAD, y, 10, '#9ca3af');
      // 使った高さで切り出し
      var outH = y + PAD - 12, out = document.createElement('canvas');
      out.width = BW * S; out.height = outH * S;
      out.getContext('2d').drawImage(cv, 0, 0);
      return { canvas: out, name: '温度記録_' + v.name.replace(/[\\/:*?"<>|\s]/g, '') + '_' + jstStamp() };
    });
  }

  // JPEG画像1枚をA4横に貼ったPDFを生成（外部ライブラリ不要）
  function makePdf(jpg, imgW, imgH) { return makePdfPages([{ jpg: jpg, w: imgW, h: imgH }]); }
  // 複数ページ版：pages = [{ jpg: Uint8Array, w, h }]（各ページA4横に1枚ずつ）
  function makePdfPages(pages) {
    var PW = 842, PH = 595, M = 24, parts = [], len = 0, offs = [], N = pages.length;
    function str(s) { var b = new Uint8Array(s.length); for (var i = 0; i < s.length; i++) b[i] = s.charCodeAt(i) & 0xff; parts.push(b); len += b.length; }
    function obj(n, body) { offs[n] = len; str(n + ' 0 obj\n' + body + '\nendobj\n'); }
    str('%PDF-1.4\n%\xe2\xe3\xcf\xd3\n');
    obj(1, '<< /Type /Catalog /Pages 2 0 R >>');
    var kids = pages.map(function (p, i) { return (3 + i * 3) + ' 0 R'; }).join(' ');
    obj(2, '<< /Type /Pages /Kids [' + kids + '] /Count ' + N + ' >>');
    pages.forEach(function (p, i) {
      var pn = 3 + i * 3, im = pn + 1, cn = pn + 2;
      var sc = Math.min((PW - 2 * M) / p.w, (PH - 2 * M) / p.h);
      var dw = p.w * sc, dh = p.h * sc, dx = (PW - dw) / 2, dy = PH - M - dh;   // 上寄せ
      var content = 'q ' + dw.toFixed(2) + ' 0 0 ' + dh.toFixed(2) + ' ' + dx.toFixed(2) + ' ' + dy.toFixed(2) + ' cm /Im0 Do Q';
      obj(pn, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ' + PW + ' ' + PH + '] /Resources << /XObject << /Im0 ' + im + ' 0 R >> >> /Contents ' + cn + ' 0 R >>');
      offs[im] = len;
      str(im + ' 0 obj\n<< /Type /XObject /Subtype /Image /Width ' + p.w + ' /Height ' + p.h +
        ' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ' + p.jpg.length + ' >>\nstream\n');
      parts.push(p.jpg); len += p.jpg.length;
      str('\nendstream\nendobj\n');
      obj(cn, '<< /Length ' + content.length + ' >>\nstream\n' + content + '\nendstream');
    });
    var total = 3 + N * 3, xref = len, x = 'xref\n0 ' + total + '\n0000000000 65535 f \n';
    for (var n = 1; n < total; n++) x += ('0000000000' + offs[n]).slice(-10) + ' 00000 n \n';
    str(x + 'trailer\n<< /Size ' + total + ' /Root 1 0 R >>\nstartxref\n' + xref + '\n%%EOF\n');
    return new Blob(parts, { type: 'application/pdf' });
  }
  function canvasJpg(cv) {
    return new Promise(function (res, rej) {
      cv.toBlob(function (b) {
        if (!b) return rej(new Error('PDFの作成に失敗しました。'));
        var fr = new FileReader();
        fr.onload = function () { res({ jpg: new Uint8Array(fr.result), w: cv.width, h: cv.height }); };
        fr.onerror = function () { rej(new Error('PDFの作成に失敗しました。')); };
        fr.readAsArrayBuffer(b);
      }, 'image/jpeg', 0.92);
    });
  }

  // ---------- 月次レポート ----------
  // 位置記録・エンジン・ゾーンの読み込みを待つ（最大20秒）
  function waitDetailData(devId) {
    ensureLogs(devId); ensureIgn(devId); ensureZones();
    return new Promise(function (res) {
      var t0 = Date.now();
      (function chk() {
        if ((data.logs && data.logs[devId] && data.ign && data.ign[devId] && zones) || Date.now() - t0 > 20000) return res();
        setTimeout(chk, 300);
      })();
    });
  }
  function clipMs(ivs, a, b) {
    return (ivs || []).reduce(function (s, iv) { return s + Math.max(0, Math.min(+iv.end, b) - Math.max(+iv.start, a)); }, 0);
  }
  // 区切りごとの集計（step＝DAY で日別（日本時間の0時〜24時）、3600e3 で時間別）
  function dailyRows(v, step) {
    step = step || DAY;
    var s = data.series[v.id] || {}, eng = engineIntervals(v.id), doors = hasDoor() && doorData(v.id) ? doorIntervals(v.id) : null;
    var ctr = centerFor(v.id), evs = (data.events || []).filter(function (e) { return e.devId === v.id; });
    var rows = [];
    for (var d0 = +data.from; d0 < +data.to; d0 += step) {
      var d1 = Math.min(d0 + step, +data.to), vals = [];
      data.diagnostics.forEach(function (dg) { (s[dg.id] || []).forEach(function (p) { if (+p.t >= d0 && +p.t < d1) vals.push(p.v); }); });
      var dayEv = evs.map(function (e) { return { s: Math.max(+e.start, d0), e: Math.min(+(e.end || e.lastT), d1), start: +e.start }; }).filter(function (x) { return x.e > x.s; });
      var exMs = dayEv.reduce(function (a, x) { return a + x.e - x.s; }, 0);
      var engOn = engineOnIntervals(v.id), exOn = eng ? dayEv.reduce(function (a, x) { return a + clipMs(engOn, x.s, x.e); }, 0) : null;
      var dep = null, ret = null;
      if (ctr) centerIv(ctr, v.id).forEach(function (iv) {
        if (!iv.ongoing && +iv.end >= d0 && +iv.end < d1 && dep == null) dep = +iv.end;
        if (+iv.start >= d0 && +iv.start < d1 && +iv.start > +data.from) ret = +iv.start;
      });
      rows.push({ d0: d0, n: vals.length, min: vals.length ? Math.min.apply(null, vals) : null, max: vals.length ? Math.max.apply(null, vals) : null,
        avg: vals.length ? vals.reduce(function (a, b) { return a + b; }, 0) / vals.length : null,
        exN: dayEv.filter(function (x) { return x.start >= d0; }).length, exMs: exMs, exOn: exOn,
        engMs: eng ? clipMs(eng, d0, d1) : null, doorN: doors ? doors.filter(function (iv) { return +iv.start >= d0 && +iv.start < d1; }).length : null,
        dep: dep, ret: ret });
    }
    return rows;
  }
  // 表のページ（A4横の比率）を描く共通処理
  function tablePage(title, sub, cols, rows, foot) {
    var BW = 1100, BH = Math.round(BW * 595 / 842), PAD = 32, S = 2, cv = document.createElement('canvas');
    cv.width = BW * S; cv.height = BH * S;
    var g = cv.getContext('2d'); g.scale(S, S); g.fillStyle = '#fff'; g.fillRect(0, 0, BW, BH);
    function text(s, x, yy, size, color, weight, align) { g.font = (weight || 400) + ' ' + size + 'px ' + FONT; g.fillStyle = color || '#1f2937'; g.textAlign = align || 'left'; g.fillText(s, x, yy); }
    var y = PAD;
    text(title, PAD, y + 18, 18, '#111827', 700);
    var tw = g.measureText(title).width; g.font = '400 12px ' + FONT;
    if (PAD + tw + 30 + g.measureText(sub).width > BW - PAD) { text(sub, PAD, y + 40, 12, '#6b7280'); y += 22; }   // 長い説明は2行目に
    else text(sub, BW - PAD, y + 18, 12, '#6b7280', 400, 'right');
    y += 28; g.fillStyle = '#0b5cad'; g.fillRect(PAD, y, BW - PAD * 2, 2); y += 10;
    var rh = Math.min(26, Math.floor((BH - y - PAD - 30) / (rows.length + 1)));
    g.fillStyle = '#f3f4f6'; g.fillRect(PAD, y, BW - PAD * 2, rh);
    cols.forEach(function (c) { text(c[0], PAD + c[1] + (c[2] === 'right' ? c[3] : 8), y + rh - 7, 11, '#6b7280', 700, c[2]); });
    y += rh;
    rows.forEach(function (r) {
      if (r.bg) { g.fillStyle = r.bg; g.fillRect(PAD, y, BW - PAD * 2, rh); }
      r.cells.forEach(function (cell, i) {
        var c = cols[i], o = typeof cell === 'object' && cell ? cell : { t: cell };
        text(o.t == null ? '-' : String(o.t), PAD + c[1] + (c[2] === 'right' ? c[3] : 8), y + rh - 7, 12, o.color || '#1f2937', o.bold || r.bold ? 700 : 400, c[2]);
      });
      g.fillStyle = '#e5e7eb'; g.fillRect(PAD, y + rh - 1, BW - PAD * 2, 1); y += rh;
    });
    text(foot, PAD, BH - PAD + 8, 10, '#9ca3af');
    return cv;
  }
  // 期間レポート（日次・週次・月次）。日次は時間別一覧、週次・月次は日別一覧
  function exportPeriodReport() {
    var v = data && data.vehicles.filter(function (x) { return x.id === selectedId; })[0];
    var kind = data && REPORT_KIND[data.mode];
    if (!v || !kind) { alert('期間で「日付を指定」「週を指定」「月を指定」のいずれかを選び、車両を選択してください。'); return; }
    var hourly = data.mode === 'day', unit = hourly ? '時間' : '日', tableName = hourly ? '時間別一覧' : '日別一覧';
    var btn = $('dt-month-report'); btn.disabled = true;
    var oldZoom = zoom; zoom = null;
    var month = data.rangeLabel + (data.past ? '' : '（' + fmtFull(data.to) + ' まで）');
    waitDetailData(v.id).then(function () {
      renderDetail();
      var rows = dailyRows(v, hourly ? 3600e3 : DAY), eng = engineIntervals(v.id);
      var evs = (data.events || []).filter(function (e) { return e.devId === v.id; }).slice().sort(function (a, b) { return a.start - b.start; });
      var exAll = rows.reduce(function (a, r) { return a + r.exMs; }, 0), exOn = eng ? rows.reduce(function (a, r) { return a + r.exOn; }, 0) : null;
      var dataDays = rows.filter(function (r) { return r.n; }).length, exDays = rows.filter(function (r) { return r.exMs > 0; }).length;
      var summary = [
        '温度データのある' + unit + '：' + dataDays + unit + ' ／ ' + rows.length + unit,
        '温度逸脱：' + evs.length + '件' + (hourly ? '' : '（' + exDays + '日）') + '　合計 ' + (exAll ? fmtDur(exAll) : 'なし') +
          (eng ? '　うちエンジンON中 ' + (exOn ? fmtDur(exOn) : 'なし') + '（冷凍機の異常の可能性があるのはこちら）' : '')
      ];
      if (eng) summary.push('エンジンON 合計：' + fmtDur(rows.reduce(function (a, r) { return a + r.engMs; }, 0)));
      var ctr = centerFor(v.id);
      if (ctr) {
        if (hourly) {
          var tl = function (k) { var a = rows.filter(function (r) { return r[k] != null; }).map(function (r) { return fmtHM(new Date(r[k])); }); return a.length ? a.join('、') : 'なし'; };
          summary.push(centerLabel(ctr) + '　センター出発：' + tl('dep') + '　帰着：' + tl('ret'));
        } else summary.push(centerLabel(ctr) + '　センターを出発した日：' + rows.filter(function (r) { return r.dep != null; }).length + '日');
      }
      return buildReportCanvas({ title: kind.name + '温度記録レポート　' + data.rangeLabel, summary: summary, summaryTitle: kind.w + 'のまとめ', tableName: tableName }).then(function (p1) {
        var pages = [p1.canvas], wk = '日月火水木金土';
        var f = function (x) { return x == null ? '-' : fmtV(x); }, hm = function (ms) { return ms == null ? '-' : fmtHM(new Date(ms)); };
        var foot = function (n) { return 'MyGeotab 温度モニター v' + VERSION + '　｜　' + v.name + '　｜　' + month + '　｜　時刻は日本時間'; };
        // 日別一覧（日次は時間別一覧）
        var cols = [[hourly ? '時間' : '日付', 0], ['最低', 90, 'right', 60], ['最高', 160, 'right', 60], ['平均', 230, 'right', 60], ['逸脱', 300, 'right', 40],
          ['逸脱時間（エンジンON中）', 350], ['逸脱時間（全体）', 520], ['エンジンON', 650], ['ドア開', 760], ['センター出発', 840], ['センター帰着', 940]];
        var trs = rows.map(function (r) {
          var dw = new Date(r.d0 + 9 * 3600e3).getUTCDay(), date = jstYmd(r.d0).slice(5).replace('-', '/') + '（' + wk[dw] + '）';
          if (hourly) { date = fmtHM(new Date(r.d0)) + '〜'; dw = -1; }
          return { bg: dw === 0 || dw === 6 ? '#fafafa' : null, cells: [
            { t: date, color: dw === 0 ? '#dc2626' : dw === 6 ? '#2563eb' : null },
            { t: f(r.min), color: r.min != null && isOut(r.min) ? '#dc2626' : null }, { t: f(r.max), color: r.max != null && isOut(r.max) ? '#dc2626' : null }, f(r.avg),
            r.n ? r.exN + '件' : '-',
            eng ? { t: r.exOn ? fmtDur(r.exOn) : r.n ? 'なし' : '-', color: r.exOn ? '#dc2626' : null, bold: !!r.exOn } : '記録なし',
            r.exMs ? fmtDur(r.exMs) : r.n ? 'なし' : '-', eng ? (r.engMs ? fmtDur(r.engMs) : 'なし') : '-',
            r.doorN == null ? (hasDoor() ? 'データなし' : '-') : r.doorN + '回', hm(r.dep), hm(r.ret)] };
        });
        var all = rows.filter(function (r) { return r.n; });
        trs.push({ bold: true, bg: '#eef2ff', cells: [kind.name.charAt(0) + '合計',
          all.length ? fmtV(Math.min.apply(null, all.map(function (r) { return r.min; }))) : '-', all.length ? fmtV(Math.max.apply(null, all.map(function (r) { return r.max; }))) : '-',
          all.length ? fmtV(all.reduce(function (a, r) { return a + r.avg * r.n; }, 0) / all.reduce(function (a, r) { return a + r.n; }, 0)) : '-',
          evs.length + '件', eng ? (exOn ? fmtDur(exOn) : 'なし') : '記録なし', exAll ? fmtDur(exAll) : 'なし',
          eng ? fmtDur(rows.reduce(function (a, r) { return a + r.engMs; }, 0)) : '-',
          rows.some(function (r) { return r.doorN != null; }) ? rows.reduce(function (a, r) { return a + (r.doorN || 0); }, 0) + '回' : '-', '', ''] });
        pages.push(tablePage(tableName + '　' + data.rangeLabel, v.name + '　基準 ' + settings.min + '〜' + settings.max + '℃', cols, trs, foot()));
        // エンジンON中の温度逸脱（逸脱のうちエンジンONの部分だけ。1ページ22件）
        if (eng) {
          var ons = onExcursions(evs), onTot = ons.reduce(function (a, x) { return a + x.dur; }, 0);
          var ocols = [['No.', 0], ['センサー', 40], ['逸脱の開始', 140], ['逸脱の終了', 300], ['継続時間', 460], ['最高/最低', 570], ['元の逸脱（開始〜終了・継続時間）', 670], ['ドア開', 960]];
          var orows = ons.map(function (x, i) {
            var e = x.ev;
            return { cells: [i + 1, sensorLabel(e.diag.name), fmtFull(new Date(x.s)), x.ongoing ? '継続中' : fmtFull(new Date(x.e)), { t: fmtDur(x.dur), color: '#b91c1c', bold: true },
              { t: x.peak == null ? '-' : fmtV(x.peak), color: '#dc2626' },
              { t: fmtT(e.start) + '〜' + (e.end ? fmtT(e.end) : '継続中') + '（' + fmtDur(e.duration) + '）', color: '#6b7280' },
              !hasDoor() ? '未設定' : !doorData(e.devId) ? DOOR_NONE : e.door ? 'あり' : '-'] };
          });
          if (orows.length) orows.push({ bold: true, bg: '#fef2f2', cells: ['', '合計', ons.length + '件', '', { t: fmtDur(onTot), color: '#b91c1c', bold: true }] });
          else orows = [{ cells: ['', kind.w + 'にエンジンON中の逸脱はありません'] }];
          for (var oi = 0, opg = 1, onp = Math.ceil(orows.length / 22); oi < orows.length; oi += 22, opg++) {
            pages.push(tablePage('エンジンON中の温度逸脱　' + data.rangeLabel + (onp > 1 ? '（' + opg + '/' + onp + '）' : ''),
              v.name + '　' + ons.length + '件　合計 ' + (onTot ? fmtDur(onTot) : 'なし') + '　※エンジンが動いていたのに温度が基準を外れた時間（冷凍機の異常の可能性）', ocols, orows.slice(oi, oi + 22), foot()));
          }
        }
        // 基準到達後の逸脱（エンジンONで一度基準内に冷えた後、エンジンOFFまでに範囲外へ出た日時）
        if (eng) {
          var rx = reachExcursions([v.id]), rxTot = rx.reduce(function (a, x) { return a + x.dur; }, 0);
          var rcols = [['No.', 0], ['センサー', 40], ['エンジンON〜OFF', 120], ['基準到達', 360], ['逸脱開始', 480], ['逸脱終了', 640], ['継続時間', 830], ['最高/最低', 940]];
          var rrows = rx.map(function (x, i) {
            return { cells: [i + 1, sensorLabel(x.diag.name),
              { t: (isFinite(x.engStart) ? fmtT(new Date(x.engStart)) : '期間前') + '〜' + (x.engOngoing ? 'ON中' : fmtT(new Date(x.engEnd))), color: '#6b7280' },
              fmtT(new Date(x.reach)), { t: fmtFull(new Date(x.start)), bold: true },
              x.ongoing ? '継続中' : fmtFull(new Date(x.end)) + (x.byOff ? '（OFF）' : ''),
              { t: fmtDur(x.dur), color: '#b91c1c', bold: true }, { t: fmtV(x.peak), color: '#dc2626' }] };
          });
          if (rrows.length) rrows.push({ bold: true, bg: '#fef2f2', cells: ['', '合計', rx.length + '件', '', '', '', { t: fmtDur(rxTot), color: '#b91c1c', bold: true }] });
          else rrows = [{ cells: ['', kind.w + 'に基準到達後の逸脱はありません'] }];
          for (var ri = 0, rpg = 1, rnp = Math.ceil(rrows.length / 22); ri < rrows.length; ri += 22, rpg++) {
            pages.push(tablePage('基準到達後の温度逸脱　' + data.rangeLabel + (rnp > 1 ? '（' + rpg + '/' + rnp + '）' : ''),
              v.name + '　' + rx.length + '件　合計 ' + (rxTot ? fmtDur(rxTot) : 'なし') + '　※エンジンONで一度基準内に冷えた後、エンジンOFFまでに基準を外れた時間（「（OFF）」はエンジンOFFまで戻らず）',
              rcols, rrows.slice(ri, ri + 22), foot()));
          }
        }
        // 温度逸脱履歴（全件、1ページ22件）
        var ecols = [['No.', 0], ['センサー', 40], ['逸脱の開始', 140], ['逸脱の終了', 300], ['継続時間', 460], ['最高/最低', 580], ['エンジン', 690], ['ON中の時間', 790], ['ドア開', 920]];
        var erows = evs.map(function (e, i) {
          var es = evEngine(e), on = es.onMs;
          var st = { none: '記録なし', off: 'OFF中', on: 'ON中', part: '一部ON' }[es.k];
          return { cells: [i + 1, sensorLabel(e.diag.name), fmtFull(e.start), e.end ? fmtFull(e.end) : '継続中', fmtDur(e.duration), { t: fmtV(e.peak), color: '#dc2626' },
            { t: st, color: st === 'OFF中' ? '#64748b' : st === '記録なし' ? null : '#dc2626', bold: st !== 'OFF中' && st !== '記録なし' }, on == null ? '-' : on ? fmtDur(on) : 'なし',
            !hasDoor() ? '未設定' : !doorData(e.devId) ? DOOR_NONE : e.door ? 'あり' : '-'] };
        });
        if (!erows.length) erows = [{ cells: ['', kind.w + 'の逸脱はありません'] }];
        for (var i = 0, pg = 1, np = Math.ceil(erows.length / 22); i < erows.length; i += 22, pg++) {
          pages.push(tablePage('温度逸脱履歴　' + data.rangeLabel + (np > 1 ? '（' + pg + '/' + np + '）' : ''), v.name + '　全' + evs.length + '件', ecols, erows.slice(i, i + 22), foot()));
        }
        return Promise.all(pages.map(canvasJpg)).then(function (jpgs) {
          var ymd = function (ms) { return jstYmd(ms).replace(/-/g, ''); };
          var tag = data.mode === 'month' ? ymd(+data.from).slice(0, 6) : data.mode === 'week' ? ymd(+data.from) + '-' + ymd(+data.from + 6 * DAY) : ymd(+data.from);
          download(makePdfPages(jpgs), kind.name + '温度記録_' + v.name.replace(/[\\/:*?"<>|\s]/g, '') + '_' + tag + '.pdf');
        });
      });
    }).catch(function (e) { alert(e && e.message ? e.message : e); })
      .then(function () { btn.disabled = false; zoom = oldZoom; if (data) renderDetail(); });
  }

  function exportReport(kind) {
    var btn = $(kind === 'pdf' ? 'dt-save-pdf' : 'dt-save-png'); btn.disabled = true;
    buildReportCanvas().then(function (r) {
      return new Promise(function (res, rej) {
        if (kind === 'png') {
          r.canvas.toBlob(function (b) { if (!b) return rej(new Error('画像の作成に失敗しました。')); download(b, r.name + '.png'); res(); }, 'image/png');
        } else {
          r.canvas.toBlob(function (b) {
            if (!b) return rej(new Error('PDFの作成に失敗しました。'));
            var fr = new FileReader();
            fr.onload = function () { download(makePdf(new Uint8Array(fr.result), r.canvas.width, r.canvas.height), r.name + '.pdf'); res(); };
            fr.onerror = function () { rej(new Error('PDFの作成に失敗しました。')); };
            fr.readAsArrayBuffer(b);
          }, 'image/jpeg', 0.92);
        }
      });
    }).catch(function (e) { alert(e && e.message ? e.message : e); })
      .then(function () { btn.disabled = false; });
  }

  // ---------- 設定画面 ----------
  // 診断項目の検索・選択リスト（温度センサー用とドアセンサー用で共用）
  function Picker(prefix, defaultQuery) { this.p = prefix; this.q = defaultQuery; this.draft = []; }
  Picker.prototype.render = function (list, fromSearch) {
    var chosen = {}; this.draft.forEach(function (d) { chosen[d.id] = 1; });
    $(this.p + '-list').innerHTML = list.map(function (d) {
      return '<label><input type="checkbox" data-id="' + esc(d.id) + '" data-name="' + esc(d.name) + '"' + (chosen[d.id] ? ' checked' : '') + '> ' +
        esc(d.name) + ' <code>' + esc(d.id) + '</code></label>';
    }).join('') || '<p class="dt-muted" style="padding:8px">' + (fromSearch ? '該当なし（別のキーワードで検索してください）' : '未選択（検索して選んでください）') + '</p>';
  };
  // 表示中のチェック状態を反映した選択結果（表示されていない選択済み項目は保持）
  Picker.prototype.collect = function () {
    var shown = {}, picked = [];
    Array.prototype.forEach.call($(this.p + '-list').querySelectorAll('input[type=checkbox]'), function (cb) {
      shown[cb.dataset.id] = 1; if (cb.checked) picked.push({ id: cb.dataset.id, name: cb.dataset.name });
    });
    return this.draft.filter(function (d) { return !shown[d.id]; }).concat(picked);
  };
  Picker.prototype.search = function () {
    var self = this;
    self.draft = self.collect();
    if (demo) { self.render(self.draft); return; }
    $(self.p + '-list').innerHTML = '<p class="dt-muted" style="padding:8px">検索中…</p>';
    findDiagnostics($(self.p + '-query').value.trim() || self.q).then(function (l) { self.render(l, true); }).catch(function (e) {
      $(self.p + '-list').innerHTML = '<p class="dt-muted" style="padding:8px">検索に失敗しました：' + esc(e && e.message || e) + '</p>';
    });
  };
  var tempPicker = new Picker('set-diag', ''), doorPicker = new Picker('set-door', 'Contact sensor');

  function openSettings() {
    $('set-profile').value = settings.profile; $('set-min').value = settings.min; $('set-max').value = settings.max;
    $('set-minex').value = settings.minExcursionMin; $('set-stale').value = settings.staleMinutes;
    $('set-rise').value = settings.riseRate; $('set-risewin').value = settings.riseWindowMin; $('set-caution').value = settings.cautionWidth;
    $('set-door-invert').checked = !!settings.doorInvert;
    tempPicker.draft = (settings.diagnostics.length ? settings.diagnostics : (data ? data.diagnostics : [])).slice();
    doorPicker.draft = ((settings.doorDiagnostics || []).length ? settings.doorDiagnostics : (demo && data ? data.doorDiags : [])).slice();
    tempPicker.render(tempPicker.draft); doorPicker.render(doorPicker.draft);
    $('dt-settings').hidden = false;
  }
  function saveFromForm() {
    settings.profile = $('set-profile').value;
    settings.min = parseFloat($('set-min').value); settings.max = parseFloat($('set-max').value);
    settings.minExcursionMin = Math.max(0, parseInt($('set-minex').value, 10) || 0);
    settings.staleMinutes = Math.max(1, parseInt($('set-stale').value, 10) || 30);
    settings.riseRate = Math.max(0, parseFloat($('set-rise').value) || 0);
    settings.riseWindowMin = Math.max(10, parseInt($('set-risewin').value, 10) || 60);
    var cwv = parseFloat($('set-caution').value); settings.cautionWidth = isNaN(cwv) ? 8 : Math.max(0, cwv);
    if (!(settings.min < settings.max)) { alert('下限は上限より小さい値にしてください。'); return; }
    settings.doorInvert = $('set-door-invert').checked;
    if (!demo) {
      settings.diagnostics = tempPicker.collect();
      settings.doorDiagnostics = doorPicker.collect();
      settings.doorAutoDone = true;
    }
    saveSettings(); $('dt-settings').hidden = true; refresh();
  }

  // ---------- 車両一覧とグラフの幅（仕切りのドラッグ・たたむボタン） ----------
  var LIST_MIN = 260, CHART_MIN = 420;
  function applySplit() {
    var m = root.querySelector('.dt-main'), b = $('dt-split-btn');
    m.classList.toggle('dt-list-collapsed', !!settings.listCollapsed);
    if (settings.listW) m.style.setProperty('--dt-list-w', settings.listW + 'px'); else m.style.removeProperty('--dt-list-w');
    b.textContent = settings.listCollapsed ? '▶' : '◀';
    b.title = settings.listCollapsed ? '車両一覧を表示する（グラフを元の幅に戻す）' : '車両一覧をたたんでグラフを広げる';
  }
  function bindSplit() {
    var sp = $('dt-split'), m = root.querySelector('.dt-main'), drag = null, raf = 0;
    sp.addEventListener('pointerdown', function (e) {
      if (e.target.closest('.dt-split-btn')) return;
      var list = m.querySelector('.dt-list');
      drag = { x: e.clientX, w: settings.listCollapsed ? 0 : list.getBoundingClientRect().width, max: m.getBoundingClientRect().width - 14 - CHART_MIN };
      try { sp.setPointerCapture(e.pointerId); } catch (err) { /* ignore */ }
      sp.classList.add('drag'); root.classList.add('dt-dragging'); e.preventDefault();
    });
    sp.addEventListener('pointermove', function (e) {
      if (!drag) return;
      var w = Math.min(drag.max, drag.w + e.clientX - drag.x);
      if (w < LIST_MIN / 2) { settings.listCollapsed = true; }                       // 細くしすぎたら一覧をたたむ
      else { settings.listCollapsed = false; settings.listW = Math.max(LIST_MIN, Math.round(w)); }
      applySplit();
      if (!raf) raf = requestAnimationFrame(function () { raf = 0; if (data) renderDetail(); });   // グラフを新しい幅で描き直す
    });
    var end = function () {
      if (!drag) return; drag = null;
      sp.classList.remove('drag'); root.classList.remove('dt-dragging');
      saveSettings(); if (data) renderDetail();
    };
    sp.addEventListener('pointerup', end); sp.addEventListener('pointercancel', end);
    sp.addEventListener('dblclick', function (e) {   // ダブルクリックで標準の幅に戻す
      if (e.target.closest('.dt-split-btn')) return;
      settings.listW = 0; settings.listCollapsed = false; applySplit(); saveSettings(); if (data) renderDetail();
    });
    $('dt-split-btn').onclick = function () {
      settings.listCollapsed = !settings.listCollapsed; applySplit(); saveSettings(); if (data) renderDetail();
    };
    applySplit();
  }

  function bind() {
    bindSplit();
    $('dt-refresh').onclick = refresh;
    var ch = $('dt-chart');
    ch.addEventListener('pointerdown', onDown);    // ドラッグ開始（動かさなければタップ/クリックで値表示）
    ch.addEventListener('pointermove', onMove);
    ch.addEventListener('pointerup', onUp);
    ch.addEventListener('pointercancel', function () { drag = null; var s = ch.querySelector('.dt-sel'); if (s) s.style.display = 'none'; });
    ch.addEventListener('pointerleave', function () { if (!drag) hideHover(); });
    ch.addEventListener('dblclick', resetZoom);
    $('dt-zoom-reset').onclick = resetZoom;
    $('dt-group').onchange = function () { settings.groupId = this.value; saveSettings(); hideHover(); if (data) render(); };
    $('dt-vehicle').onchange = function () { if (!this.value) return; selectedId = this.value; hideHover(); if (data) render(); };
    $('dt-full').onclick = function () { setSize(sizeMode === 'full' ? 'normal' : 'full'); };
    $('dt-small').onclick = function () { setSize(sizeMode === 'small' ? 'normal' : 'small'); };
    ch.addEventListener('click', function (e) {
      var b = e.target.closest && e.target.closest('.dt-chart-tools button'); if (b) { e.stopPropagation(); setSize(b.dataset.size); }
    });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && sizeMode === 'full') setSize('normal'); });
    $('dt-save-png').onclick = function () { exportReport('png'); };
    $('dt-save-pdf').onclick = function () { exportReport('pdf'); };
    var rz = null;
    window.addEventListener('resize', function () { clearTimeout(rz); rz = setTimeout(function () { if (sizeMode === 'full') placeFull(); if (data) renderDetail(); }, 150); });
    $('dt-hours').onchange = function () { updatePeriodUi(); zoom = null; refresh(); };
    $('dt-date').onchange = $('dt-month').onchange = function () { if (!this.value) return; updatePeriodUi(); zoom = null; refresh(); };
    $('dt-prev').onclick = function () { stepPeriod(-1); };
    $('dt-next').onclick = function () { stepPeriod(1); };
    $('dt-month-report').onclick = exportPeriodReport;
    updatePeriodUi();
    $('dt-auto').onchange = schedule;
    $('dt-filter').oninput = function () { if (data) render(); };
    $('dt-csv').onclick = exportCsv;
    $('dt-ev-all').onclick = function () { evView = 'all'; if (data) renderEvents(); };
    $('dt-ev-on').onclick = function () { evView = 'on'; if (data) renderEvents(); };
    $('dt-ev-reach').onclick = function () { evView = 'reach'; if (data) renderEvents(); };
    $('dt-vehicles').onclick = function (e) {
      var tr = e.target.closest('tr[data-id]'); if (!tr) return;
      selectedId = tr.dataset.id; render();
    };
    $('dt-open-settings').onclick = openSettings;
    $('set-cancel').onclick = function () { $('dt-settings').hidden = true; };
    $('set-save').onclick = saveFromForm;
    $('set-diag-search').onclick = function () { tempPicker.search(); };
    $('set-door-search').onclick = function () { doorPicker.search(); };
    $('set-profile').onchange = function () {
      var p = PROFILES[this.value]; if (p) { $('set-min').value = p.min; $('set-max').value = p.max; }
    };
  }

  function start(a, isDemo) {
    api = a; demo = isDemo; root = $('didcomTemp');
    var badge = $('dt-source'); badge.textContent = (demo ? 'デモ' : 'ライブ') + ' v' + VERSION; badge.className = 'dt-badge' + (demo ? ' demo' : '');
    var ready = demo ? Promise.resolve() : new Promise(function (res) {
      api.getSession(function (s) { storageKey = 'didcomTemp:' + s.database; res(); });
    });
    return ready.then(function () { loadSettings(); bind(); });
  }

  return {
    initialize: function (a, state, callback) { start(a, false).then(function () { callback(); }, function () { callback(); }); },
    focus: function (a) { api = a; refresh(); schedule(); },
    blur: function () { clearInterval(timer); timer = null; },
    _standalone: function () { start(null, true).then(function () { refresh(); schedule(); }); }
  };
};

// MyGeotab外（ローカルでHTMLを開いた場合）はデモモードで起動。
// MyGeotab内では initialize が呼ばれるので、2秒待っても呼ばれなければデモとみなす。
(function () {
  var orig = geotab.addin.didcomTemp;
  geotab.addin.didcomTemp = function () {
    var inst = orig();
    var init = inst.initialize;
    inst.initialize = function () { window.__didcomTempInit = true; return init.apply(inst, arguments); };
    return inst;
  };
  window.addEventListener('load', function () {
    setTimeout(function () { if (!window.__didcomTempInit) orig()._standalone(); }, 2000);
  });
})();
