/* =========================================================================
 * Isolated PowerPoint presenter for the nOPV2 / bOPV dashboard.
 *
 * Only the five global presentation hooks are replaced (openPresenter,
 * closePresenter, nextPresenter, prevPresenter, togglePresenterFs).
 * Everything else in the dashboard is left untouched: no new backend calls,
 * no global helper overrides, no modifications to dashboard state.
 *
 * Source of truth for layout: public/ppt-presenter/deck.json (+ media/),
 * extracted at build time from Addis_Ababa_Polio_Campaign_Day1_final.pptx.
 * deck.json carries geometry, typography, styling and photos only — every
 * text, figure, chart, table cell and map is bound live from the dashboard's
 * existing M / CFG / S and its own aggregation helpers.
 * ========================================================================= */
(function () {
  'use strict';

  var BASE = (function () {
    var s = document.currentScript && document.currentScript.src;
    if (!s) s = new URL('ppt-presenter/ppt-presenter.js', document.baseURI).href;
    return new URL('.', s).href;
  })();

  var deck = null;
  var deckPromise = null;
  var mapSvgCache = null;
  var idx = 0;
  var isOpen = false;
  var chartInstances = [];
  var renderToken = 0;
  var liveRetryTimer = null;
  var nf = new Intl.NumberFormat('en-US');
  var PAL = ['#0E8C8C', '#F2A541', '#5B5F97', '#E4572E', '#3BA776', '#9FB8BF'];

  function fmt(n, d) {
    if (n == null || !isFinite(Number(n))) return '–';
    if (d != null) return Number(n).toFixed(d);
    return nf.format(Math.round(Number(n)));
  }
  function pct(x, d) {
    if (x == null || !isFinite(Number(x))) return '–';
    return (Number(x) * 100).toFixed(d == null ? 1 : d) + '%';
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function colorVal(v, fallback) {
    return typeof v === 'string' && /^#[0-9a-f]{3,8}$/i.test(v) ? v : (fallback || null);
  }
  /* PowerPoint 1pt = 4/3 CSS px at 96dpi on a 1280x720 slide. */
  function pxPt(pt, fallback) {
    return (pt != null && isFinite(Number(pt)) ? Number(pt) : (fallback || 11)) * 4 / 3;
  }
  /* Theme fonts come straight from deck.json (majorFont / minorFont). */
  function themeFontStack(font) {
    var tf = (deck && deck.themeFonts) || { major: 'Cambria', minor: 'Calibri' };
    if (font === '+mj-lt') return '"' + tf.major + '","Caladea",Georgia,serif';
    if (font === '+mn-lt' || !font) return '"' + tf.minor + '","Carlito","Segoe UI",Arial,sans-serif';
    if (/^[A-Za-z0-9 _\-]+$/.test(font)) return '"' + font + '",' + themeFontStack(null);
    return themeFontStack(null);
  }
  function safeCall(fn) {
    try { return typeof fn === 'function' ? fn.apply(null, Array.prototype.slice.call(arguments, 1)) : null; }
    catch (e) { return null; }
  }

  function loadDeck() {
    if (deck) return Promise.resolve(deck);
    if (!deckPromise) {
      deckPromise = fetch(new URL('deck.json', BASE).href)
        .then(function (r) { if (!r.ok) throw new Error('Deck JSON HTTP ' + r.status); return r.json(); })
        .then(function (d) { deck = d; return d; });
    }
    return deckPromise;
  }

  /* ------------------------- live context ------------------------- */
  function buildCtx() {
    if (typeof M === 'undefined' || !M || typeof CFG === 'undefined' || !CFG) return null;
    try {
      var units = scopeUnits();
      var recs = scopeRecs();
      var tgt = tgtOf(units);
      var cum = sumRecs(recs.filter(function (r) { return inDays(r.d); }));
      var cur = cum;
      var rows = unitRows();
      var dt = dayTotals(recs);
      var grps = groups(rows);
      var items = (typeof qualityItems === 'function') ? qualityItems() : [];
      var selDays = (typeof selectedDayIdxs === 'function') ? selectedDayIdxs() : [0];
      var campDays = M.days.filter(function (d) { return d && d.type === 'campaign'; }).length;
      var totalDays = Math.max(1, campDays || (M.last + 1) || 1);
      var lossN = (cum.brk || 0) + (cum.retB || 0) + (cum.lost || 0);
      var lossB = (cum.bbrk || 0) + (cum.bretB || 0) + (cum.blost || 0);
      var scopedZone = (typeof S !== 'undefined' && S.zone !== 'all');
      var groupOf = function (r) { return scopedZone ? (r.u.woreda || 'Unknown') : (r.u.zone || 'Unknown'); };
      var zoneTot = grps && grps.length ? grps : rollup(rows, groupOf);
      var zoneMap = {};
      zoneTot.forEach(function (g) { zoneMap[g.key] = g; });
      var zoneTeams = {};
      zoneTot.forEach(function (g) {
        var tr = 0, tp = 0;
        g.rows.forEach(function (r) {
          tr += Number(r.day && r.day.teamsRep) || 0;
          tp += Number(r.day && r.day.teams) || Number(r.u && r.u.teams) || 0;
        });
        zoneTeams[g.key] = { rep: tr, plan: tp };
      });
      var shortZone = function (z) {
        return String(z || '').replace('Kolfe Keranyo', 'Kolfe K.')
          .replace('Nifas Silk Lafto', 'N.S. Lafto');
      };
      var wNum = function (w) {
        var m = String(w || '').match(/(?:woreda|wereda|wor)[\s_\-\.]*0*(\d+)/i) || String(w || '').match(/\b0*(\d+)\b/);
        return m ? 'W' + String(parseInt(m[1], 10)) : String(w || '');
      };
      var rowLabel = function (r) {
        return scopedZone ? (r.u.woreda || wNum(r.u.woreda)) : (shortZone(r.u.zone) + ' ' + wNum(r.u.woreda));
      };
      var zoneWoreda = function (r) {
        return scopedZone ? (r.u.woreda || wNum(r.u.woreda)) : ((r.u.zone || '') + ' ' + wNum(r.u.woreda));
      };
      var groupLabel = scopedZone ? 'woredas' : 'sub-cities';
      var groupLabelOne = scopedZone ? 'Woreda' : 'Sub-city';
      var unvax = unvaccinatedFromRemarks(groupOf);
      var aefiLocs = aefiFromRemarks();
      return {
        units: units, recs: recs, tgt: tgt, cum: cum, cur: cur, rows: rows, dt: dt,
        groups: zoneTot, zoneTot: zoneTot, zoneMap: zoneMap, zoneTeams: zoneTeams,
        groupLabel: groupLabel, groupLabelOne: groupLabelOne, scopedZone: scopedZone,
        items: items, selDays: selDays, totalDays: totalDays,
        daysLeft: Math.max(1, totalDays - selDays.length),
        lossN: lossN, lossB: lossB,
        shortZone: shortZone, wNum: wNum, rowLabel: rowLabel, zoneWoreda: zoneWoreda,
        unvax: unvax, aefiLocs: aefiLocs,
        w: wastage(cum), bw: bWastage(cum)
      };
    } catch (e) {
      return null;
    }
  }

  /* Remarks are already loaded by the dashboard; extract only figures that
   * are not present as numeric columns in M. */
  function unvaccinatedFromRemarks(keyFn) {
    var total = 0, byZone = {}, all = [];
    var remarks = (M && M.remarks) || [];
    var inScope = new Set(scopeUnits().map(function (u) { return u.sn; }));
    remarks.forEach(function (rm) {
      if (!Array.isArray(rm) || rm.length < 3 || !inScope.has(rm[1])) return;
      if (typeof inDays === 'function' && !inDays(rm[0])) return;
      if (M && M.days && !M.days[rm[0]]) return;
      var txt = String(rm[2] || '');
      if (!/un\s*-?\s*vaccinat|not\s+vaccinat|missed/i.test(txt)) return;
      var cleaned = txt.replace(/,/g, '');
      var m = cleaned.match(/(\d+(?:\.\d+)?)/);
      if (!m) return;
      var n = Math.round(parseFloat(m[1]));
      if (!isFinite(n) || n < 0 || n > 100000) return;
      var u = M.bySnU && M.bySnU[rm[1]];
      if (!u) return;
      var z = keyFn ? keyFn({ u: u }) : (u.zone || '');
      total += n;
      if (z) byZone[z] = (byZone[z] || 0) + n;
      all.push({ zone: z, woreda: u.woreda, n: n, text: txt });
    });
    return all.length ? { total: total, byZone: byZone, all: all } : { total: 0, byZone: byZone, all: all };
  }

  function aefiFromRemarks() {
    var severe = [], mild = [], feedback = [];
    var remarks = (M && M.remarks) || [];
    var inScope = new Set(scopeUnits().map(function (u) { return u.sn; }));
    remarks.forEach(function (rm) {
      if (!Array.isArray(rm) || rm.length < 3 || !inScope.has(rm[1])) return;
      if (!inDays(rm[0])) return;
      var txt = String(rm[2] || '');
      var u = M.bySnU && M.bySnU[rm[1]];
      var loc = (u && u.zone ? u.zone + ' ' : '') + (u && u.woreda ? u.woreda : '');
      if (/AEFI/i.test(txt)) {
        if (/severe/i.test(txt)) severe.push({ loc: loc || txt, text: txt });
        else if (/mild/i.test(txt)) mild.push({ loc: loc || txt, text: txt });
      } else if (/refus|did not open|concern|caregiver/i.test(txt) && txt.trim()) {
        feedback.push({ loc: loc, text: txt.trim() });
      }
    });
    return { severe: severe, mild: mild, feedback: feedback };
  }

  /* ------------------------- data bindings ------------------------- */
  /* Every value below is derived from the dashboard's already-loaded M / CFG / S
   * and its own helpers. deck.json supplies layout, typography, styling and
   * photos only — it carries no text, figures, categories or table cells. */
  function buildBindings(C) {
    var B = { text: {}, chart: {}, table: {}, map: {} };
    var T = function (slide, id, v) { if (v != null) B.text[slide + ':' + id] = v; };
    var CH = function (slide, id, v) { if (v) B.chart[slide + ':' + id] = v; };
    if (!C) return B;
    var cum = C.cum, cur = C.cur, tgt = C.tgt, rows = C.rows;
    var dayLabel = (typeof dayRangeText === 'function') ? safeCall(dayRangeText, false) : '';
    var scope = (typeof scopeName === 'function') ? safeCall(scopeName) : '';
    var subCount = C.zoneTot.length;
    var rowCount = rows.length;
    var isAll = (typeof S !== 'undefined' && S.zone === 'all' && S.woreda === 'all');
    var limitPct = fmt((CFG.maxWastage || 0) * 100, 0) + '%';
    var overPct = fmt((CFG.overCoverage || 0) * 100, 0) + '%';
    var evenPace = fmt(100 / C.totalDays, 0) + '%';
    var liveEl = function (sel) {
      var n = document.querySelector(sel);
      return n ? String(n.textContent || '').replace(/\s+/g, ' ').trim() : '';
    };
    var liveOrg = liveEl('.org .en') || liveEl('#title');
    var liveMotto = liveEl('.org .motto');

    /* Slide 1 — cover */
    var firstDay = M.days[(C.selDays && C.selDays[0]) || 0];
    var dateStr = '';
    if (firstDay && firstDay.date) {
      try {
        var dtObj = new Date(String(firstDay.date) + 'T00:00:00');
        if (!isNaN(dtObj.getTime())) dateStr = dtObj.toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' });
      } catch (e) {}
    }
    var rawTitle = liveEl('#title') || 'Campaign presentation';
    var orgWords = liveEl('.org .en').split(/\s+/).filter(Boolean).length;
    var titleWords = rawTitle.split(/\s+/).filter(Boolean);
    var shortTitle = (orgWords > 0 && titleWords.length > orgWords + 1)
      ? titleWords.slice(orgWords).join(' ') : rawTitle;
    T(1, 2, [shortTitle]);
    T(1, 3, [dayLabel.toUpperCase().replace(/^DAY /, 'Day ') + (dateStr ? '  •  ' + dateStr : '') +
      (isAll ? '' : '  •  ' + scope), liveOrg]);
    T(1, 7, [liveMotto || liveOrg]);
    T(1, 8, [(firstDay && firstDay.label ? firstDay.label : dayLabel) + ' launch']);
    T('chrome', 'footer', [dayLabel + (dateStr ? ', ' + dateStr : '') + (isAll ? '' : '  •  ' + scope)]);

    /* Slide 2 — executive summary */
    var teamPlan = C.units.reduce(function (s, u) { return s + (Number(u.teams) || 0); }, 0) ||
      rows.reduce(function (s, r) { return s + (Number(r.day && r.day.teams) || 0); }, 0);
    T(2, 2, ['Executive Summary']);
    T(2, 3, [dayLabel + (dateStr ? ', ' + dateStr : '')]);
    T(2, 28, [liveMotto || liveOrg]);
    T(2, 31, [dayLabel + ': ' + fmt(cum.tot) + ' children vaccinated across ' + subCount +
      ' ' + (C.scopedZone ? C.groupLabel + ' in ' + scope : 'sub-cities (' + rowCount + ' woreda reporting rows)') + '.']);
    T(2, 34, ['For this campaign, which plans to reach ' + fmt(tgt) +
      ' children, health professionals organised into ' + fmt(teamPlan) + ' teams have been deployed. ']);

    /* Slide 3 — at a glance */
    T(3, 2, [dayLabel + ' at a glance']);
    T(3, 3, ['Children aged 0–11 and 12–59 months, ' + subCount + ' ' + C.groupLabel +
      (C.scopedZone ? ' in ' + scope : ', ' + rowCount + ' woreda reporting rows')]);
    T(3, 7, fmt(cum.tot));
    T(3, 8, ['children vaccinated']);
    T(3, 12, pct(cov(cum.tot, cur.dtgt)));
    T(3, 13, ['of the daily target (' + fmt(cur.dtgt) + ')']);
    T(3, 17, pct(cov(cum.tot, tgt)));
    T(3, 18, ['of the ' + (C.totalDays > 1 ? C.totalDays + '-day' : 'campaign') + ' target (' + fmt(tgt) + ')']);
    T(3, 22, fmt(cur.teamsRep) + ' / ' + fmt(cur.teams));
    T(3, 23, ['vaccination teams reported']);
    T(3, 27, fmt(cum.hh || 0));
    T(3, 28, ['households visited by mobilizers']);
    var aefiTot = (cum.aefiMild || 0) + (cum.aefiSev || 0);
    var afpTot = (cum.afpSig || 0) + (cum.afpAlt || 0);
    T(3, 32, fmt(aefiTot) + ' AEFI');
    T(3, 33, [fmt(cum.aefiMild || 0) + ' mild, ' + fmt(cum.aefiSev || 0) + ' severe; ' +
      (afpTot ? fmt(afpTot) + ' AFP alerts' : 'no AFP alerts')]);
    var abovePace = C.zoneTot.filter(function (g) { return g.cov != null && g.cov >= 1 / C.totalDays; }).length;
    var highDaily = rows.filter(function (r) { return r.dcov != null && r.dcov >= CFG.overCoverage; }).length;
    T(3, 35, [abovePace + ' of ' + subCount + ' ' + C.groupLabel + ' passed ' + evenPace + ' of the ' + C.totalDays +
      '-day target. ' + highDaily + ' of ' + rowCount + ' woredas reported ' + overPct +
      ' or more of their daily target; high daily percentages need a target and data check.']);

    /* Slide 4 — progress */
    var remain = Math.max(0, tgt - cum.tot);
    T(4, 2, ['Progress toward the campaign target']);
    T(4, 3, [dayLabel + ' reached ' + pct(cov(cum.tot, tgt)) + ' of the ' + C.totalDays +
      '-day target, ' + (cov(cum.tot, cur.dtgt) >= 1 ? 'ahead of' : 'compared with') + ' an even ' +
      evenPace + ' per day']);
    T(4, 5, pct(cov(cum.tot, tgt)));
    T(4, 6, ['of ' + C.totalDays + '-day target']);
    T(4, 9, fmt(remain) + ' children remain: about ' + fmt(remain / C.daysLeft) +
      ' per day over the remaining ' + C.daysLeft + ' day(s)');
    CH(4, 4, { cats: ['Vaccinated', 'Remaining'], series: [{ vals: [cum.tot, remain] }] });
    CH(4, 7, { cats: ['Daily target', 'Vaccinated ' + dayLabel, 'Remaining (' + C.totalDays + '-day)'],
      series: [{ vals: [cur.dtgt, cum.tot, remain] }] });

    /* Slide 5 — coverage by selected group */
    T(5, 2, ['Coverage by ' + (C.scopedZone ? 'woreda' : 'sub-city')]);
    var scSorted = C.zoneTot.slice().sort(function (a, b) { return (b.cov == null ? -1 : b.cov) - (a.cov == null ? -1 : a.cov); });
    if (scSorted.length) {
      var firstG = scSorted[0], lastG = scSorted[scSorted.length - 1];
      T(5, 3, [firstG.key + ' leads at ' + pct(firstG.cov) + '; ' + lastG.key + ' is lowest at ' + pct(lastG.cov)]);
      CH(5, 4, {
        cats: scSorted.map(function (g) { return g.key; }),
        series: [
          {
            name: 'Coverage of ' + C.totalDays + '-day target (%)',
            vals: scSorted.map(function (g) { return g.cov == null ? 0 : g.cov * 100; }),
            labels: scSorted.map(function (g) { return fmt(g.a.tot) + '\n(' + pct(g.cov) + ')'; })
          },
          { name: 'Even daily pace (' + evenPace + ')', vals: scSorted.map(function () { return 100 / C.totalDays; }) }
        ]
      });
    }

    /* Slide 6 — group performance table */
    T(6, 2, [C.groupLabelOne + ' performance table']);
    T(6, 3, [dayLabel + ' results against daily and ' + C.totalDays + '-day targets']);
    var tblSorted = C.zoneTot.slice().sort(function (a, b) { return (b.cov == null ? -1 : b.cov) - (a.cov == null ? -1 : a.cov); });
    var tblRows = [[C.groupLabelOne, fmt(tgt) + ' (' + C.totalDays + '-day)', 'Daily target', 'Vaccinated', '% of daily', '% of ' + C.totalDays + '-day', 'Teams reported']];
    tblSorted.forEach(function (g) {
      var tm = C.zoneTeams[g.key] || { rep: 0, plan: 0 };
      tblRows.push([g.key, fmt(g.tgt), fmt(g.dtgt), fmt(g.a.tot), pct(g.dcov), pct(g.cov), fmt(tm.rep) + ' / ' + fmt(tm.plan)]);
    });
    tblRows.push(['Grand total', fmt(tgt), fmt(cur.dtgt), fmt(cum.tot), pct(cov(cum.tot, cur.dtgt)), pct(cov(cum.tot, tgt)), fmt(cur.teamsRep) + ' / ' + fmt(cur.teams)]);
    B.table['6:6'] = tblRows;

    /* Slide 7 — woreda spread */
    T(7, 2, ['Woreda spread against the daily target']);
    var bands = [0, 0, 0, 0], geThreshold = 0, below100 = 0;
    rows.forEach(function (r) {
      var d = r.dcov;
      if (d == null) return;
      if (d < 1) { bands[0]++; below100++; }
      else if (d < CFG.overCoverage) bands[1]++;
      else if (d < CFG.overCoverage * 4 / 3) { bands[2]++; geThreshold++; }
      else { bands[3]++; geThreshold++; }
    });
    CH(7, 5, { cats: ['<100%', '100–' + overPct, overPct + '–' + fmt(CFG.overCoverage * 400 / 3, 0) + '%', fmt(CFG.overCoverage * 400 / 3, 0) + '%+'], series: [{ vals: bands }] });
    var byDcov = rows.filter(function (r) { return r.dcov != null; }).sort(function (a, b) { return b.dcov - a.dcov; });
    var top8 = byDcov.slice(0, 8), low8 = byDcov.slice(-8).reverse();
    CH(7, 7, { cats: top8.map(C.rowLabel), series: [{ vals: top8.map(function (r) { return r.dcov * 100; }) }] });
    CH(7, 9, { cats: low8.map(C.rowLabel), series: [{ vals: low8.map(function (r) { return r.dcov * 100; }) }] });
    T(7, 3, [(below100 ? fmt(below100) + ' woredas below' : 'All woredas met') + ' the daily target; ' +
      fmt(geThreshold) + ' of ' + rowCount + ' reported ' + overPct + ' or more']);
    T(7, 4, ['Number of woredas']);
    T(7, 6, [fmt(top8.length) + ' highest (% of daily)']);
    T(7, 8, [fmt(low8.length) + ' lowest (% of daily)']);

    /* Slide 8 — who was vaccinated */
    T(8, 2, ['Who was vaccinated']);
    T(8, 3, ['Age group and sex of the ' + fmt(cum.tot) + ' children']);
    T(8, 5, ['By age group']);
    T(8, 14, ['By sex']);
    var a011 = cum.v011 || 0, n011 = cum.n011 || 0, a1259 = cum.v1259 || 0, n1259 = cum.n1259 || 0;
    var age0 = a011 + n011, age1 = a1259 + n1259, ageDen = age0 + age1 || 1;
    var f = cum.female || 0, m = cum.male || 0, sexDen = f + m || 1;
    CH(8, 6, { cats: ['0–11 months', '12–59 months'], series: [{ vals: [age0, age1] }] });
    CH(8, 15, { cats: ['Female', 'Male'], series: [{ vals: [f, m] }] });
    T(8, 8, pct(age0 / ageDen));
    T(8, 9, ['0–11 months: ' + fmt(age0)]);
    T(8, 11, pct(age1 / ageDen));
    T(8, 12, ['12–59 months: ' + fmt(age1)]);
    T(8, 17, pct(f / sexDen));
    T(8, 18, ['Female: ' + fmt(f)]);
    T(8, 20, pct(m / sexDen));
    T(8, 21, ['Male: ' + fmt(m)]);
    T(8, 23, [fmt(n011 + n1259) + ' children recorded as not vaccinated before (' +
      fmt(n011) + ' aged 0–11 months, ' + fmt(n1259) + ' aged 12–59 months)']);

    /* Slide 9 — where children were vaccinated */
    T(9, 2, ['Where children were vaccinated']);
    T(9, 4, ['Share of children by place']);
    T(9, 6, ['Mix by ' + C.groupLabel]);
    var places = [['School', cum.pSchool || 0], ['House', cum.pHouse || 0], ['Other place', cum.pOther || 0],
      ['Street', cum.pStreet || 0], ['Market', cum.pMarket || 0]].sort(function (a, b) { return b[1] - a[1]; });
    var placeDen = places.reduce(function (s, p) { return s + p[1]; }, 0) || 1;
    CH(9, 5, { cats: places.map(function (p) { return p[0]; }),
      series: [{ vals: places.map(function (p) { return p[1] / placeDen * 100; }) }] });
    var placeZones = C.zoneTot.slice().sort(function (a, b) { return b.a.tot - a.a.tot; });
    var mixSchool = [], mixHouse = [], mixOther = [];
    placeZones.forEach(function (g) {
      var a = g.a, d = (a.pSchool || 0) + (a.pHouse || 0) + (a.pStreet || 0) + (a.pMarket || 0) + (a.pOther || 0) || 1;
      mixSchool.push((a.pSchool || 0) / d * 100);
      mixHouse.push((a.pHouse || 0) / d * 100);
      mixOther.push(((a.pStreet || 0) + (a.pMarket || 0) + (a.pOther || 0)) / d * 100);
    });
    CH(9, 7, { cats: placeZones.map(function (g) { return g.key; }),
      series: [
        { name: 'School', vals: mixSchool },
        { name: 'House', vals: mixHouse },
        { name: 'Street / market / other', vals: mixOther }
      ] });
    var schoolHouse = (cum.pSchool || 0) + (cum.pHouse || 0);
    T(9, 3, ['Schools and homes together account for ' + pct(schoolHouse / placeDen) + ' of all doses']);

    /* Slide 10 — live choropleth map */
    T(10, 2, ['Children vaccinated by woreda']);
    T(10, 3, [dayLabel + ' total: ' + fmt(cum.tot) + ' children across ' + subCount + ' ' + C.groupLabel +
      (isAll ? '' : ' in ' + scope)]);

    /* Slide 11 — vial accountability */
    T(11, 2, ['Vaccine vial accountability']);
    T(11, 3, [(C.w <= CFG.maxWastage && C.bw <= CFG.maxWastage
      ? 'Every vial received is accounted for; wastage is low ' + (isAll ? 'citywide' : 'in ' + scope) + ' (nOPV2 ' + pct(C.w) + ', bOPV ' + pct(C.bw) + ')'
      : 'Review vial wastage: nOPV2 ' + pct(C.w) + ', bOPV ' + pct(C.bw) + ' against the ' + limitPct + ' limit')]);
    var vialLabels = ['Used', 'Partially used', 'Returned good', 'Broken'];
    T(11, 5, ['nOPV2']);
    T(11, 6, [fmt(cum.rec) + ' vials received']);
    T(11, 10, fmt(cum.used));
    T(11, 13, fmt(cum.part));
    T(11, 16, fmt(cum.retG));
    T(11, 19, fmt(cum.brk));
    T(11, 20, pct(C.w));
    T(11, 9, [vialLabels[0]]); T(11, 12, [vialLabels[1]]); T(11, 15, [vialLabels[2]]); T(11, 18, [vialLabels[3]]);
    T(11, 21, ['dose wastage: share of doses from unreturned vials that did not reach a child (' + fmt(CFG.dosesPerVial) + ' doses per vial)']);
    CH(11, 7, { cats: vialLabels, series: [{ vals: [cum.used, cum.part, cum.retG, cum.brk] }] });
    T(11, 23, ['bOPV']);
    T(11, 24, [fmt(cum.brec || 0) + ' vials received']);
    T(11, 28, fmt(cum.bused || 0));
    T(11, 31, fmt(cum.bpart || 0));
    T(11, 34, fmt(cum.bretG || 0));
    T(11, 37, fmt(cum.bbrk || 0));
    T(11, 38, pct(C.bw));
    T(11, 27, [vialLabels[0]]); T(11, 30, [vialLabels[1]]); T(11, 33, [vialLabels[2]]); T(11, 36, [vialLabels[3]]);
    T(11, 39, ['dose wastage: share of doses from unreturned vials that did not reach a child (' + fmt(CFG.bopvDosesPerVial || 20) + ' doses per vial)']);
    CH(11, 25, { cats: vialLabels, series: [{ vals: [cum.bused || 0, cum.bpart || 0, cum.bretG || 0, cum.bbrk || 0] }] });

    /* Slide 12 — wastage by selected group */
    T(12, 2, ['Wastage rate by ' + (C.scopedZone ? 'woreda' : 'sub-city')]);
    T(12, 5, ['Woredas above the ' + limitPct + ' limit']);
    var wz = C.zoneTot.slice().filter(function (g) { return g.w != null || g.bw != null; })
      .sort(function (a, b) { return (b.w == null ? -1 : b.w) - (a.w == null ? -1 : a.w); });
    if (wz.length) {
      CH(12, 4, {
        cats: wz.map(function (g) { return g.key; }),
        series: [
          { name: 'nOPV2', vals: wz.map(function (g) { return g.w == null ? 0 : Math.max(0, g.w * 100); }) },
          { name: 'bOPV', vals: wz.map(function (g) { return g.bw == null ? 0 : Math.max(0, g.bw * 100); }) }
        ]
      });
      var topW = wz[0];
      T(12, 3, [topW.key + ' is highest for nOPV2 at ' + pct(topW.w) +
        '; all ' + C.groupLabel + ' are ' + (wz.some(function (g) { return g.w > CFG.maxWastage || g.bw > CFG.maxWastage; })
          ? 'not all under the ' + limitPct + ' limit'
          : 'under the ' + limitPct + ' limit')]);
    }
    var highW = rows.filter(function (r) {
      return (r.w != null && r.w > CFG.maxWastage) || (r.bw != null && r.bw > CFG.maxWastage);
    }).sort(function (a, b) { return Math.max(b.w || 0, b.bw || 0) - Math.max(a.w || 0, a.bw || 0); }).slice(0, 5);
    var cardIds = [7, 9, 11, 13, 15];
    if (highW.length) {
      cardIds.forEach(function (cid, i) {
        var r = highW[i];
        if (!r) { T(12, cid, ['']); return; }
        var parts = [];
        if (r.w != null && r.w > CFG.maxWastage) parts.push('nOPV2 ' + pct(r.w));
        if (r.bw != null && r.bw > CFG.maxWastage) parts.push('bOPV ' + pct(r.bw));
        T(12, cid, [C.zoneWoreda(r), parts.join(', ')]);
      });
    } else {
      T(12, cardIds[0], ['No woredas above the ' + limitPct + ' limit']);
      cardIds.slice(1).forEach(function (cid) { T(12, cid, ['']); });
    }

    /* Slide 13 — team reporting */
    T(13, 2, ['Vaccination team reporting']);
    var repRate = cur.teams > 0 ? cur.teamsRep / cur.teams : null;
    var zdRep = cum.zdTeams > 0 ? cum.zdTeamsRep / cum.zdTeams : null;
    var perTeam = cur.teamsRep > 0 ? cum.tot / cur.teamsRep : null;
    T(13, 7, pct(repRate));
    T(13, 8, [fmt(cur.teamsRep) + ' of ' + fmt(cur.teams) + ' teams reported']);
    T(13, 12, pct(zdRep));
    T(13, 13, [fmt(cum.zdTeamsRep) + ' of ' + fmt(cum.zdTeams) + ' zero-dose teams reported']);
    T(13, 17, fmt(perTeam));
    T(13, 18, ['children per reporting team']);
    var cpt = C.zoneTot.map(function (g) {
      var tm = C.zoneTeams[g.key] || { rep: 0, plan: 0 };
      return { key: g.key, v: tm.rep > 0 ? g.a.tot / tm.rep : 0 };
    }).sort(function (a, b) { return b.v - a.v; });
    if (cpt.length) {
      CH(13, 20, { cats: cpt.map(function (x) { return x.key; }), series: [{ vals: cpt.map(function (x) { return x.v; }) }] });
      T(13, 19, ['Children vaccinated per reporting team']);
    }
    var gaps = Object.keys(C.zoneTeams).map(function (k) {
      return { key: k, n: Math.max(0, C.zoneTeams[k].plan - C.zoneTeams[k].rep) };
    }).filter(function (x) { return x.n > 0; }).sort(function (a, b) { return b.n - a.n; });
    var gapSum = gaps.reduce(function (s, x) { return s + x.n; }, 0);
    T(13, 3, [gapSum ? fmt(gapSum) + ' ' + (gapSum === 1 ? 'team has' : 'teams have') + ' not reported' +
      (gaps.length ? ': ' + gaps.slice(0, 3).map(function (x) { return fmt(x.n) + ' in ' + x.key; }).join(', ') +
        (gaps.length > 3 ? ' and ' + (gaps.length - 3) + ' more' : '') : '') + '.'
      : 'All reporting teams submitted their daily tally.']);

    /* Slide 14 — social mobilization */
    T(14, 2, ['Social mobilization reach']);
    T(14, 3, ['Household visits, one-to-one education and community meetings']);
    T(14, 7, fmt(cum.hh || 0));
    T(14, 8, ['households visited']);
    T(14, 12, fmt(cum.homeEdu || 0));
    T(14, 13, ['caregivers reached at home']);
    T(14, 17, fmt(cum.groupDisc || 0));
    T(14, 18, ['caregivers in group discussions']);
    var sm = C.zoneTot.slice().sort(function (a, b) { return (b.a.hh || 0) - (a.a.hh || 0); });
    if (sm.length) {
      CH(14, 19, {
        cats: sm.map(function (g) { return g.key; }),
        series: [
          { name: 'Households visited', vals: sm.map(function (g) { return g.a.hh || 0; }) },
          { name: 'Home education', vals: sm.map(function (g) { return g.a.homeEdu || 0; }) },
          { name: 'Group discussion', vals: sm.map(function (g) { return g.a.groupDisc || 0; }) }
        ]
      });
    }

    /* Slide 15 — missed / zero-dose / under-vaccinated */
    T(15, 2, ['Missed, zero-dose and under-vaccinated children']);
    T(15, 3, [fmt(cum.zdV || 0) + ' of ' + fmt(cum.zdId || 0) +
      ' identified zero-dose children and ' + fmt(cum.uvV || 0) + ' of ' + fmt(cum.uvId || 0) +
      ' under-vaccinated children were vaccinated']);
    T(15, 7, fmt(cum.zdV || 0) + ' of ' + fmt(cum.zdId || 0));
    T(15, 8, ['zero-dose children vaccinated']);
    T(15, 12, fmt(cum.uvV || 0) + ' of ' + fmt(cum.uvId || 0));
    T(15, 13, ['under-vaccinated children vaccinated']);
    T(15, 19, ['Children unvaccinated at visit, by ' + C.groupLabel]);
    var unvaxByZone = {};
    C.zoneTot.forEach(function (g) {
      var a = g.a || g || {};
      unvaxByZone[g.key] = Math.max(0, (Number(a.zdId) || 0) - (Number(a.zdV) || 0))
        + Math.max(0, (Number(a.uvId) || 0) - (Number(a.uvV) || 0));
    });
    var unvaxTot = Object.keys(unvaxByZone).reduce(function (s, k) { return s + (unvaxByZone[k] || 0); }, 0);
    T(15, 17, fmt(unvaxTot));
    T(15, 18, [fmt(unvaxTot) + ' unvaccinated at visit']);
    var uz = C.zoneTot.slice().sort(function (a, b) {
      return (unvaxByZone[b.key] || 0) - (unvaxByZone[a.key] || 0);
    });
    CH(15, 20, { cats: uz.map(function (g) { return g.key; }),
      series: [{ vals: uz.map(function (g) { return unvaxByZone[g.key] || 0; }) }] });

    /* Slide 16 — safety surveillance */
    T(16, 2, ['Safety surveillance and community feedback']);
    T(16, 3, [fmt(cum.aefiSev || 0) + ' severe AEFI ' + (cum.aefiSev ? 'needs confirmed follow-up' : 'reported')]);
    T(16, 5, fmt(cum.afpSig || 0));
    T(16, 6, ['AFP signals']);
    T(16, 8, fmt(cum.afpAlt || 0));
    T(16, 9, ['AFP alerts']);
    T(16, 11, fmt(cum.aefiMild || 0));
    T(16, 12, ['mild AEFI']);
    T(16, 14, fmt(cum.aefiSev || 0));
    T(16, 15, ['severe AEFI']);
    T(16, 19, ['Where AEFI were reported']);
    T(16, 24, ['What the community said']);
    if (C.aefiLocs && (C.aefiLocs.severe.length || C.aefiLocs.mild.length)) {
      var lines = [];
      if (C.aefiLocs.severe.length) lines.push('Severe: ' + C.aefiLocs.severe.map(function (x) { return x.loc; }).join(', '));
      if (C.aefiLocs.mild.length) lines.push('Mild: ' + C.aefiLocs.mild.map(function (x) { return x.loc; }).join(', '));
      T(16, 20, lines);
    } else {
      T(16, 20, ['No AEFI locations recorded in the loaded remarks.']);
    }
    if (C.aefiLocs && C.aefiLocs.feedback.length) {
      T(16, 25, C.aefiLocs.feedback.slice(0, 3).map(function (x) {
        return (x.loc ? x.loc + ': ' : '') + x.text;
      }));
    } else {
      T(16, 25, ['No written community feedback recorded in the loaded remarks.']);
    }

    /* Slide 17 — data quality */
    T(17, 2, ['Data quality issues to resolve']);
    T(17, 3, ['Please verify these before the figures are reported as final']);
    T(17, 7, ['Coverage above ' + overPct]);
    var overThreshold = rows.filter(function (r) { return r.dcov != null && r.dcov > CFG.overCoverage; }).length;
    T(17, 8, [fmt(overThreshold) + ' of ' + rowCount + ' woredas. Review daily targets (' + C.totalDays +
      '-day target ÷ ' + C.totalDays + ') and tallies.']);
    T(17, 12, ['Negative wastage']);
    var negN = rows.filter(function (r) { return r.w != null && r.w < 0; }).length;
    var negB = rows.filter(function (r) { return r.bw != null && r.bw < 0; }).length;
    T(17, 13, [fmt(negN) + ' woreda' + (negN === 1 ? '' : 's') + ' for nOPV2 and ' + fmt(negB) +
      ' for bOPV: more children than doses opened.']);
    T(17, 17, ['Target total mismatch']);
    var rowTgtSum = C.units.reduce(function (s, u) { return s + (Number(u.tgt) || 0); }, 0);
    T(17, 18, ['Grand total shows ' + fmt(tgt) + '; woreda rows add up to ' + fmt(rowTgtSum) +
      ' (' + fmt(Math.abs(tgt - rowTgtSum)) + ' apart).']);
    T(17, 22, ['Zero-dose definitions']);
    T(17, 23, [fmt(n011 + n1259) + ' "not vaccinated before" but only ' + fmt(cum.zdId || 0) +
      ' zero-dose children identified.']);
    T(17, 27, ['Cumulative sheet formula']);
    if (cum.zdTeams > 0 && cum.zdTeamsRep / cum.zdTeams > 5) {
      T(17, 28, ['Zero-dose teams reported total is divided by 6, showing ' +
        (cum.zdTeamsRep / 6).toFixed(1) + ' instead of ' + fmt(cum.zdTeamsRep) + '.']);
    } else {
      T(17, 28, ['Zero-dose teams reported totals are consistent across the loaded sheets.']);
    }
    T(17, 32, ['Free-text feedback']);
    T(17, 33, ['Free-text remarks cannot be interpreted as numeric figures.']);

    /* Slide 18 — recommended actions */
    T(18, 2, ['Recommended actions for Days 2–' + C.totalDays]);
    T(18, 3, ['Proposed for discussion']);
    T(18, 5, ['1']); T(18, 6, ['Confirm follow-up of the severe AEFI']);
    T(18, 9, ['2']); T(18, 10, ['Close reporting gaps']);
    T(18, 13, ['3']); T(18, 14, ['Verify targets and tallies']);
    T(18, 17, ['4']); T(18, 18, ['Reach missed children']);
    T(18, 21, ['5']); T(18, 22, ['Supervise high-wastage woredas']);
    if (C.aefiLocs && C.aefiLocs.severe.length) {
      T(18, 7, [C.aefiLocs.severe[0].loc + ': investigation, case status and reporting.']);
    } else {
      T(18, 7, ['No severe AEFI reported in the loaded remarks.']);
    }
    T(18, 11, [gapSum ? 'Collect the outstanding reports: ' +
      gaps.slice(0, 3).map(function (x) { return fmt(x.n) + ' in ' + x.key; }).join(', ') +
      (gaps.length > 3 ? ' and ' + (gaps.length - 3) + ' more area(s)' : '') + '.'
      : 'All vaccination teams have reported.']);
    var overHi = rows.filter(function (r) {
      return r.dtgt > 0 && r.tot != null && r.tot > 1.5 * r.dtgt;
    }).length;
    T(18, 15, ['Start with the ' + fmt(overHi) + ' woredas above ' + fmt(150, 0) +
      '% of their daily target and those with negative wastage.']);
    T(18, 19, [unvaxTot != null ? 'Revisit the ' + fmt(unvaxTot) + ' unvaccinated children and follow up refusals.'
      : 'Revisit children unvaccinated at visit and follow up refusals.']);
    var topWaste = rows.filter(function (r) {
      return (r.w != null && r.w > CFG.maxWastage) || (r.bw != null && r.bw > CFG.maxWastage);
    }).sort(function (a, b) { return Math.max(b.w || 0, b.bw || 0) - Math.max(a.w || 0, a.bw || 0); }).slice(0, 5);
    T(18, 23, [topWaste.length ? topWaste.map(function (r) { return C.zoneWoreda(r); }).join(', ') + '.'
      : 'No woredas above the ' + limitPct + ' wastage limit.']);

    /* Slide 19 — closing */
    T(19, 2, ['Thank you']);
    T(19, 3, ['Questions and discussion']);

    return B;
  }

  /* ------------------------- element renderers ------------------------- */
  function place(el) {
    var b = el.box || { x: 0, y: 0, w: 0, h: 0 };
    var d = document.createElement('div');
    d.className = 'ppt-el ppt-' + el.kind;
    d.style.left = b.x + 'px';
    d.style.top = b.y + 'px';
    d.style.width = b.w + 'px';
    d.style.height = b.h + 'px';
    if (b.rot) d.style.transform = 'rotate(' + b.rot + 'deg)';
    d.setAttribute('data-id', el.id || '');
    return d;
  }

  function applyShapeStyle(node, el) {
    var fill = colorVal(el.fill);
    if (fill) node.style.background = fill;
    var ln = el.line;
    if (ln && !ln.none && colorVal(ln.color)) {
      node.style.border = pxPt(ln.width, 1).toFixed(2) + 'px solid ' + ln.color;
    }
    var prst = el.prst || 'rect';
    if (prst === 'ellipse') node.style.borderRadius = '50%';
    else if (prst === 'roundRect') {
      var bw = (el.box && el.box.w) || 100, bh = (el.box && el.box.h) || 100;
      node.style.borderRadius = Math.round((el.adj || 0.05) * Math.min(bw, bh)) + 'px';
    }
  }

  function renderText(el, override) {
    var txt = el.text;
    var wrap = document.createElement('div');
    wrap.className = 'ppt-txt';
    var ins = txt.insets || {};
    wrap.style.padding = (ins.tIns || 0) + 'px ' + (ins.rIns || 0) + 'px ' + (ins.bIns || 0) + 'px ' + (ins.lIns || 0) + 'px';
    var anchor = txt.anchor || 't';
    wrap.style.justifyContent = anchor === 'ctr' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start';
    var lines = override != null
      ? (Array.isArray(override) ? override : [override])
      : (txt.paras || []).map(function (p) { return p.runs.map(function (r) { return r.t; }).join(''); });
    var defaultFont = (el.ph === 'title' || el.ph === 'ctrTitle') ? '+mj-lt' : null;
    lines.forEach(function (line, i) {
      var srcP = txt.paras[Math.min(i, txt.paras.length - 1)] || { align: 'l', runs: [{}] };
      var srcR = srcP.runs[0] || {};
      var p = document.createElement('div');
      p.className = 'ppt-para';
      p.style.textAlign = srcP.align === 'ctr' ? 'center' : srcP.align === 'r' ? 'right' : 'left';
      if (Array.isArray(line)) {
        line.forEach(function (run, ri) {
          var rSrc = (srcP.runs[Math.min(ri, srcP.runs.length - 1)] || srcR);
          p.appendChild(makeRun(run, rSrc, defaultFont));
        });
      } else {
        p.appendChild(makeRun(line, srcR, defaultFont));
      }
      wrap.appendChild(p);
    });
    return wrap;
  }

  function makeRun(text, style, defaultFont) {
    var s = document.createElement('span');
    s.textContent = String(text == null ? '' : text);
    s.style.fontSize = ((style.sz || 12) * 4 / 3) + 'px';
    s.style.fontWeight = style.b ? '700' : '400';
    s.style.fontStyle = style.i ? 'italic' : 'normal';
    if (style.u) s.style.textDecoration = 'underline';
    s.style.color = colorVal(style.color, '#1B2B34');
    s.style.fontFamily = themeFontStack(style.font || defaultFont);
    return s;
  }

  function renderTable(el, override) {
    var t = el.table, rows = override || t.rows.map(function (r) { return r.cells.map(function (c) { return c.t; }); });
    var wrap = document.createElement('div');
    wrap.className = 'ppt-tbl';
    var table = document.createElement('table');
    table.style.tableLayout = 'fixed';
    var colg = document.createElement('colgroup');
    t.cols.forEach(function (w) { var c = document.createElement('col'); c.style.width = w + 'px'; colg.appendChild(c); });
    table.appendChild(colg);
    var tb = document.createElement('tbody');
    var totalH = t.rows.reduce(function (s, r) { return s + (r.h || 36); }, 0);
    var headH = (t.rows[0] && t.rows[0].h) || 36;
    var lastH = (t.rows.length > 1 ? t.rows[t.rows.length - 1].h : headH) || 36;
    var midCount = Math.max(0, rows.length - 2);
    var midH = midCount > 0 ? Math.max(18, (totalH - headH - (rows.length > 1 ? lastH : 0)) / midCount) : 0;
    rows.forEach(function (r, ri) {
      var tr = document.createElement('tr');
      var tplRow = t.rows[Math.min(ri, t.rows.length - 1)] || t.rows[0];
      var altRow = t.rows[Math.min(1, t.rows.length - 1)] || t.rows[0];
      var lastRow = t.rows[t.rows.length - 1];
      var h;
      if (ri === 0) h = headH;
      else if (ri === rows.length - 1 && rows.length > 1) h = lastH;
      else h = midH || (tplRow.h || 36);
      tr.style.height = h + 'px';
      r.forEach(function (val, ci) {
        var td = document.createElement('td');
        var src = (ri === 0) ? t.rows[0].cells[ci]
          : (ri === rows.length - 1 && rows.length > 2) ? lastRow.cells[ci]
            : ((t.rows[Math.min(ri, t.rows.length - 2)] || altRow).cells[ci] || altRow.cells[0]);
        if (src) {
          if (colorVal(src.fill)) td.style.background = src.fill;
          td.style.textAlign = src.align === 'r' ? 'right' : src.align === 'ctr' ? 'center' : 'left';
          td.style.fontSize = pxPt(src.sz, 12) + 'px';
          td.style.fontWeight = src.b ? '700' : '400';
          td.style.color = colorVal(src.color, '#1B2B34');
          td.style.fontFamily = themeFontStack(src.font);
          if (src.border && colorVal(src.border.color)) {
            td.style.border = pxPt(src.border.width, 0.5).toFixed(2) + 'px solid ' + src.border.color;
          }
        }
        td.textContent = String(val == null ? '' : val);
        tr.appendChild(td);
      });
      tb.appendChild(tr);
    });
    table.appendChild(tb);
    wrap.appendChild(table);
    return wrap;
  }

  function labelText(v, fmtCode) {
    if (v == null || !isFinite(Number(v))) return '';
    v = Number(v);
    if (!fmtCode || fmtCode === 'General') return nf.format(Math.round(v));
    if (fmtCode.indexOf('#,##0') >= 0) return nf.format(Math.round(v));
    if (fmtCode.indexOf('0.0') >= 0 && fmtCode.indexOf('%') >= 0) return v.toFixed(1) + '%';
    if (fmtCode.indexOf('0"%"') >= 0 || fmtCode.indexOf('0%') >= 0 || fmtCode === '0') return Math.round(v) + '%';
    if (fmtCode === '0.0') return v.toFixed(1);
    return nf.format(Math.round(v));
  }
  function decodePointFmt(f) {
    if (!f) return null;
    var s = String(f).trim();
    if (s.charAt(0) === '"' && s.charAt(s.length - 1) === '"') s = s.slice(1, -1);
    return s.replace(/\\n/g, '\n').replace(/&#xA;/g, '\n');
  }

  var pptLabelPlugin = {
    id: 'pptLabelPlugin',
    afterDatasetsDraw: function (chart) {
      var cfg = chart.options.plugins && chart.options.plugins.pptLabels;
      if (!cfg || !cfg.series) return;
      var ctx = chart.ctx;
      var horiz = chart.options.indexAxis === 'y';
      var base = Object.assign({ sz: 11, b: false, color: '#1B2B34', font: '+mn-lt' }, cfg.style || {});
      ctx.save();
      ctx.textBaseline = 'middle';
      chart.data.datasets.forEach(function (ds, di) {
        var meta = chart.getDatasetMeta(di);
        if (meta.hidden || meta.type !== 'bar') return;
        var sc = cfg.series[di] || {};
        meta.data.forEach(function (pt, pi) {
          var pk = String(pi);
          var pOpt = Object.assign({}, (cfg.points && cfg.points[pk]) || {}, (sc.points && sc.points[pk]) || {});
          var st = Object.assign({}, base, sc.style || {}, pOpt.style || {});
          var pos = pOpt.pos || sc.pos || cfg.pos || 'outEnd';
          var lbl = (sc.labels && sc.labels[pi] != null) ? String(sc.labels[pi]) : null;
          if (lbl == null && pOpt.showVal !== false && sc.showVal) lbl = labelText(ds.data[pi], sc.format);
          if (!lbl) return;
          var lines = String(lbl).split('\n');
          var size = pxPt(st.sz, 11);
          var lineH = size * 1.12;
          ctx.font = (st.b ? '700 ' : '400 ') + size.toFixed(2) + 'px ' + themeFontStack(st.font);
          ctx.fillStyle = colorVal(st.color, '#1B2B34');
          var inEnd = pos === 'inEnd';
          if (horiz) {
            ctx.textAlign = inEnd ? 'right' : 'left';
            var x0 = inEnd ? pt.x - 8 : pt.x + 8;
            var y0 = pt.y - ((lines.length - 1) * lineH) / 2;
            lines.forEach(function (ln, li) { ctx.fillText(ln, x0, y0 + li * lineH); });
          } else {
            ctx.textAlign = 'center';
            var y0 = inEnd ? pt.y + 13 : pt.y - 8 - (lines.length - 1) * lineH;
            lines.forEach(function (ln, li) { ctx.fillText(ln, pt.x, y0 + li * lineH); });
          }
        });
      });
      ctx.restore();
    }
  };

  function buildChartConfig(chartModel, override) {
    var series = (override && override.series) ? chartModel.series.map(function (s, i) {
      return Object.assign({}, s, override.series[i] || {});
    }) : chartModel.series;
    var cats = (override && override.cats) ? override.cats : (series[0] ? series[0].cats : []);
    var isDoughnut = chartModel.types.indexOf('doughnutChart') >= 0;
    var isHoriz = chartModel.barDir === 'bar';
    var ax = chartModel.axes && chartModel.axes[0] ? chartModel.axes[0] : {};
    var axStyles = chartModel.axisStyle || {};
    var catSt = axStyles.cat || {}, valSt = axStyles.val || {};
    var legSt = chartModel.legendStyle || {};
    var common = {
      responsive: true, maintainAspectRatio: false, animation: false,
      devicePixelRatio: Math.min(3, Math.max(2, window.devicePixelRatio || 1)),
      // Dashboard registers global dataLabels / barLabels plugins for its own
      // charts; disable them here so presenter bars get exactly one live label.
      plugins: {
        dataLabels: { display: false },
        barLabels: { display: false },
        refLine: { value: null },
        legend: chartModel.legend ? {
          display: true, position: chartModel.legend === 't' ? 'top' : 'bottom',
          labels: {
            boxWidth: 10, boxHeight: 10, padding: 8, usePointStyle: false,
            font: { size: pxPt(legSt.sz, 12), family: themeFontStack(legSt.font), weight: legSt.b ? '700' : '400' },
            color: colorVal(legSt.color, '#1B2B34')
          }
        } : { display: false },
        tooltip: { enabled: true, titleFont: { size: 12 }, bodyFont: { size: 12 } }
      }
    };
    if (isDoughnut) {
      var s0 = series[0] || {};
      var vals = s0.vals || [];
      var pc = {};
      (s0.pointColors || []).forEach(function (pair) { pc[pair[0]] = pair[1]; });
      var colors = vals.map(function (_, i) { return pc[i] || PAL[i % PAL.length]; });
      return {
        type: 'doughnut',
        data: { labels: cats, datasets: [{ data: vals, backgroundColor: colors, borderColor: '#FFFFFF', borderWidth: 1.5, hoverOffset: 3 }] },
        options: Object.assign({}, common, {
          cutout: (chartModel.holeSize || 68) + '%',
          rotation: chartModel.firstSliceAng || 0,
          layout: { padding: 0 }
        })
      };
    }
    var datasets = series.map(function (s, si) {
      var pc2 = {};
      (s.pointColors || []).forEach(function (pair) { pc2[pair[0]] = pair[1]; });
      if (s.type === 'lineChart') {
        return {
          type: 'line', label: s.name, data: s.vals || [],
          borderColor: colorVal(s.lineColor, colorVal(s.color, '#E4572E')),
          backgroundColor: colorVal(s.lineColor, '#E4572E'),
          borderWidth: 3, pointRadius: 0, pointHoverRadius: 3, tension: 0, fill: false, order: 0
        };
      }
      var bg = (s.vals || []).map(function (_, i) { return pc2[i] || colorVal(s.color, PAL[si % PAL.length]); });
      // PowerPoint gapWidth is the gap as a percentage of bar width, so the
      // bar cluster occupies 100/(100+gapWidth) of each category slot.
      var catPct = 100 / (100 + (chartModel.gapWidth != null ? chartModel.gapWidth : 150));
      return {
        type: 'bar', label: s.name, data: s.vals || [], backgroundColor: bg,
        borderWidth: 0, barPercentage: 1, categoryPercentage: catPct, order: 1
      };
    });
    var fmtAx = function (v) {
      var f = ax.format || '';
      if (f.indexOf('%') >= 0) return Math.round(v) + '%';
      if (f.indexOf('#,##0') >= 0) return nf.format(Math.round(v));
      if (f === '0.0') return v.toFixed(1);
      return String(Math.round(v * 100) / 100);
    };
    var showVal = !!(chartModel.dLbls && chartModel.dLbls.showVal);
    var labelSeries = series.map(function (s) {
      var lbls = s.labels ? s.labels.slice() : null;
      var pts = {};
      Object.keys(s.labelPoints || {}).forEach(function (k) {
        var v = s.labelPoints[k] || {};
        pts[k] = { pos: v.pos, style: v.style, showVal: v.showVal };
      });
      return {
        labels: lbls,
        showVal: s.showVal != null ? !!s.showVal : (s.type !== 'lineChart' && showVal && !lbls),
        format: s.labelFormat || (chartModel.dLbls && chartModel.dLbls.format) || null,
        style: s.labelStyle || null,
        pos: s.labelPos || null,
        points: pts
      };
    });
    var lblPts = (chartModel.dLbls && chartModel.dLbls.points) || {};
    var chartPts = {};
    Object.keys(lblPts).forEach(function (k) {
      chartPts[k] = { pos: lblPts[k].pos, style: lblPts[k].style, showVal: lblPts[k].showVal };
    });
    common.plugins.pptLabels = {
      series: labelSeries, pos: chartModel.dLbls && chartModel.dLbls.pos,
      style: (chartModel.dLbls && chartModel.dLbls.style) || null, points: chartPts
    };
    var hasLabels = labelSeries.some(function (s) { return s.showVal || (s.labels && s.labels.some(Boolean)); });
    if (!isDoughnut) {
      common.indexAxis = isHoriz ? 'y' : 'x';
      var baseLbl = Object.assign({ sz: 11, b: false }, chartModel.dLbls && chartModel.dLbls.style);
      var maxLines = 1, maxChars = 0;
      labelSeries.forEach(function (ls, si) {
        var items = ls.labels ? ls.labels.slice() : (ls.showVal ? (series[si].vals || []).map(function (v) { return labelText(v, ls.format); }) : []);
        items.forEach(function (lbl) {
          if (lbl == null) return;
          String(lbl).split('\n').forEach(function (ln) { maxChars = Math.max(maxChars, ln.length); });
          maxLines = Math.max(maxLines, String(lbl).split('\n').length);
        });
        Object.keys(ls.points).forEach(function (k) { if (ls.points[k].style && ls.points[k].style.sz) baseLbl.sz = Math.max(baseLbl.sz, ls.points[k].style.sz); });
      });
      var lblPx = pxPt(baseLbl.sz, 11);
      var topPad = isHoriz ? 0 : (hasLabels ? Math.ceil(lblPx * maxLines + 10) : 0);
      var rightPad = isHoriz ? (hasLabels ? Math.min(110, Math.ceil(maxChars * lblPx * 0.62 + 16)) : 8) : 0;
      common.layout = { padding: { top: topPad, right: rightPad, bottom: 0, left: 0 } };
      var isStacked = chartModel.grouping === 'stacked' || chartModel.grouping === 'percentStacked';
      var isPercentStacked = chartModel.grouping === 'percentStacked';
      var allZero = datasets.every(function (ds) { return (ds.data || []).every(function (v) { return !Number(v); }); });
      var catScale = {
        stacked: isStacked,
        grid: { display: false },
        border: catSt.lineColor ? { display: true, color: catSt.lineColor, width: pxPt(catSt.lineWidth, 1) } : { display: false },
        ticks: {
          color: colorVal(catSt.color, '#1B2B34'),
          font: { size: pxPt(catSt.sz, cats.length > 10 ? 10 : 11), family: themeFontStack(catSt.font), weight: catSt.b ? '700' : '400' },
          autoSkip: false, maxRotation: cats.length > 8 ? 38 : 0, minRotation: 0
        }
      };
      var valScale = {
        stacked: isStacked,
        min: ax.min != null ? ax.min : 0,
        max: ax.max != null ? ax.max : (isPercentStacked ? 100 : (allZero ? Math.max(1, ax.min || 0) + 5 : undefined)),
        suggestedMax: (ax.max == null && !isPercentStacked && allZero) ? 5 : undefined,
        grid: valSt.gridColor
          ? { display: true, color: valSt.gridColor, lineWidth: valSt.gridWidth ? pxPt(valSt.gridWidth, 0.75) : 1 }
          : { display: false },
        border: valSt.lineColor ? { display: true, color: valSt.lineColor, width: pxPt(valSt.lineWidth, 1) } : { display: false },
        ticks: {
          color: colorVal(valSt.color, '#1B2B34'),
          font: { size: pxPt(valSt.sz, 11), family: themeFontStack(valSt.font), weight: valSt.b ? '700' : '400' },
          callback: fmtAx
        }
      };
      common.scales = isHoriz ? { x: valScale, y: catScale } : { x: catScale, y: valScale };
    }
    return { type: 'bar', data: { labels: cats, datasets: datasets }, options: common, plugins: [pptLabelPlugin] };
  }

  function destroyCharts() {
    chartInstances.forEach(function (c) { try { c.destroy(); } catch (e) {} });
    chartInstances = [];
  }

  /* ------------------------- slide rendering ------------------------- */
  function svgPathD(cmds) {
    return (cmds || []).map(function (c) {
      if (c[0] === 'C') return 'C ' + c[1].join(' ') + ' ' + c[2].join(' ') + ' ' + c[3].join(' ');
      return c[0] + (c.length > 1 ? ' ' + c.slice(1).join(' ') : '');
    }).join(' ');
  }

  function renderChrome(slide, B) {
    var chrome = deck && deck.chrome;
    if (!chrome || (chrome.slides || []).indexOf(slide.index) < 0) return null;
    var frag = document.createDocumentFragment();
    (chrome.shapes || []).forEach(function (sh, i) {
      var node = place(sh);
      node.classList.add('ppt-chrome');
      var grad = sh.gradient || {};
      var stops = grad.stops || [];
      var vertical = (grad.angle === 90);
      var svgNS = 'http://www.w3.org/2000/svg';
      var svg = document.createElementNS(svgNS, 'svg');
      svg.setAttribute('viewBox', '0 0 ' + sh.box.w + ' ' + sh.box.h);
      svg.setAttribute('preserveAspectRatio', 'none');
      svg.style.width = '100%';
      svg.style.height = '100%';
      svg.style.display = 'block';
      var defs = document.createElementNS(svgNS, 'defs');
      var lg = document.createElementNS(svgNS, 'linearGradient');
      var gid = 'pptChromeGrad' + slide.index + '_' + i;
      lg.setAttribute('id', gid);
      lg.setAttribute('x1', vertical ? '0%' : '0%');
      lg.setAttribute('y1', '0%');
      lg.setAttribute('x2', vertical ? '0%' : '100%');
      lg.setAttribute('y2', vertical ? '100%' : '0%');
      stops.forEach(function (st) {
        var stop = document.createElementNS(svgNS, 'stop');
        stop.setAttribute('offset', st[0] + '%');
        stop.setAttribute('stop-color', st[1]);
        lg.appendChild(stop);
      });
      defs.appendChild(lg);
      svg.appendChild(defs);
      var path = document.createElementNS(svgNS, 'path');
      path.setAttribute('d', svgPathD(sh.path));
      path.setAttribute('fill', stops.length ? 'url(#' + gid + ')' : '#12908F');
      svg.appendChild(path);
      node.appendChild(svg);
      frag.appendChild(node);
    });
    if (chrome.footer) {
      var f = chrome.footer;
      var fNode = place(f);
      fNode.classList.add('ppt-chrome');
      fNode.appendChild(renderText(f, B.text['chrome:footer']));
      frag.appendChild(fNode);
    }
    return frag;
  }

  function renderSlide(slide, B) {
    var root = document.createElement('div');
    root.className = 'ppt-slide ppt-enter';
    root.setAttribute('data-slide', slide.index);
    root.style.background = colorVal(slide.background, '#FFFFFF') || '#FFFFFF';

    var chromeFrag = renderChrome(slide, B);
    if (chromeFrag) root.appendChild(chromeFrag);

    slide.elements.forEach(function (el) {
      var node = place(el);
      if (el.kind === 'shape') {
        applyShapeStyle(node, el);
        if (el.text && el.text.paras && el.text.paras.length) {
          var override = (el.name && /^Slide Number Placeholder/.test(el.name))
            ? [String(slide.index)] : B.text[slide.index + ':' + el.id];
          node.appendChild(renderText(el, override));
        }
      } else if (el.kind === 'image') {
        if (slide.index === 10 && el.id === '26') {
          var mapBox = document.createElement('div');
          mapBox.className = 'ppt-map';
          if (mapSvgCache) mapBox.innerHTML = mapSvgCache;
          else mapBox.textContent = 'Loading live woreda map…';
          node.appendChild(mapBox);
        } else if (el.src) {
          var img = document.createElement('img');
          img.src = new URL(el.src, BASE).href;
          img.alt = el.descr || '';
          img.draggable = false;
          if (el.crop) {
            var l = el.crop.l || 0, r = el.crop.r || 0, t = el.crop.t || 0, b = el.crop.b || 0;
            node.style.overflow = 'hidden';
            img.style.position = 'absolute';
            img.style.maxWidth = 'none';
            img.style.maxHeight = 'none';
            img.style.width = (100 / (1 - l - r)) + '%';
            img.style.height = (100 / (1 - t - b)) + '%';
            img.style.left = (-(l / (1 - l - r)) * 100) + '%';
            img.style.top = (-(t / (1 - t - b)) * 100) + '%';
          }
          node.appendChild(img);
        }
      } else if (el.kind === 'table') {
        node.appendChild(renderTable(el, B.table[slide.index + ':' + el.id]));
      } else if (el.kind === 'chart' && el.chart) {
        var liveChart = B.chart[slide.index + ':' + el.id] || null;
        if (liveChart) {
          var canvas = document.createElement('canvas');
          canvas.className = 'ppt-chart-canvas';
          node.appendChild(canvas);
          // Chart.js initialisation is deferred until the slide is in the DOM.
          node.setAttribute('data-chart-id', el.id);
          node._chartModel = el.chart;
          node._chartOverride = liveChart;
        } else {
          node.textContent = 'Awaiting live chart data…';
        }
      }
      root.appendChild(node);
    });
    return root;
  }

  function initCharts(root) {
    Array.prototype.forEach.call(root.querySelectorAll('.ppt-chart'), function (node) {
      var canvas = node.querySelector('canvas');
      if (!canvas || !node._chartModel) return;
      try {
        if (typeof Chart === 'undefined') {
          canvas.replaceWith(fallbackChartSvg(node._chartModel, node._chartOverride));
          return;
        }
        var cfg = buildChartConfig(node._chartModel, node._chartOverride);
        chartInstances.push(new Chart(canvas, cfg));
      } catch (e) {
        console.warn('ppt presenter chart error', e);
      }
    });
  }

  /* Minimal SVG fallback if Chart.js CDN is unavailable */
  function fallbackChartSvg(model, override) {
    var s = (override && override.series) ? model.series.map(function (x, i) {
      return Object.assign({}, x, override.series[i] || {});
    }) : model.series;
    var cats = (override && override.cats) || (s[0] && s[0].cats) || [];
    var mx = Math.max.apply(null, [1].concat(s.reduce(function (a, x) { return a.concat(x.vals || []); }, [])));
    var parts = ['<svg viewBox="0 0 600 320" style="width:100%;height:100%" xmlns="http://www.w3.org/2000/svg">'];
    if (model.types.indexOf('doughnutChart') >= 0) {
      var vals = (s[0] && s[0].vals) || [], sum = vals.reduce(function (a, b) { return a + b; }, 0) || 1;
      var ang = 0;
      vals.forEach(function (v, i) {
        var a0 = ang, a1 = ang + v / sum * Math.PI * 2; ang = a1;
        var r = 110, ri = r * (model.holeSize || 68) / 100, cx = 300, cy = 160;
        var x0 = cx + r * Math.sin(a0), y0 = cy - r * Math.cos(a0), x1 = cx + r * Math.sin(a1), y1 = cy - r * Math.cos(a1);
        var xi1 = cx + ri * Math.sin(a1), yi1 = cy - ri * Math.cos(a1), xi0 = cx + ri * Math.sin(a0), yi0 = cy - ri * Math.cos(a0);
        var pc = {}; ((s[0] && s[0].pointColors) || []).forEach(function (p) { pc[p[0]] = p[1]; });
        parts.push('<path d="M' + x0 + ',' + y0 + 'A' + r + ',' + r + ' 0 ' + (a1 - a0 > Math.PI ? 1 : 0) + ',1 ' + x1 + ',' + y1 +
          'L' + xi1 + ',' + yi1 + 'A' + ri + ',' + ri + ' 0 ' + (a1 - a0 > Math.PI ? 1 : 0) + ',0 ' + xi0 + ',' + yi0 + 'Z" fill="' +
          (pc[i] || PAL[i % PAL.length]) + '"/>');
      });
    } else {
      var gw = 540 / Math.max(1, cats.length), nser = s.length;
      cats.forEach(function (cat, i) {
        var x = 30 + i * gw;
        s.forEach(function (se, si) {
          var v = se.vals[i] || 0, h = v / mx * 240;
          var pc2 = {}; (se.pointColors || []).forEach(function (p) { pc2[p[0]] = p[1]; });
          parts.push('<rect x="' + (x + si * (gw * 0.72 / nser)) + '" y="' + (270 - h) + '" width="' +
            (gw * 0.65 / nser) + '" height="' + h + '" fill="' + (pc2[i] || se.color || PAL[si % PAL.length]) + '"/>');
        });
        parts.push('<text x="' + (x + gw / 2) + '" y="292" text-anchor="middle" font-size="10" fill="#1B2B34">' + esc(cat) + '</text>');
      });
      parts.push('<line x1="30" y1="270" x2="570" y2="270" stroke="#9FB8BF"/>');
    }
    parts.push('</svg>');
    var wrap = document.createElement('div');
    wrap.style.cssText = 'width:100%;height:100%';
    wrap.innerHTML = parts.join('');
    return wrap;
  }

  /* Keep every text box inside its exact PowerPoint geometry: shrink only
   * when live text is longer than the original slide's text, never overlap. */
  function fitText(root) {
    var slide = root.closest ? root.closest('.ppt-slide') : null;
    var sc = 1;
    if (slide) sc = parseFloat(slide.style.getPropertyValue('--ppt-scale')) || 1;
    var pad = 1.2 / sc;
    Array.prototype.forEach.call(root.querySelectorAll('.ppt-txt'), function (wrap) {
      var spans = Array.prototype.slice.call(wrap.querySelectorAll('span'));
      if (!spans.length || !wrap.textContent.trim()) return;
      var bases = spans.map(function (sp) { return parseFloat(sp.style.fontSize) || 16; });
      for (var step = 0; step < 30; step++) {
        var over = wrap.scrollHeight > wrap.clientHeight + 0.5 || wrap.scrollWidth > wrap.clientWidth + 0.5;
        if (!over) {
          var wr = wrap.getBoundingClientRect();
          for (var k = 0; k < spans.length; k++) {
            var r = spans[k].getBoundingClientRect();
            if (r.width > 0.5 && (r.bottom > wr.bottom + pad || r.right > wr.right + pad ||
                r.top < wr.top - pad || r.left < wr.left - pad)) { over = true; break; }
          }
        }
        if (!over) break;
        if (bases.every(function (b) { return b <= 8; })) break;
        var factor = 0.95;
        spans.forEach(function (sp, i) {
          bases[i] = Math.max(8, bases[i] * factor);
          sp.style.fontSize = bases[i].toFixed(2) + 'px';
        });
      }
    });
  }

  function showSlide(n) {
    if (!deck) return;
    var total = deck.slides.length;
    idx = Math.max(0, Math.min(total - 1, n));
    var stage = document.getElementById('presentStage');
    if (!stage) return;
    destroyCharts();
    if (liveRetryTimer) { clearInterval(liveRetryTimer); liveRetryTimer = null; }
    var C = buildCtx();
    if (!C) {
      stage.innerHTML = '<div class="ppt-loading">Loading live campaign data…</div>';
      liveRetryTimer = setInterval(function () {
        if (!isOpen || buildCtx()) {
          clearInterval(liveRetryTimer);
          liveRetryTimer = null;
          if (isOpen) showSlide(idx);
        }
      }, 300);
      return;
    }
    var B = buildBindings(C);
    var slide = deck.slides[idx];
    var view = renderSlide(slide, B);
    stage.innerHTML = '';
    stage.appendChild(view);
    layout();
    fitText(view);
    initCharts(view);
    var sc = document.getElementById('slideCount');
    if (sc) sc.textContent = (idx + 1) + ' / ' + total;
    var titleEl = document.getElementById('presentTitle');
    if (titleEl) {
      var d = (typeof dayRangeText === 'function') ? safeCall(dayRangeText, false) : '';
      var headTxt = '';
      try {
        var e0 = slide.elements.find(function (x) { return x.text && x.text.paras && x.text.paras[0] && x.text.paras[0].runs && x.text.paras[0].runs[0]; });
        if (e0) headTxt = e0.text.paras[0].runs[0].t;
      } catch (e) {}
      titleEl.textContent = 'Campaign presentation' + (d ? ' — ' + d : '') + ' — ' + (idx + 1) + ' / ' + total + (headTxt ? ': ' + headTxt : '');
    }
    if (slide.index === 10 && !mapSvgCache && typeof _presenterBuildMapSvg === 'function') {
      var token = renderToken;
      Promise.resolve(safeCall(_presenterBuildMapSvg)).then(function (svg) {
        if (!svg || token !== renderToken || !isOpen || idx !== 9) return;
        mapSvgCache = svg;
        var mapBox = stage.querySelector('.ppt-map');
        if (mapBox) mapBox.innerHTML = svg;
      });
    }
  }

  function layout() {
    var stage = document.getElementById('presentStage');
    if (!stage || !deck) return;
    var w = stage.clientWidth, h = stage.clientHeight;
    if (!w || !h) return;
    var scale = Math.min(w / deck.width, h / deck.height);
    var slide = stage.querySelector('.ppt-slide');
    if (slide) slide.style.setProperty('--ppt-scale', String(scale));
  }

  /* ------------------------- global hooks ------------------------- */
  function openPresenter() {
    var p = document.getElementById('presenter');
    if (!p) return;
    isOpen = true;
    renderToken++;
    mapSvgCache = null;
    p.classList.add('show');
    p.setAttribute('aria-hidden', 'false');
    p.classList.add('ppt-v2');
    var stage = document.getElementById('presentStage');
    if (stage) stage.innerHTML = '<div class="ppt-loading">Loading presentation…</div>';
    loadDeck().then(function () {
      if (!isOpen) return;
      idx = 0;
      showSlide(0);
      if (typeof _presenterBuildMapSvg === 'function') {
        Promise.resolve(safeCall(_presenterBuildMapSvg)).then(function (svg) { if (svg) mapSvgCache = svg; });
      }
    }).catch(function (e) {
      console.error('ppt presenter load failed', e);
      if (stage) stage.innerHTML = '<div class="ppt-loading">Presentation could not be loaded.</div>';
    });
  }
  function closePresenter() {
    var p = document.getElementById('presenter');
    isOpen = false;
    renderToken++;
    if (liveRetryTimer) { clearInterval(liveRetryTimer); liveRetryTimer = null; }
    destroyCharts();
    if (p) {
      p.classList.remove('show');
      p.setAttribute('aria-hidden', 'true');
    }
    if (document.fullscreenElement && document.exitFullscreen) {
      document.exitFullscreen().catch(function () {});
    }
  }
  function nextPresenter() {
    if (isOpen && deck) showSlide(idx + 1);
  }
  function prevPresenter() {
    if (isOpen && deck) showSlide(idx - 1);
  }
  function togglePresenterFs() {
    var p = document.getElementById('presenter');
    if (!p) return;
    if (!document.fullscreenElement) {
      (p.requestFullscreen || p.webkitRequestFullscreen || p.msRequestFullscreen || function () {}).call(p);
    } else {
      (document.exitFullscreen || document.webkitExitFullscreen || function () {}).call(document);
    }
  }

  window.openPresenter = openPresenter;
  window.closePresenter = closePresenter;
  window.nextPresenter = nextPresenter;
  window.prevPresenter = prevPresenter;
  window.togglePresenterFs = togglePresenterFs;

  window.addEventListener('resize', function () { if (isOpen) layout(); });
  document.addEventListener('fullscreenchange', function () { if (isOpen) setTimeout(layout, 30); });

  /* Touch swipe & click-zone navigation (keyboard is handled by dashboard) */
  var touchX = null, touchY = null;
  document.addEventListener('touchstart', function (e) {
    if (!isOpen || !e.touches || e.touches.length !== 1) return;
    touchX = e.touches[0].clientX; touchY = e.touches[0].clientY;
  }, { passive: true });
  document.addEventListener('touchend', function (e) {
    if (!isOpen || touchX == null || !e.changedTouches || !e.changedTouches.length) return;
    var dx = e.changedTouches[0].clientX - touchX, dy = e.changedTouches[0].clientY - touchY;
    touchX = null; touchY = null;
    if (Math.abs(dx) > 55 && Math.abs(dx) > Math.abs(dy) * 1.4) {
      if (dx < 0) nextPresenter(); else prevPresenter();
    }
  }, { passive: true });
})();
