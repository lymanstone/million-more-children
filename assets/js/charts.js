/* Interactive redraws of the report's Excel figures (data in figures-data.js). */
(function () {
  'use strict';
  var FONT = "Lato, 'Segoe UI', Helvetica, Arial, sans-serif";
  var INK = '#121212', INK2 = '#2A2A2A', GRID = '#E5E6EB', BG = '#FFF8F3';

  /* ------------------------------------------------------------ Excel number formats */
  function splitSections(code) {
    var out = [], cur = '', q = false;
    for (var i = 0; i < code.length; i++) {
      var c = code[i];
      if (c === '"') { q = !q; cur += c; continue; }
      if (c === '\\' && !q) { cur += c + (code[i + 1] || ''); i++; continue; }
      if (c === ';' && !q) { out.push(cur); cur = ''; continue; }
      cur += c;
    }
    out.push(cur);
    return out;
  }
  function group3(s) { return s.replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
  function applySection(v, sec, minus) {
    var s = sec.replace(/\[[^\]]*\]/g, '');
    var out = '', pattern = null, pct = false, i = 0, before = '', after = '';
    var parts = [];
    while (i < s.length) {
      var c = s[i];
      if (c === '"') { var j = s.indexOf('"', i + 1); if (j < 0) j = s.length; parts.push({ lit: s.slice(i + 1, j) }); i = j + 1; continue; }
      if (c === '\\') { parts.push({ lit: s[i + 1] || '' }); i += 2; continue; }
      if (c === '_' || c === '*') { i += 2; continue; }
      if (c === '%') { pct = true; parts.push({ lit: '%' }); i++; continue; }
      if (c === '@') { i++; continue; }
      if (/[0#?.,]/.test(c)) {
        var k = i; while (k < s.length && /[0#?.,]/.test(s[k])) k++;
        if (pattern === null) { pattern = s.slice(i, k); parts.push({ num: true }); }
        i = k; continue;
      }
      if (/[A-Za-z]/.test(c)) { i++; continue; }
      parts.push({ lit: c }); i++;
    }
    var numStr = '';
    if (pattern !== null) {
      var val = pct ? v * 100 : v;
      var dot = pattern.indexOf('.');
      var decs = dot >= 0 ? (pattern.slice(dot + 1).match(/[0#?]/g) || []).length : 0;
      var forced = dot >= 0 ? (pattern.slice(dot + 1).match(/0/g) || []).length : 0;
      var intPat = dot >= 0 ? pattern.slice(0, dot) : pattern;
      var grouping = intPat.indexOf(',') >= 0 && /[0#?],[0#?]/.test(intPat);
      var fixed = Math.abs(val).toFixed(decs);
      var ip = fixed.split('.')[0], fp = fixed.split('.')[1] || '';
      if (decs > forced) { fp = fp.replace(/0+$/, ''); while (fp.length < forced) fp += '0'; }
      if (ip === '0' && intPat.indexOf('0') < 0 && Math.abs(val) < 1) ip = (fp ? '' : '');
      if (grouping) ip = group3(ip);
      numStr = ip + (fp ? '.' + fp : '');
      if (val < 0 && minus && Number(fixed) !== 0) numStr = '-' + numStr;
      if (ip === '' && !fp) numStr = '';
    }
    parts.forEach(function (p) { out += p.num ? numStr : p.lit; });
    return out.replace(/\s+/g, ' ').trim() || (pattern === null ? '' : '0');
  }
  function general(v) {
    var a = Math.abs(v);
    if (Number.isInteger(v)) return a >= 10000 ? group3(String(v)) : String(v);
    var d = a >= 1000 ? 0 : a >= 100 ? 1 : a >= 1 ? 2 : a >= 0.1 ? 3 : 4;
    var s = v.toFixed(d).replace(/\.?0+$/, '');
    return a >= 10000 ? group3(s) : s;
  }
  function fmtNum(v, code) {
    if (v === null || v === undefined || isNaN(v)) return '';
    if (!code || code === 'General') return general(v);
    var secs = splitSections(code);
    if (v < 0 && secs.length > 1) return applySection(-v, secs[1], false);
    if (v === 0 && secs.length > 2) return applySection(v, secs[2], false);
    return applySection(v, secs[0], v < 0);
  }
  function hasDecimals(code) { return /\.[0#?]/.test(code || ''); }
  function bumpFormat(code, vals) {
    // give tooltips one or two more decimals than a rounded axis format when the data need it
    var nums = vals.filter(function (v) { return typeof v === 'number' && isFinite(v); });
    if (!nums.length) return code;
    var isPct = code && /%/.test(code.replace(/"[^"]*"/g, '')) ;
    var disp = nums.map(function (v) { return Math.abs(isPct ? v * 100 : v); });
    var allInt = disp.every(function (v) { return Math.abs(v - Math.round(v)) < 1e-9; });
    if (!code || code === 'General') return code;
    if (hasDecimals(code) || allInt) return code;
    var mx = Math.max.apply(null, disp);
    var add = mx < 10 ? '.00' : mx < 100 ? '.0' : '';
    if (!add) return code;
    return splitSections(code).map(function (sec) {
      var done = false;
      return sec.replace(/("[^"]*"|\\.)|([0#?][0#?,]*)/g, function (m, lit, num) {
        if (lit) return lit;
        if (done) return m;
        done = true; return num + add;
      });
    }).join(';');
  }
  function labelOf(c) { return (c && typeof c === 'object') ? fmtNum(c.num, c.fmt) : (c === null || c === undefined ? '' : String(c)); }

  /* ------------------------------------------------------------ helpers */
  function hexA(hex, a) {
    if (!hex) return hex;
    if (a === undefined || a === null || a >= 1) return hex;
    var n = parseInt(hex.slice(1), 16);
    return 'rgba(' + (n >> 16 & 255) + ',' + (n >> 8 & 255) + ',' + (n & 255) + ',' + a + ')';
  }
  function px(pt) { return Math.max(1, pt * 1.3); }
  function niceStep(raw) {
    if (!(raw > 0)) return 1;
    var p = Math.pow(10, Math.floor(Math.log10(raw))), f = raw / p;
    return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * p;
  }
  function round12(v) { return Math.round(v * 1e12) / 1e12; }
  /* Excel-like automatic axis bounds: start at zero unless the data sit far from it,
     pad the far end by ~5%, and round both ends to a "nice" major unit. */
  function autoRange(A, vals) {
    var nums = vals.filter(function (v) { return typeof v === 'number' && isFinite(v); });
    if (!nums.length) return;
    var dmin = Math.min.apply(null, nums), dmax = Math.max.apply(null, nums);
    var min = A.min, max = A.max, unit = A.majorUnit;
    var lo = min !== undefined ? min : (dmin >= 0 ? (dmin > dmax * 5 / 6 ? dmin : 0) : dmin);
    var hi = max !== undefined ? max : (dmax <= 0 ? (dmax < dmin * 5 / 6 ? dmax : 0) : dmax);
    var span = (hi - lo) || Math.abs(hi) || 1;
    if (max === undefined && dmax > 0) hi = hi + 0.05 * span;
    if (min === undefined && dmin < 0) lo = lo - 0.05 * span;
    if (!unit) unit = niceStep((hi - lo) / 9);
    if (max === undefined) max = round12(Math.ceil(round12(hi / unit)) * unit);
    if (min === undefined) min = round12(Math.floor(round12(lo / unit)) * unit);
    if (min === max) max = min + unit;
    return { min: min, max: max, interval: unit };
  }
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function yval(d) { return d === null || d === undefined ? null : (Array.isArray(d) ? d[1] : (typeof d === 'object' ? d.value : d)); }

  /* ------------------------------------------------------------ option builder */
  function build(panel, W, H, fign) {
    var horizontal = !!panel.horizontal;
    var X = panel.x || {}, Y = panel.y || {}, Y2 = panel.y2;
    var isCat = X.type === 'category';
    var cats = (X.cats || []).map(labelOf);
    var small = W < 520;
    var axisFont = small ? 11 : 12.5;
    var series = [], meta = [];
    var hasNeg = false, labelsRight = false, labelsTop = false;
    var stacked = panel.series.some(function (s) { return s.stack; });

    var allVals = panel.series.map(function (s) { return (s.data || []).map(yval); });
    allVals.forEach(function (a) { a.forEach(function (v) { if (v < 0) hasNeg = true; }); });

    function tipFmt(s, i) {
      var ax = s.yAxis ? (Y2 || Y) : Y;
      var vals = allVals[i] || [];
      if (s.labels && s.labels.fmt) return bumpFormat(s.labels.fmt, vals);
      if (s.fmt) return bumpFormat(s.fmt, vals);
      if (ax.fmt) return bumpFormat(ax.fmt, vals);
      return null;
    }

    var names = {};
    panel.series.forEach(function (s, i) {
      var name = s.name;
      if (!name) {
        // a blank-named line drawn exactly like its predecessor is the other half of a range (e.g. a CI)
        var prev = panel.series[i - 1];
        if (prev && prev.kind === s.kind && prev.color === s.color && JSON.stringify(prev.dash) === JSON.stringify(s.dash)) {
          name = prev.name || prev._nm; s._rangeOf = i - 1;
        } else name = '​' + i;
      }
      s._nm = name;
    });

    var catAxisKey = horizontal ? 'yAxis' : 'xAxis';
    var valAxisKey = horizontal ? 'xAxis' : 'yAxis';

    panel.series.forEach(function (s, i) {
      var base = {
        id: s.id, name: s._nm, z: 3,
        animationDuration: 1100, animationEasing: 'cubicOut'
      };
      base[horizontal ? 'xAxisIndex' : 'yAxisIndex'] = Y2 ? (s.yAxis || 0) : 0;
      var m = { s: s, fmt: tipFmt(s, i), helper: !!s.helper, band: s.kind === 'band', rangeOf: s._rangeOf };
      var data = s.data || [];
      var o;
      if (s.kind === 'line' || s.kind === 'area') {
        o = Object.assign(base, {
          type: 'line', data: data, connectNulls: false, smooth: !!s.smooth,
          lineStyle: { color: s.lineColor || s.color, width: s.kind === 'area' ? (s.width ? px(s.width) : 0) : px(s.width === undefined ? 2.25 : s.width), type: s.dash || 'solid', cap: 'round', join: 'round' },
          itemStyle: { color: s.mFill === undefined ? s.color : (s.mFill || '#fff'), borderColor: s.mLine || s.color, borderWidth: 1.2 },
          symbol: s.symbol || 'circle', symbolSize: s.symbol ? Math.max(6, (s.symbolSize || 5) * 1.6) : 7,
          showSymbol: !!s.symbol, emphasis: { focus: 'none', scale: 1.25 }
        });
        if (s.mAlpha !== undefined && s.symbol) o.itemStyle.opacity = s.mAlpha;
        if (s.kind === 'area') {
          o.areaStyle = { color: hexA(s.color, s.alpha), opacity: 1 };
          o.showSymbol = false; o.symbol = 'circle'; o.symbolSize = 6;
          o.itemStyle.color = s.color;
          if (s.stack) { o.stack = s.stack; o.stackStrategy = 'all'; }
          o.z = 2;
        } else if (s.stack) o.stack = s.stack;
        if (s.helper) { o.silent = true; o.tooltip = { show: false }; o.z = 4; o.animation = false; }
      } else if (s.kind === 'scatter') {
        o = Object.assign(base, {
          type: 'scatter', data: data.map(function (d, k) { return d ? { value: d, name: s.pointNames ? s.pointNames[k] : undefined } : null; }),
          symbol: s.symbol || 'circle', symbolSize: Math.max(6, (s.symbolSize || 5) * 1.7),
          itemStyle: { color: s.mFill === undefined ? s.color : (s.mFill ? hexA(s.mFill, s.mAlpha) : 'transparent'), borderColor: s.mLine || s.color, borderWidth: 1 },
          emphasis: { scale: 1.5, itemStyle: { borderColor: INK, borderWidth: 1.5 } }, z: 4
        });
      } else if (s.kind === 'bar' || s.kind === 'band') {
        o = Object.assign(base, {
          type: 'bar', stack: s.stack, z: s.kind === 'band' ? 0 : 2,
          itemStyle: { color: hexA(s.color, s.alpha), borderColor: s.border || undefined, borderWidth: s.border ? 1 : 0 },
          barGap: (panel.barGap === undefined ? 0 : panel.barGap) + '%',
          barCategoryGap: (panel.barCategoryGap === undefined ? 30 : panel.barCategoryGap) + '%',
          emphasis: { focus: 'none', itemStyle: { opacity: .88 } },
          data: data.map(function (v, k) {
            var it = { value: v };
            if (s.pointColors && s.pointColors[k] !== undefined) it.itemStyle = { color: s.pointColors[k] };
            return it;
          })
        });
        if (s.kind === 'band') { o.silent = true; o.tooltip = { show: false }; o.animation = false; o.barGap = '-100%'; o.barCategoryGap = '0%'; }
      }
      if (!o) return;
      // data labels
      if (s.labels && (s.labels.show || s.labels.items)) {
        var L = s.labels, items = L.items || {};
        var lfmt = L.fmt || s.fmt || (Y.fmt) || null;
        var posMap = horizontal
          ? { outEnd: 'right', inEnd: 'insideRight', ctr: 'inside', inBase: 'insideLeft', t: 'top', b: 'bottom', r: 'right', l: 'left' }
          : { outEnd: 'top', inEnd: 'insideTop', ctr: 'inside', inBase: 'insideBottom', t: 'top', b: 'bottom', r: 'right', l: 'left' };
        var defPos = (s.kind === 'bar') ? (s.stack ? 'ctr' : 'outEnd') : 'r';
        var lab = {
          show: true, fontFamily: FONT, fontSize: small ? 11 : Math.round((L.pt || 9) * 1.4), color: L.color || INK2,
          fontWeight: L.bold ? 900 : 400, position: posMap[L.pos || defPos] || 'top', distance: 5
        };
        if (lab.position === 'right' && horizontal) labelsRight = true;
        if (lab.position === 'top') labelsTop = true;
        var isScatter = o.type === 'scatter';
        o.data = o.data.map(function (d, k) {
          if (d === null || d === undefined) return d;
          var it = (typeof d === 'object' && !Array.isArray(d)) ? d : { value: d };
          var item = items[k] || items[String(k)];
          var v = yval(it.value);
          var show = L.show;
          var text = null, pos = null;
          if (item) {
            if (item.hide) show = false;
            if (item.text) { text = item.text; show = true; }
            if (item.pos) pos = posMap[item.pos];
            if (horizontal && item.dx !== undefined && item.dx < -0.04) pos = 'left';
            if (!horizontal && item.dy !== undefined && item.dy < -0.02) pos = 'top';
          }
          if (v === null || (v === 0 && s.kind === 'bar' && !text)) show = show && v !== null && !(s.kind === 'bar' && v === 0 && L.fmt === undefined);
          if (!show) { it.label = { show: false }; return it; }
          var p = pos || lab.position;
          if (!pos && s.kind === 'bar' && v < 0) p = p === 'top' ? 'bottom' : (p === 'right' ? 'left' : p);
          var t = text !== null ? text : fmtNum(v, lfmt);
          it.label = { show: true, position: p, formatter: t.replace(/\{/g, '(').replace(/\}/g, ')') };
          if (p === 'left') labelsRight = labelsRight;
          return it;
        });
        o.label = lab;
        o.labelLayout = isScatter ? { hideOverlap: false } : undefined;
      }
      series.push(o); meta.push(m);

      // helpers -------------------------------------------------
      if (s.double && (o.type === 'line')) {
        series.push({
          id: s.id + '-core', name: s._nm, type: 'line', data: data, silent: true, tooltip: { show: false },
          lineStyle: { color: BG, width: Math.max(1, o.lineStyle.width * 0.38), type: 'solid', cap: 'round' },
          symbol: 'none', z: 4, animationDuration: 1100, yAxisIndex: o.yAxisIndex, xAxisIndex: o.xAxisIndex, smooth: !!s.smooth
        });
        meta.push({ s: s, helper: true });
      }
      if (s.segDash && o.type === 'line') {
        var idxs = Object.keys(s.segDash).map(Number).sort(function (a, b) { return a - b; });
        var first = idxs[0];
        var seg = data.map(function (d, k) { return (k >= first - 1 && k <= idxs[idxs.length - 1]) ? d : null; });
        o.data = data.map(function (d, k) { return k >= first ? null : d; });
        series.push({
          id: s.id + '-seg', name: s._nm, type: 'line', data: seg, silent: true, tooltip: { show: false },
          lineStyle: { color: o.lineStyle.color, width: o.lineStyle.width, type: s.segDash[first] || [5, 4] },
          symbol: 'none', z: 3, yAxisIndex: o.yAxisIndex, xAxisIndex: o.xAxisIndex, animationDuration: 1100
        });
        meta.push({ s: s, helper: true });
      }
      if (s.pointMarks && (o.type === 'line')) {
        var marks = [];
        Object.keys(s.pointMarks).forEach(function (k) {
          var pm = s.pointMarks[k], d = data[+k];
          if (d === null || d === undefined) return;
          marks.push({ value: Array.isArray(d) ? d : [isCat ? +k : k, d], symbol: pm.symbol, symbolSize: Math.max(6, pm.size * 1.4), itemStyle: { color: pm.fill } });
        });
        if (marks.length) {
          series.push({ id: s.id + '-mk', name: s._nm, type: 'scatter', data: marks, silent: true, tooltip: { show: false }, z: 5,
            yAxisIndex: o.yAxisIndex, xAxisIndex: o.xAxisIndex, animationDelay: 900 });
          meta.push({ s: s, helper: true });
        }
      }
      if (s.err) series.push(errorSeries(s, o, panel, horizontal)), meta.push({ s: s, helper: true });
    });

    /* ---------------- data extents per axis (stacks and error bars included) */
    function extent(axisSel) {
      var vals = [], stacks = {};
      panel.series.forEach(function (s) {
        if (!axisSel(s)) return;
        (s.data || []).forEach(function (d, i) {
          var v = yval(d); if (v === null || v === undefined) return;
          if (s.stack) {
            var st = stacks[s.stack] || (stacks[s.stack] = { p: [], n: [] });
            if (s.kind === 'area') st.p[i] = (st.p[i] || 0) + v;
            else if (v >= 0) st.p[i] = (st.p[i] || 0) + v; else st.n[i] = (st.n[i] || 0) + v;
            return;
          }
          vals.push(v);
          if (s.err) {
            var E = s.err;
            var pv = E.fixed !== undefined ? (E.kind === 'percentage' ? Math.abs(v) * E.fixed / 100 : E.fixed) : (E.plus || [])[i];
            var mv = E.fixed !== undefined ? pv : (E.minus || E.plus || [])[i];
            if (pv && E.type !== 'minus') vals.push(v + pv);
            if (mv && E.type !== 'plus') vals.push(v - mv);
          }
        });
      });
      Object.keys(stacks).forEach(function (k) {
        stacks[k].p.forEach(function (v) { if (v !== undefined) vals.push(v); });
        stacks[k].n.forEach(function (v) { if (v !== undefined) vals.push(v); });
        vals.push(0);
      });
      return vals;
    }
    function xExtent() {
      var vals = [];
      panel.series.forEach(function (s) { (s.data || []).forEach(function (d) { if (Array.isArray(d)) vals.push(d[0]); }); });
      return vals;
    }

    /* ---------------- axes */
    function valueAxis(A, pos, isX, vals) {
      var hide = A.delete || A.tickLblPos === 'none';
      var fmt = A.fmt;
      var r = (A.logBase || (A.min !== undefined && A.max !== undefined && A.majorUnit)) ? null : autoRange(A, vals || []);
      var min = A.min !== undefined ? A.min : r && r.min;
      var max = A.max !== undefined ? A.max : r && r.max;
      var interval = A.majorUnit || (r && r.interval);
      var aligned = !(interval && min !== undefined && max !== undefined) ||
        Math.abs((max - min) / interval - Math.round((max - min) / interval)) < 1e-6;
      var ax = {
        type: A.logBase ? 'log' : 'value', position: pos, min: min, max: max, interval: interval,
        inverse: !!A.reverse, scale: false,
        axisLabel: { show: !hide, color: INK2, fontFamily: FONT, fontSize: axisFont, hideOverlap: true,
          showMaxLabel: aligned, showMinLabel: true,
          formatter: function (v) { return fmtNum(v, fmt); } },
        axisLine: { show: !!A.line && !A.delete, lineStyle: { color: A.line || GRID } },
        axisTick: { show: false },
        splitLine: { show: !!A.grid, lineStyle: { color: A.grid || GRID, width: 1 } }
      };
      var lw = 0;
      if (!hide && interval && min !== undefined && max !== undefined && (max - min) / interval < 60) {
        for (var v = min; v <= max + 1e-9; v += interval) lw = Math.max(lw, fmtNum(round12(v), fmt).length);
      }
      ax._labelW = lw * axisFont * 0.56;
      if (A.title) {
        ax.name = A.title; ax.nameLocation = 'middle';
        ax.nameTextStyle = { color: INK2, fontFamily: FONT, fontSize: axisFont };
        ax.nameGap = isX ? axisFont + 16 : Math.max(26, ax._labelW + 14);
        if (!isX) ax.nameRotate = (A.titleRot === 0 ? 0 : (pos === 'right' ? -90 : 90));
      }
      return ax;
    }
    var catAxis;
    if (isCat) {
      var outerAt = {};
      (X.outer || []).forEach(function (g, k, arr) {
        var end = (arr[k + 1] ? arr[k + 1].i : cats.length) - 1;
        outerAt[Math.floor((g.i + end) / 2)] = g.t;
      });
      var skip = X.tickLblSkip ? X.tickLblSkip : null;
      var hasBars = panel.series.some(function (s) { return s.kind === 'bar' || s.kind === 'band'; });
      var midCat = (Y.crossBetween === 'midCat');
      var interval = 'auto';
      if (panel.dateTicks) {
        var dt = {}; panel.dateTicks.forEach(function (i) { dt[i] = 1; });
        interval = function (i) { return !!dt[i]; };
      } else if (X.outer) {
        interval = function (i) { return (skip ? i % skip === 0 : true) || outerAt[i] !== undefined; };
      } else if (skip) interval = skip - 1;
      else if (cats.length <= 16) interval = 0;
      catAxis = {
        type: 'category', data: cats, inverse: !!X.reverse, boundaryGap: hasBars || !midCat,
        axisLabel: {
          show: !(X.delete || X.tickLblPos === 'none'), color: INK2, fontFamily: FONT, fontSize: axisFont, interval: interval,
          rotate: X.rotate ? Math.max(-90, Math.min(90, X.rotate)) : 0, hideOverlap: interval === 'auto',
          formatter: function (v, i) {
            var lab = panel.dateLabels ? panel.dateLabels[i] : v;
            if (X.outer) {
              var showInner = skip ? i % skip === 0 : true;
              var o = outerAt[i];
              return (showInner ? lab : ' ') + (o ? '\n\n{g|' + o + '}' : '');
            }
            return lab;
          },
          rich: { g: { fontFamily: FONT, fontSize: axisFont + 1, color: INK, fontWeight: 400 } },
          width: horizontal ? undefined : undefined, overflow: 'break'
        },
        axisLine: { show: !!X.line && !X.delete, onZero: false, lineStyle: { color: X.line || GRID } },
        axisTick: { show: false },
        splitLine: { show: !!X.grid, lineStyle: { color: X.grid || GRID } }
      };
      if (horizontal) {
        catAxis.axisLabel.width = Math.max(90, Math.min(W * 0.42, 260));
        catAxis.axisLabel.overflow = 'break';
        catAxis.axisLabel.lineHeight = axisFont * 1.3;
      } else if (!X.rotate && !X.outer && cats.length <= 8) {
        catAxis.axisLabel.width = Math.max(50, (W - 80) / Math.max(1, cats.length) - 6);
        catAxis.axisLabel.lineHeight = axisFont * 1.25;
      }
      if (X.title) {
        catAxis.name = X.title; catAxis.nameLocation = 'middle'; catAxis.nameGap = horizontal ? 60 : 30;
        catAxis.nameTextStyle = { color: INK2, fontFamily: FONT, fontSize: axisFont };
      }
    } else {
      catAxis = valueAxis(X, 'bottom', true, xExtent());
      catAxis.axisLabel.formatter = function (v) { return fmtNum(v, X.fmt); };
    }
    var yA = valueAxis(Y, horizontal ? (Y.crosses === 'max' ? 'top' : 'bottom') : 'left', horizontal,
      extent(function (s) { return !Y2 || !s.yAxis; }));
    var axesV = [yA];
    if (Y2) {
      var y2 = valueAxis(Y2, horizontal ? 'top' : 'right', horizontal, extent(function (s) { return !!s.yAxis; }));
      y2.splitLine.show = false;
      axesV.push(y2);
    }
    // labels placed outside the bar base (left of the axis) need room from the category labels
    if (horizontal && series.some(function (s) { return (s.data || []).some(function (d) { return d && d.label && d.label.position === 'left'; }); })) {
      catAxis.axisLabel.margin = 46;
    }
    // zero line when bars or lines cross zero and the category axis is drawn
    var hasBars = panel.series.some(function (s) { return s.kind === 'bar'; });
    if (hasNeg && isCat && (X.line || hasBars) && series.length) {
      var first = series.find(function (s) { return s.type === 'bar' || s.type === 'line'; }) || series[0];
      first.markLine = { silent: true, symbol: 'none', label: { show: false }, animation: false,
        lineStyle: { color: X.line || '#BFBFBF', width: 1, type: 'solid' },
        data: [horizontal ? { xAxis: 0 } : { yAxis: 0 }] };
    }

    /* ---------------- grid */
    var anns = panel.annotations || [];
    var exact = anns.length > 0;
    var pad = panel.pad || { l: .1, r: .05, t: .05, b: .12 };
    var grid;
    if (exact) {
      grid = { left: Math.max(pad.l * W, 8), right: Math.max(pad.r * W, 10), top: Math.max(pad.t * H, 10), bottom: Math.max(pad.b * H, 26), containLabel: false };
    } else {
      grid = { left: 4, right: (Y2 ? 6 : 14) + (labelsRight ? 40 : 0), top: labelsTop ? 24 : 12, bottom: X.title || (horizontal && Y.title) ? 26 : 4, containLabel: true };
      if (Y.title && !horizontal) grid.left = 22;
      if (X.rotate && !horizontal) grid.left = Math.max(grid.left, 34);
      if (Y2 && Y2.title) grid.right = 26;
    }
    // with an Excel-proportioned margin, wrap category labels to fit it rather than letting them run off the left edge
    if (exact && horizontal && isCat && catAxis.axisLabel.width) {
      var labMargin = catAxis.axisLabel.margin || 8;
      if (smallMarginLabels(panel, W)) {   // narrow screens: widen the margin so no label needs more than two lines
        var need = Math.max.apply(null, cats.map(function (c) { return twoLineWidth(String(c), axisFont); }));
        grid.left = Math.max(grid.left, Math.min(W * 0.66, need + labMargin + 10));
      }
      catAxis.axisLabel.width = Math.max(60, Math.min(catAxis.axisLabel.width, grid.left - labMargin - 6));
    }

    var opt = {
      animation: true,
      textStyle: { fontFamily: FONT },
      grid: grid,
      legend: { show: false, data: Object.keys(series.reduce(function (a, s) { a[s.name] = 1; return a; }, {})) },
      series: series,
      tooltip: tooltipFor(panel, meta, series, cats, horizontal, isCat, X, Y)
    };
    opt[catAxisKey] = catAxis;
    opt[valAxisKey] = axesV.length > 1 ? axesV : axesV[0];
    return { option: opt, meta: meta };
  }

  /* ------------------------------------------------------------ error bars */
  function errorSeries(s, host, panel, horizontal) {
    var E = s.err, data = s.data || [];
    var plus = E.plus || [], minus = E.minus || plus;
    var gapC = (panel.barCategoryGap === undefined ? 30 : panel.barCategoryGap) / 100;
    var gapB = (panel.barGap || 0) / 100;
    var isBar = s.kind === 'bar';
    var n = s.slots || 1, k = s.slot || 0;
    var pts = data.map(function (v, i) { return v === null || v === undefined ? null : [i, v]; });
    return {
      id: s.id + '-err', name: s._nm, type: 'custom', silent: true, tooltip: { show: false }, z: 6,
      xAxisIndex: host.xAxisIndex, yAxisIndex: host.yAxisIndex, animationDelay: 700,
      data: pts, encode: horizontal ? { x: 1, y: 0 } : { x: 0, y: 1 },
      renderItem: function (params, api) {
        var i = api.value(0), v = api.value(1);
        var pv = E.fixed !== undefined ? (E.kind === 'percentage' ? Math.abs(v) * E.fixed / 100 : E.fixed) : plus[i];
        var mv = E.fixed !== undefined ? pv : minus[i];
        if (pv === null || pv === undefined) pv = 0;
        if (mv === null || mv === undefined) mv = 0;
        if (E.type === 'plus') mv = 0;
        if (E.type === 'minus') pv = 0;
        var c = horizontal ? api.coord([v, i]) : api.coord([i, v]);
        var band = horizontal ? api.size([0, 1])[1] : api.size([1, 0])[0];
        var off = 0, barW = band * 0.5;
        if (isBar) {
          var usable = band * (1 - gapC);
          barW = usable / (n + (n - 1) * gapB);
          off = -usable / 2 + k * barW * (1 + gapB) + barW / 2;
        }
        var hi = horizontal ? api.coord([v + pv, i]) : api.coord([i, v + pv]);
        var lo = horizontal ? api.coord([v - mv, i]) : api.coord([i, v - mv]);
        var cap = E.cap ? Math.max(3, Math.min(7, barW * 0.16)) : 0;
        var st = { stroke: E.color, lineWidth: Math.max(1, (E.width || 1) * 1.1), lineDash: E.dash || null };
        var kids = [];
        if (horizontal) {
          var y = c[1] + off;
          kids.push({ type: 'line', shape: { x1: lo[0], y1: y, x2: hi[0], y2: y }, style: st });
          if (cap) {
            kids.push({ type: 'line', shape: { x1: lo[0], y1: y - cap, x2: lo[0], y2: y + cap }, style: st });
            kids.push({ type: 'line', shape: { x1: hi[0], y1: y - cap, x2: hi[0], y2: y + cap }, style: st });
          }
        } else {
          var x = c[0] + off;
          kids.push({ type: 'line', shape: { x1: x, y1: lo[1], x2: x, y2: hi[1] }, style: st });
          if (cap) {
            kids.push({ type: 'line', shape: { x1: x - cap, y1: lo[1], x2: x + cap, y2: lo[1] }, style: st });
            kids.push({ type: 'line', shape: { x1: x - cap, y1: hi[1], x2: x + cap, y2: hi[1] }, style: st });
          }
        }
        return { type: 'group', children: kids };
      }
    };
  }

  /* ------------------------------------------------------------ tooltips */
  function tooltipFor(panel, meta, series, cats, horizontal, isCat, X, Y) {
    var onlyScatter = series.every(function (s, i) { return s.type === 'scatter' || meta[i].helper; }) && series.some(function (s) { return s.type === 'scatter'; });
    var base = {
      confine: true, backgroundColor: '#fff', borderColor: '#E5E6EB', borderWidth: 1, padding: [10, 12],
      textStyle: { color: INK, fontFamily: FONT, fontSize: 13 }, className: 'chart-tip',
      extraCssText: 'box-shadow:0 10px 28px rgba(18,18,18,.14);border-radius:10px;max-width:340px;white-space:normal;'
    };
    var xfmt = function (v) { return fmtNum(v, X.fmt); };
    if (onlyScatter) {
      base.trigger = 'item';
      base.formatter = function (p) {
        var m = meta[p.seriesIndex]; if (!m || m.helper) return '';
        var v = p.value && p.value.value ? p.value.value : p.value;
        var head = (p.data && p.data.name) || (p.data && p.data.label && p.data.label.formatter) || m.s.name;
        var xl = X.title || 'x', yl = Y.title || m.s.name || 'y';
        var yf = m.fmt || Y.fmt;
        return '<div class="tt-h">' + esc(head) + '</div>' +
          (head !== m.s.name && m.s.name && panel.series.filter(function (s) { return s.kind === 'scatter'; }).length > 1 ? '<div class="tt-r"><span class="k">' + esc(m.s.name) + '</span></div>' : '') +
          '<div class="tt-r"><span class="k">' + esc(xl) + '</span><b>' + esc(fmtNum(v[0], bumpFormat(X.fmt, [v[0]]) || X.fmt)) + '</b></div>' +
          '<div class="tt-r"><span class="k">' + esc(yl) + '</span><b>' + esc(fmtNum(v[1], yf)) + '</b></div>';
      };
      return base;
    }
    base.trigger = 'axis';
    base.axisPointer = { type: horizontal || panel.series.some(function (s) { return s.kind === 'bar'; }) ? 'shadow' : 'line',
      lineStyle: { color: '#9A97C9', width: 1, type: 'dashed' }, shadowStyle: { color: 'rgba(28,22,120,.06)' } };
    var stacked = panel.series.some(function (s) { return s.stack; });
    base.formatter = function (ps) {
      if (!ps || !ps.length) return '';
      var head;
      if (isCat) {
        var i = ps[0].dataIndex;
        head = panel.dateLabels ? (cats[i] || '') : (ps[0].axisValueLabel !== undefined ? cats[i] : '');
        if (X.outer) {
          var g = null; X.outer.forEach(function (o) { if (i >= o.i) g = o.t; });
          head = (g ? g + ', ' : '') + head;
        }
      } else {
        head = xfmt(ps[0].axisValue);
      }
      var rows = [], seen = {};
      ps.forEach(function (p) {
        var m = meta[p.seriesIndex];
        if (!m || m.helper || m.band) return;
        var v = yval(p.value);
        if (v === null || v === undefined || (typeof v === 'number' && isNaN(v))) return;
        if (m.rangeOf !== undefined) {
          var r = rows.filter(function (x) { return x.si === m.rangeOf; })[0];
          if (r) { r.v2 = v; return; }
        }
        if (seen[p.seriesName] && m.rangeOf === undefined) return;
        seen[p.seriesName] = 1;
        rows.push({ si: series.indexOf(series[p.seriesIndex]) >= 0 ? panel.series.indexOf(m.s) : -1, name: m.s.name || '', color: m.s.lineColor || m.s.color, v: v, fmt: m.fmt, kind: m.s.kind });
      });
      if (!rows.length) return '';
      if (stacked) rows.reverse();
      var h = '<div class="tt-h">' + esc(head) + '</div>';
      rows.forEach(function (r) {
        var val = fmtNum(r.v, r.fmt);
        if (r.v2 !== undefined) { var a = Math.min(r.v, r.v2), b = Math.max(r.v, r.v2); val = fmtNum(a, r.fmt) + ' to ' + fmtNum(b, r.fmt); }
        var sw = r.kind === 'line' ? 'height:3px;border-radius:2px;width:12px' : '';
        h += '<div class="tt-r"><span class="k"><i style="background:' + r.color + ';' + sw + '"></i>' + esc(r.name) + '</span><b>' + esc(val) + '</b></div>';
      });
      return h;
    };
    return base;
  }

  /* ------------------------------------------------------------ legend (HTML) */
  function legendIcon(s) {
    var c = s.lineColor && s.kind === 'area' ? s.color : s.color;
    if (s.kind === 'line') {
      var dash = s.dash ? ' stroke-dasharray="' + s.dash.map(function (d) { return d * 0.9; }).join(' ') + '"' : '';
      var w = Math.min(4, Math.max(1.6, px(s.width || 2.25)));
      var core = s.double ? '<line x1="1" y1="7" x2="25" y2="7" stroke="' + BG + '" stroke-width="' + (w * 0.38) + '"/>' : '';
      var mk = s.symbol ? '<circle cx="13" cy="7" r="3.6" fill="' + (s.mFill === undefined ? s.color : (s.mFill || '#fff')) + '" stroke="' + (s.mLine || s.color) + '"/>' : '';
      return '<svg width="26" height="14" viewBox="0 0 26 14"><line x1="1" y1="7" x2="25" y2="7" stroke="' + c + '" stroke-width="' + w + '" stroke-linecap="round"' + dash + '/>' + core + mk + '</svg>';
    }
    if (s.kind === 'scatter') return '<svg width="14" height="14" viewBox="0 0 14 14"><circle cx="7" cy="7" r="5" fill="' + hexA(s.mFill || s.color, s.mAlpha) + '" stroke="' + (s.mLine || s.color) + '"/></svg>';
    return '<svg width="14" height="14" viewBox="0 0 14 14"><rect x="1" y="1" width="12" height="12" rx="2.5" fill="' + hexA(s.color, s.alpha) + '"/></svg>';
  }
  function buildLegend(el, panel, chart) {
    if (!panel.legend || !panel.legend.items.length) { el.hidden = true; return; }
    var byId = {}; panel.series.forEach(function (s) { byId[s.id] = s; });
    el.innerHTML = '';
    panel.legend.items.forEach(function (id) {
      var s = byId[id]; if (!s || !s.name) return;
      var b = document.createElement('button');
      b.type = 'button'; b.setAttribute('aria-pressed', 'true');
      b.innerHTML = legendIcon(s) + '<span>' + esc(s.name) + '</span>';
      b.addEventListener('click', function () {
        chart.dispatchAction({ type: 'legendToggleSelect', name: s._nm || s.name });
        b.setAttribute('aria-pressed', b.getAttribute('aria-pressed') === 'true' ? 'false' : 'true');
      });
      el.appendChild(b);
    });
    el.hidden = !el.children.length;
  }

  /* ------------------------------------------------------------ annotations (HTML overlay) */
  function placeAnnotations(plotEl, panel, chart, W) {
    var old = plotEl.querySelectorAll('.ann');
    for (var i = 0; i < old.length; i++) old[i].remove();
    var anns = panel.annotations || [];
    if (!anns.length) return;
    var gm = chart.getModel().getComponent('grid', 0);
    if (!gm || !gm.coordinateSystem) return;
    var r = gm.coordinateSystem.getRect();
    var k = Math.min(1, W / (panel.imgW || W));
    anns.forEach(function (a) {
      var d = document.createElement('div');
      d.className = 'ann';
      var html = '';
      a.runs.forEach(function (run) {
        if (run.t === '\n') { html += '\n'; return; }
        var fs = Math.max(10.5, (run.pt || a.pt || 9) * 1.5 * k);
        html += '<span style="font-size:' + fs.toFixed(1) + 'px;' + (run.b ? 'font-weight:900;' : '') + (run.color ? 'color:' + run.color + ';' : '') + '">' + esc(run.t) + '</span>';
      });
      d.innerHTML = html;
      var left = r.x + a.x * r.width, top = r.y + a.y * r.height;
      var w = Math.max(40, (a.x2 - a.x) * r.width);
      if (smallMarginLabels(panel, W) && a.x < 0) {   // a label starting in the left margin may use the full width
        var pl = panel.plot || { x: 0, w: 1 };
        left = Math.max(0, (pl.x + a.x * pl.w) * W);    // where Excel put it, whatever the margin is now
        w = Math.max(w, plotEl.clientWidth - left - 6);
      }
      var lines = a.runs.map(function (run) { return run.t; }).join('').split('\n');
      var longest = Math.max.apply(null, lines.map(function (l) { return l.length; }));
      var nowrap = longest <= 42;
      // Excel text boxes have a 0.1in left/right and 0.05in top inset
      d.style.padding = (4 * k).toFixed(1) + 'px ' + (9 * k).toFixed(1) + 'px';
      d.style.top = top.toFixed(1) + 'px';
      d.style.textAlign = a.align;
      if (nowrap) {
        d.style.whiteSpace = 'pre';
        if (a.align === 'right') d.style.right = (plotEl.clientWidth - left - w).toFixed(1) + 'px';
        else if (a.align === 'center') { d.style.left = (left + w / 2).toFixed(1) + 'px'; d.style.transform = 'translateX(-50%)'; }
        else d.style.left = left.toFixed(1) + 'px';
      } else {
        d.style.left = left.toFixed(1) + 'px';
        d.style.width = w.toFixed(1) + 'px';
      }
      if (a.vert === 'vert270') { d.style.transform = 'rotate(-90deg)'; d.style.transformOrigin = 'left top'; d.style.top = (top + (a.y2 - a.y) * r.height).toFixed(1) + 'px'; d.style.width = ((a.y2 - a.y) * r.height).toFixed(1) + 'px'; }
      plotEl.appendChild(d);
    });
  }

  /* ------------------------------------------------------------ public */
  var instances = [];
  // on narrow screens, margin labels in horizontal bar charts stop shrinking at 10.5px; grow the chart to match
  function smallMarginLabels(panel, W) {
    return W < 520 && panel.horizontal && (panel.annotations || []).length > 0;
  }
  // width a label needs when broken at its best word boundary into at most two lines
  var measureCtx = null;
  function textWidth(s, size) {
    measureCtx = measureCtx || document.createElement('canvas').getContext('2d');
    measureCtx.font = size + 'px ' + FONT;
    return measureCtx.measureText(s).width;
  }
  function twoLineWidth(s, size) {
    var words = s.split(/\s+/).filter(Boolean);
    var best = textWidth(s, size);
    for (var i = 1; i < words.length; i++) {
      best = Math.min(best, Math.max(textWidth(words.slice(0, i).join(' '), size), textWidth(words.slice(i).join(' '), size)));
    }
    return Math.ceil(best) + 2;
  }
  function heightFor(panel, W) {
    var h = W * (panel.ratio || 0.6);
    if (smallMarginLabels(panel, W)) {
      var k = Math.min(1, W / (panel.imgW || W));
      var pt = Math.min.apply(null, panel.annotations.map(function (a) { return a.pt || 9; }));
      h *= Math.max(1, Math.min(2, 10.5 / (pt * 1.5 * k)));
    }
    var min = W < 520 ? 250 : 280;
    return Math.round(Math.max(min, Math.min(h, 620)));
  }
  function renderPanel(panelEl, panel, fign) {
    var plot = panelEl.querySelector('.fig-plot');
    var legendEl = panelEl.querySelector('.fig-legend');
    var W = plot.clientWidth || 600;
    var H = heightFor(panel, W);
    plot.style.height = H + 'px';
    var chart = echarts.init(plot, null, { renderer: 'canvas' });
    var built = build(panel, W, H, fign);
    if (window.FIG_TWEAKS && window.FIG_TWEAKS[fign]) window.FIG_TWEAKS[fign](built.option, panel, W);
    chart.setOption(built.option);
    buildLegend(legendEl, panel, chart);
    var placed = false;
    chart.on('finished', function () { if (!placed) { placeAnnotations(plot, panel, chart, W); placed = true; } });
    var inst = { chart: chart, plot: plot, panel: panel, fign: fign, w: W };
    instances.push(inst);
    if (window.ResizeObserver) {
      var t = null;
      new ResizeObserver(function () {
        clearTimeout(t);
        t = setTimeout(function () {
          var w = plot.clientWidth; if (!w || Math.abs(w - inst.w) < 2) return;
          inst.w = w;
          var h = heightFor(panel, w);
          plot.style.height = h + 'px';
          var b = build(panel, w, h, fign);
          if (window.FIG_TWEAKS && window.FIG_TWEAKS[fign]) window.FIG_TWEAKS[fign](b.option, panel, w);
          chart.setOption(b.option, { notMerge: true, lazyUpdate: false });
          chart.resize({ width: w, height: h, animation: { duration: 0 } });
          placeAnnotations(plot, panel, chart, w);
        }, 120);
      }).observe(plot);
    }
    return chart;
  }
  function renderFigure(figEl) {
    if (figEl.dataset.rendered) return;
    var n = +figEl.dataset.fig, spec = window.FIGS && window.FIGS[n];
    if (!spec || !window.echarts) return;
    figEl.dataset.rendered = '1';
    var panels = figEl.querySelectorAll('.fig-panel');
    spec.panels.forEach(function (p, i) { if (panels[i]) { try { renderPanel(panels[i], p, n); } catch (e) { console.error('Figure ' + n, e); figEl.classList.add('fig-failed'); } } });
  }
  window.IFSCharts = { render: renderFigure, fmt: fmtNum, instances: instances };
})();
