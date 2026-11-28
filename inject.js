/**
 * KDocs 表格导出器 - 页面世界注入脚本
 *
 * 支持两个平台：
 *   1) 金山文档 / WPS 365（*.kdocs.cn、*.wps.cn）
 *      APP.workbook._worksheets._sheets[i].sheetData.private.gridCells
 *      -> worksheet.getCell(row, col).getValue().private.str / .num
 *      -> worksheet.sheetData.getXf(row, col)  （字体、底色、边框、对齐、数字格式）
 *   2) 腾讯文档在线表格（docs.qq.com/sheet/...）
 *      SpreadsheetApp.workbook.worksheetManager.getSheetList()
 *      -> sheet.getCellDataAtPosition(row, col).formattedValue.value / .value
 *      -> cell.style { font, fill, alignment, border, numberFormat }
 *
 * 本脚本在"页面世界"里直接读取该模型，绕过复制限制，全程只读。
 */
(function () {
  if (window.__KDTE_INJECTED__) return;
  window.__KDTE_INJECTED__ = true;

  var MAX_ROWS_DEFAULT = 20000;
  var MAX_COLS_DEFAULT = 256;

  /* ---------- 平台识别 ---------- */
  function isTencentDocs() {
    return /(^|\.)docs\.qq\.com$/i.test(location.hostname);
  }

  function getDocTitle() {
    var t = '';
    try { t = document.title || ''; } catch (e) {}
    if (t) return t;
    try {
      if (isTencentDocs() && window.docInfo && window.docInfo.padInfo && window.docInfo.padInfo.padTitle) {
        return String(window.docInfo.padInfo.padTitle);
      }
    } catch (e) {}
    return isTencentDocs() ? '腾讯文档' : 'kdocs';
  }

  /* ============================================================
   * 通用小工具（样式解析）
   * ============================================================ */
  function tryCall(obj, names) {
    if (!obj) return undefined;
    for (var i = 0; i < names.length; i++) {
      try {
        var v = obj[names[i]];
        if (typeof v === 'function') {
          var r = v.call(obj);
          if (r !== undefined && r !== null) return r;
        } else if (v !== undefined && v !== null) {
          return v;
        }
      } catch (e) {}
    }
    return undefined;
  }

  function toBool(v) {
    if (v === true) return true;
    if (v === false || v === undefined || v === null) return false;
    if (typeof v === 'number') return v !== 0;
    var s = String(v).trim();
    if (!s) return false;
    return !/^(0|false|none|normal|no|blsNone|ulsNone)$/i.test(s);
  }

  function toNum(v) {
    if (v === undefined || v === null || v === '') return null;
    var n = Number(v);
    return isFinite(n) ? n : null;
  }

  function hex2(n) {
    var s = (n & 255).toString(16).toUpperCase();
    return s.length < 2 ? '0' + s : s;
  }

  /* 颜色统一转成 RRGGBB（不含 #） */
  function colorHex(c) {
    if (c === undefined || c === null) return null;
    if (typeof c === 'string') {
      var s = c.trim();
      if (!s) return null;
      if (/^#[0-9a-f]{3}$/i.test(s)) {
        return (s[1] + s[1] + s[2] + s[2] + s[3] + s[3]).toUpperCase();
      }
      if (/^#[0-9a-f]{6}$/i.test(s)) return s.slice(1).toUpperCase();
      if (/^#[0-9a-f]{8}$/i.test(s)) return s.slice(3).toUpperCase(); // AARRGGBB
      if (/^[0-9a-f]{6}$/i.test(s)) return s.toUpperCase();
      if (/^[0-9a-f]{8}$/i.test(s)) return s.slice(2).toUpperCase();  // AARRGGBB
      var m = s.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
      if (m) return hex2(+m[1]) + hex2(+m[2]) + hex2(+m[3]);
      return null;
    }
    if (typeof c === 'object') {
      var auto = tryCall(c, ['isAutoColor']);
      if (auto === true) return null;
      var got = tryCall(c, ['get', 'getRGB', 'getColor']);
      if (got !== undefined && got !== c) {
        var h = colorHex(got);
        if (h) return h;
      }
      var rgb = tryCall(c, ['rgb', 'value', 'color', 'private']);
      if (rgb !== undefined && rgb !== c) {
        var h2 = colorHex(rgb);
        if (h2) return h2;
      }
      var rr = toNum(c.r), gg = toNum(c.g), bb = toNum(c.b);
      if (rr !== null && gg !== null && bb !== null) return hex2(rr) + hex2(gg) + hex2(bb);
      return null;
    }
    if (typeof c === 'number' && isFinite(c)) {
      var n = c >>> 0;
      if (n > 0xFFFFFF) return hex2((n >> 16) & 255) + hex2((n >> 8) & 255) + hex2(n & 255); // AARRGGBB
      // WPS 内部常见 COLORREF（BBGGRR）
      return hex2(n & 255) + hex2((n >> 8) & 255) + hex2((n >> 16) & 255);
    }
    return null;
  }

  var BORDER_MAP = {
    blsNone: null,
    blsThin: 'thin', blsMedium: 'medium', blsThick: 'thick',
    blsHair: 'hair', blsDotted: 'dotted', blsDashed: 'dashed',
    blsDouble: 'double', blsDashDot: 'dashDot', blsDashDotDot: 'dashDotDot',
    blsMediumDashed: 'mediumDashed', blsMediumDashDot: 'mediumDashDot',
    blsMediumDashDotDot: 'mediumDashDotDot', blsSlantedDashDot: 'slantDashDot'
  };

  var PATTERN_MAP = {
    eftPatternNone: 0,
    eftPatternSolid: 1,
    eftPatternGray50: 2, eftPatternGray75: 3, eftPatternGray25: 4,
    eftPatternGray125: 17, eftPatternDarkHorizontal: 5, eftPatternDarkVertical: 6,
    eftPatternDarkDown: 7, eftPatternDarkUp: 8, eftPatternDarkGrid: 9,
    eftPatternDarkTrellis: 10, eftPatternLightHorizontal: 11, eftPatternLightVertical: 12,
    eftPatternLightDown: 13, eftPatternLightUp: 14, eftPatternLightGrid: 15,
    eftPatternLightTrellis: 16
  };

  function patternName(type) {
    var n = PATTERN_MAP[String(type)];
    if (n === undefined) return null;
    return ['none', 'solid', 'gray50', 'gray75', 'gray25', 'gray125', 'darkHorizontal', 'darkVertical',
      'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal', 'lightVertical',
      'lightDown', 'lightUp', 'lightGrid', 'lightTrellis'][n];
  }

  function borderStyle(v) {
    var s = String(v == null ? '' : v);
    if (!s || /^(blsNone|none|0)$/i.test(s)) return null;
    if (BORDER_MAP[s] !== undefined) return BORDER_MAP[s];
    var low = s.toLowerCase();
    if (low.indexOf('mediumdashdotdot') >= 0) return 'mediumDashDotDot';
    if (low.indexOf('mediumdashdot') >= 0) return 'mediumDashDot';
    if (low.indexOf('mediumdashed') >= 0) return 'mediumDashed';
    if (low.indexOf('medium') >= 0) return 'medium';
    if (low.indexOf('thick') >= 0) return 'thick';
    if (low.indexOf('hair') >= 0) return 'hair';
    if (low.indexOf('double') >= 0) return 'double';
    if (low.indexOf('dashdotdot') >= 0) return 'dashDotDot';
    if (low.indexOf('dashdot') >= 0) return 'dashDot';
    if (low.indexOf('dashed') >= 0) return 'dashed';
    if (low.indexOf('dotted') >= 0) return 'dotted';
    return 'thin';
  }

  function underlineStyle(v) {
    var s = String(v == null ? '' : v);
    if (!s || /ulsNone/i.test(s) || s === '0' || /false/i.test(s)) return null;
    if (/DoubleAccounting/i.test(s)) return 'doubleAccounting';
    if (/SingleAccounting/i.test(s)) return 'singleAccounting';
    if (/Double/i.test(s)) return 'double';
    return 'single';
  }

  function hAlign(v) {
    var s = String(v == null ? '' : v);
    if (/haCenter/i.test(s) || /haCAS/i.test(s)) return /haCAS/i.test(s) ? 'centerContinuous' : 'center';
    if (/haRight/i.test(s)) return 'right';
    if (/haLeft/i.test(s)) return 'left';
    if (/haJustify/i.test(s)) return 'justify';
    if (/haDistributed/i.test(s)) return 'distributed';
    if (/haFill/i.test(s)) return 'fill';
    return null;
  }

  function vAlign(v) {
    var s = String(v == null ? '' : v);
    if (/vaCenter|vaMiddle/i.test(s)) return 'center';
    if (/vaTop/i.test(s)) return 'top';
    if (/vaBottom/i.test(s)) return 'bottom';
    if (/vaJustify/i.test(s)) return 'justify';
    return null;
  }

  /* ============================================================
   * 金山文档 / WPS 365 数据模型
   * ============================================================ */
  function getSheetObjects() {
    try {
      var sheets = window.APP && window.APP.workbook && window.APP.workbook._worksheets && window.APP.workbook._worksheets._sheets;
      if (Array.isArray(sheets) && sheets.length) return sheets;
    } catch (e) {}
    // 兜底：在 window 上搜索形状相同的 workbook 对象（应对引擎版本差异）
    try {
      for (var k in window) {
        try {
          var o = window[k];
          if (o && o.workbook && o.workbook._worksheets && Array.isArray(o.workbook._worksheets._sheets)) {
            return o.workbook._worksheets._sheets;
          }
        } catch (e) {}
      }
    } catch (e) {}
    return null;
  }

  function sheetName(ws, idx) {
    try {
      var n = ws.sheetData && ws.sheetData.getName && ws.sheetData.getName();
      if (n) return String(n);
    } catch (e) {}
    try {
      var n2 = ws.getName && ws.getName();
      if (n2) return String(n2);
    } catch (e) {}
    try {
      var n3 = ws._coreObject && ws._coreObject.name;
      if (n3 && !/^WorksheetObject/.test(n3)) return String(n3);
    } catch (e) {}
    return 'Sheet' + (idx + 1);
  }

  /* ---------- 单元格取值（str / num / bool / err / 其它私有字段） ---------- */
  function cellText(v) {
    if (v === null || v === undefined) return '';
    var p = v && v.private ? v.private : v;
    if (typeof p === 'string') return p;
    if (typeof p !== 'object') return String(p);
    if (p.str !== undefined && p.str !== null) return String(p.str);
    if (p.num !== undefined && p.num !== null) return String(p.num);
    if (p.value !== undefined && p.value !== null && typeof p.value !== 'object') return String(p.value);
    if (p.bool !== undefined && p.bool !== null) return String(p.bool);
    if (p.err !== undefined && p.err !== null) return String(p.err);
    for (var i = 0; i < Object.keys(p).length; i++) {
      var key = Object.keys(p)[i];
      if (key === 'tokenMajorType' || key === 'isSqLeading') continue;
      var x = p[key];
      if (typeof x === 'string' || typeof x === 'number' || typeof x === 'boolean') return String(x);
    }
    return '';
  }

  function getCellText(ws, r, c) {
    try {
      return cellText(ws.getCell(r, c).getValue());
    } catch (e) {
      return '';
    }
  }

  /* ---------- 有效范围 ---------- */
  function usedBounds(ws, capRows, capCols) {
    var lastRow = 0, lastCol = 0;
    try {
      var gc = ws.sheetData.private.gridCells;
      lastRow = gc.getLastRow();
      lastCol = gc.calcLastCol();
    } catch (e) {}
    lastRow = Math.min(capRows - 1, lastRow | 0);
    lastCol = Math.min(capCols - 1, lastCol | 0);
    return { rows: Math.max(lastRow, 0), cols: Math.max(lastCol, 0) };
  }

  /* ---------- WPS：带类型的取值 ---------- */
  function wpsCellValue(cell, ws, r, c) {
    if (!cell) return null;
    var v;
    try { v = cell.getValue(); } catch (e) { return null; }
    if (v === null || v === undefined) return null;
    if (typeof v === 'number') return { v: v, t: 'n' };
    if (typeof v === 'boolean') return { v: v, t: 'b' };
    if (typeof v === 'string') return v === '' ? null : { v: v, t: 's' };
    var p = v.private && typeof v.private === 'object' ? v.private : v;
    if (p && typeof p === 'object') {
      if (p.str !== undefined && p.str !== null && String(p.str) !== '') return { v: String(p.str), t: 's' };
      if (typeof p.num === 'number' && isFinite(p.num)) return { v: p.num, t: 'n' };
      if (typeof p.num === 'string' && p.num !== '' && isFinite(Number(p.num))) return { v: Number(p.num), t: 'n' };
      if (p.bool !== undefined && p.bool !== null) return { v: !!p.bool, t: 'b' };
      if (p.err !== undefined && p.err !== null) return { v: String(p.err), t: 's' };
    }
    var prim;
    try { prim = v.getValue ? v.getValue() : null; } catch (e) {}
    if (prim !== undefined && prim !== null && typeof prim !== 'object') {
      if (typeof prim === 'number') return { v: prim, t: 'n' };
      if (typeof prim === 'boolean') return { v: prim, t: 'b' };
      if (String(prim) !== '') return { v: String(prim), t: 's' };
    }
    var txt = cellText(v);
    return txt === '' ? null : { v: txt, t: 's' };
  }

  /* ---------- WPS：XF 样式对象 ---------- */
  function wpsXf(ws, r, c) {
    // 优先 getAppliedXf：它会把条件格式、表格样式也算进去，导出的是"看到的"颜色
    try {
      if (ws.sheetData && ws.sheetData.getAppliedXf) {
        var applied = ws.sheetData.getAppliedXf(r, c);
        if (applied) return applied;
      }
    } catch (e) {}
    try {
      if (ws.sheetData && ws.sheetData.getXf) return ws.sheetData.getXf(r, c);
    } catch (e) {}
    // 兜底：先拿 ixf 索引，再去 workbook 的 XF 表取
    try {
      if (ws.sheetData && ws.sheetData.getIxf && window.APP && window.APP.getActiveBook) {
        var ixf = ws.sheetData.getIxf(r, c);
        var bd = window.APP.getActiveBook().bookData;
        if (bd && bd.getXf && typeof ixf === 'number' && ixf >= 0) return bd.getXf(ixf);
      }
    } catch (e) {}
    try {
      var cell = ws.getCell(r, c);
      if (cell) {
        if (cell.getXf) return cell.getXf();
        if (cell.getCellStyle) return cell.getCellStyle();
        if (cell.style) return cell.style;
      }
    } catch (e) {}
    return null;
  }

  function wpsFont(raw) {
    if (!raw) return null;
    var f = {};
    var name = tryCall(raw, ['getName', 'name']);
    if (name) f.name = String(name);
    var dy = toNum(tryCall(raw, ['getDyHeight', 'dyHeight']));
    if (dy !== null && dy > 0) f.size = Math.round((dy / 20) * 100) / 100;
    var bls = tryCall(raw, ['getBls', 'bls']);
    if (bls !== undefined) f.bold = toBool(bls);
    var it = tryCall(raw, ['getItalic', 'italic']);
    if (it !== undefined) f.italic = toBool(it);
    var ul = underlineStyle(tryCall(raw, ['getUls', 'uls']));
    if (ul) f.underline = ul;
    var strike = tryCall(raw, ['getStrikeout', 'strikeout']);
    if (strike !== undefined) f.strike = toBool(strike);
    var color = colorHex(tryCall(raw, ['getColor', 'color']));
    if (color && color !== '000000') f.color = color;
    var sss = String(tryCall(raw, ['getSss', 'sss']) || '');
    if (/Super/i.test(sss)) f.vertAlign = 'superscript';
    else if (/Sub/i.test(sss)) f.vertAlign = 'subscript';
    return f;
  }

  function wpsFill(raw) {
    if (!raw) return null;
    var type = tryCall(raw, ['getType', 'type']);
    var tname = typeof type === 'number' ? (type === 0 ? 'none' : type === 1 ? 'solid' : String(type)) : String(type || '');
    if (!tname || /none/i.test(tname) || tname === '0') return null;
    var back = tryCall(raw, ['getBack', 'back']);
    var fore = tryCall(raw, ['getFore', 'fore']);
    var bg = colorHex(back);
    var fg = colorHex(fore);
    if (/solid/i.test(tname) || tname === '1') {
      return bg && bg !== 'FFFFFF' ? { pattern: 'solid', fg: bg } : null;
    }
    var pname = patternName(tname);
    if (!pname || pname === 'none') return null;
    return { pattern: pname, fg: fg && fg !== 'FFFFFF' ? fg : null, bg: bg };
  }

  function wpsBorder(xf) {
    var b = {};
    var sides = [['Top', 'top'], ['Left', 'left'], ['Right', 'right'], ['Bottom', 'bottom']];
    for (var i = 0; i < sides.length; i++) {
      var cap = sides[i][0], key = sides[i][1];
      var dg = tryCall(xf, ['getDg' + cap, 'dg' + cap]);
      var st = borderStyle(dg);
      if (!st) continue;
      var clr = colorHex(tryCall(xf, ['getClr' + cap, 'clr' + cap]));
      b[key] = { style: st, color: clr || '000000' };
    }
    return Object.keys(b).length ? b : null;
  }

  function wpsStyle(xf) {
    if (!xf) return null;
    var st = {};
    var f = wpsFont(tryCall(xf, ['getFont', 'font']));
    if (f && Object.keys(f).length) st.font = f;
    var fill = wpsFill(tryCall(xf, ['getFill', 'fill']));
    if (fill) st.fill = fill;
    var border = wpsBorder(xf);
    if (border) st.border = border;
    var al = {};
    var h = hAlign(tryCall(xf, ['getAlcH', 'alcH', 'alignH']));
    if (h) al.horizontal = h;
    var v = vAlign(tryCall(xf, ['getAlcV', 'alcV', 'alignV']));
    if (v) al.vertical = v;
    var wrap = tryCall(xf, ['getWrap', 'getWrapText', 'fWrap', 'wrapText']);
    if (wrap !== undefined) al.wrapText = toBool(wrap);
    var indent = toNum(tryCall(xf, ['getIndent', 'indent', 'cIndent']));
    if (indent) al.indent = Math.max(0, Math.min(250, Math.round(indent)));
    var rot = toNum(tryCall(xf, ['getTextRotation', 'getTrot', 'trot']));
    if (rot) al.textRotation = rot;
    if (Object.keys(al).length) st.align = al;
    var nf = tryCall(xf, ['getNumfmt', 'getNumFmt', 'numfmt', 'numFmt', 'pNumFmt']);
    if (typeof nf === 'string' && nf && !/^general$/i.test(nf)) st.numFmt = nf;
    else if (nf && typeof nf === 'object') {
      var code = tryCall(nf, ['formatCode', 'code', 'value']);
      if (typeof code === 'string' && code && !/^general$/i.test(code)) st.numFmt = code;
    }
    return st;
  }

  function wpsNormalStyle(ws) {
    try {
      if (ws.sheetData && ws.sheetData.getNormalXf) return wpsStyle(ws.sheetData.getNormalXf());
    } catch (e) {}
    try {
      if (window.APP && window.APP.getActiveBook) {
        var bd = window.APP.getActiveBook().bookData;
        if (bd && bd.getXf) return wpsStyle(bd.getXf(0));
      }
    } catch (e) {}
    return null;
  }

  function wpsMerges(ws, maxR, maxC) {
    var out = [];
    var seen = {};
    function add(rc) {
      if (!rc) return;
      var r1 = toNum(rc.rowFrom !== undefined ? rc.rowFrom : rc.startRowIndex);
      var r2 = toNum(rc.rowTo !== undefined ? rc.rowTo : rc.endRowIndex);
      var c1 = toNum(rc.colFrom !== undefined ? rc.colFrom : rc.startColIndex);
      var c2 = toNum(rc.colTo !== undefined ? rc.colTo : rc.endColIndex);
      if (r1 === null || r2 === null || c1 === null || c2 === null) return;
      if (r1 === r2 && c1 === c2) return;
      if (r1 > maxR || c1 > maxC) return;
      var key = r1 + ',' + c1 + ',' + r2 + ',' + c2;
      if (seen[key]) return;
      seen[key] = 1;
      out.push([r1, c1, Math.min(r2, maxR), Math.min(c2, maxC)]);
    }
    // 1) mergeCells.find(大矩形) —— 一次性拿到全部合并区
    try {
      var mc = ws.sheetData && ws.sheetData.private && ws.sheetData.private.mergeCells;
      if (mc && mc.find) {
        var all = mc.find({ rowFrom: 0, rowTo: Math.max(maxR, 0), colFrom: 0, colTo: Math.max(maxC, 0) });
        if (Array.isArray(all)) for (var i = 0; i < all.length; i++) add(all[i]);
        if (out.length) return out;
      }
    } catch (e) {}
    // 2) 逐格查询（限制规模，避免超大表卡死）
    if ((maxR + 1) * (maxC + 1) > 400000) return out;
    try {
      for (var r = 0; r <= maxR; r++) {
        for (var c = 0; c <= maxC; c++) {
          var list = ws.sheetData.getMergeCells(r, c);
          if (list && list.length) {
            for (var j = 0; j < list.length; j++) {
              var m = list[j];
              if (m && m.rowFrom === r && m.colFrom === c) add(m);
            }
          }
        }
      }
    } catch (e) {}
    return out;
  }

  function wpsColWidth(ws, c) {
    try {
      if (ws.sheetData && ws.sheetData.getColWidth) {
        var v = ws.sheetData.getColWidth(c);
        // WPS 内部单位是 twips（1px = 15twips），转成像素
        if (typeof v === 'number' && isFinite(v) && v > 0) return v / 15;
      }
    } catch (e) {}
    try {
      if (ws.getColWidth) {
        var v2 = ws.getColWidth(c);
        if (typeof v2 === 'number' && isFinite(v2) && v2 > 0) return v2 / 15;
      }
    } catch (e) {}
    return null;
  }

  function wpsRowHeight(ws, r) {
    try {
      if (ws.sheetData && ws.sheetData.getRowHeight) {
        var v = ws.sheetData.getRowHeight(r);
        // 同上：twips -> 像素
        if (typeof v === 'number' && isFinite(v) && v > 0) return v / 15;
      }
    } catch (e) {}
    try {
      if (ws.getRowHeight) {
        var v2 = ws.getRowHeight(r);
        if (typeof v2 === 'number' && isFinite(v2) && v2 > 0) return v2 / 15;
      }
    } catch (e) {}
    return null;
  }

  /* ---------- WPS：单元格内嵌图片（DISPIMG） ---------- */
  var wpsCellImageShapeCache = null;

  function wpsEmbeddedImageInfo(ws, r, c) {
    try {
      if (!ws.sheetData || !ws.sheetData.getEmbeddedCellInfo) return null;
      var info = ws.sheetData.getEmbeddedCellInfo(r, c);
      if (!info || !info.shapeName) return null;
      return { shapeName: String(info.shapeName), scaleMode: info.scaleMode };
    } catch (e) {}
    return null;
  }

  function wpsShapeByName(name) {
    if (!wpsCellImageShapeCache) {
      wpsCellImageShapeCache = {};
      try {
        var bk = window.APP && window.APP.getActiveBook ? window.APP.getActiveBook() : window.APP.workbook;
        var layer = bk && bk.bookData && bk.bookData.private && bk.bookData.private.cellImgShapeLayer;
        var n = layer && layer.getChildCount ? layer.getChildCount() : 0;
        for (var i = 0; i < n; i++) {
          var ch = layer.getChildAt(i);
          var nm = ch && ch.private && ch.private.name;
          if (nm) wpsCellImageShapeCache[nm] = ch;
        }
      } catch (e) {}
    }
    return wpsCellImageShapeCache[name] || null;
  }

  function wpsShapeSha1(shape) {
    try {
      var id = String(shape.getShapeId ? shape.getShapeId() : shape.private.shapeId);
      var bk = window.APP && window.APP.getActiveBook ? window.APP.getActiveBook() : window.APP.workbook;
      var sch = (bk && bk.shapeScheduler) || (window.APP.workbook && window.APP.workbook.shapeScheduler);
      if (!sch) return null;
      var m = sch.shapeIdMapSha1;
      if (m && typeof m.get === 'function') return m.get(id) || null;
      if (m) return m[id] || null;
    } catch (e) {}
    return null;
  }

  function blobToPngBase64(blob) {
    return new Promise(function (resolve, reject) {
      function fromSource(source, w, h) {
        try {
          var canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          var ctx = canvas.getContext('2d');
          ctx.drawImage(source, 0, 0);
          var dataUrl = canvas.toDataURL('image/png');
          resolve({ b64: String(dataUrl).split(',')[1] || null, width: w, height: h });
        } catch (e) {
          reject(e);
        }
      }
      function fallback() {
        var url = URL.createObjectURL(blob);
        var img = new Image();
        img.onload = function () {
          fromSource(img, img.naturalWidth || img.width, img.naturalHeight || img.height);
          URL.revokeObjectURL(url);
        };
        img.onerror = function (e) {
          URL.revokeObjectURL(url);
          reject(e);
        };
        img.src = url;
      }
      if (typeof createImageBitmap === 'function') {
        createImageBitmap(blob).then(function (bmp) {
          fromSource(bmp, bmp.width, bmp.height);
        }).catch(function () { fallback(); });
      } else {
        fallback();
      }
    });
  }

  function wpsResolveCellImage(desc) {
    function attempt(n) {
      return Promise.resolve().then(function () {
        wpsCellImageShapeCache = null;
        var shape = wpsShapeByName(desc.shapeName);
        var sha1 = shape ? wpsShapeSha1(shape) : null;
        if (!shape || !sha1) {
          if (n < 10) {
            return new Promise(function (r) { setTimeout(r, 400); }).then(function () { return attempt(n + 1); });
          }
          return null;
        }
        var app = window.APP || {};
        var mgr = (app.workbook && app.workbook.application && app.workbook.application._imageManager) ||
          (app.application && app.application._imageManager) ||
          app._imageManager;
        if (!mgr || !mgr.getImageUrl) return null;
        return Promise.resolve(mgr.getImageUrl(sha1)).then(function (url) {
          if (!url) return null;
          return fetch(url).then(function (resp) {
            if (!resp.ok) throw new Error('HTTP ' + resp.status);
            return resp.blob();
          }).then(blobToPngBase64).then(function (img) {
            if (!img || !img.b64) return null;
            return { key: String(sha1), ext: 'png', base64: img.b64, width: img.width, height: img.height };
          });
        });
      });
    }
    return attempt(0).catch(function () { return null; });
  }

  /* ============================================================
   * 腾讯文档在线表格数据模型
   * ============================================================ */
  function getTencentSheetObjects() {
    try {
      var app = window.SpreadsheetApp;
      var wm = app && app.workbook && app.workbook.worksheetManager;
      if (wm) {
        var list = null;
        try { list = wm.getSheetList ? wm.getSheetList() : null; } catch (e) {}
        if (!Array.isArray(list) || !list.length) list = wm.sheetList;
        if (Array.isArray(list) && list.length) return list;
      }
    } catch (e) {}
    // 兜底：在 window 上搜索带 worksheetManager 的对象（应对引擎版本差异）
    try {
      for (var k in window) {
        try {
          var o = window[k];
          var wm2 = o && o.workbook && o.workbook.worksheetManager;
          if (wm2) {
            var l2 = null;
            try { l2 = wm2.getSheetList ? wm2.getSheetList() : null; } catch (e) {}
            if (!Array.isArray(l2) || !l2.length) l2 = wm2.sheetList;
            if (Array.isArray(l2) && l2.length) return l2;
          }
        } catch (e) {}
      }
    } catch (e) {}
    return null;
  }

  function tencentSheetName(ws, idx) {
    try {
      var n = ws.getSheetName && ws.getSheetName();
      if (n) return String(n);
    } catch (e) {}
    try {
      var n2 = ws._AnT;
      if (n2) return String(n2);
    } catch (e) {}
    return 'Sheet' + (idx + 1);
  }

  /* 腾讯文档单元格的底层值（不做格式化） */
  function tencentRawValue(cell) {
    if (!cell) return '';
    var v = cell.value;
    if (v === null || v === undefined) return '';
    if (typeof v === 'object') {
      if (v.text !== undefined && v.text !== null) return String(v.text);
      if (v.value !== undefined && v.value !== null && typeof v.value !== 'object') return String(v.value);
      return '';
    }
    return String(v);
  }

  /* 腾讯文档单元格的显示值（日期、百分比等按表格显示格式导出） */
  function tencentCellText(ws, r, c) {
    try {
      var cell = ws.getCellDataAtPosition(r, c);
      if (!cell) return '';
      var fv = cell.formattedValue;
      if (fv && fv.value !== undefined && fv.value !== null) return String(fv.value);
      return tencentRawValue(cell);
    } catch (e) {
      return '';
    }
  }

  function tencentUsedBounds(ws, capRows, capCols) {
    var lastRow = -1, lastCol = -1, hasRange = false;
    try {
      var ur = ws.cellDataGrid && ws.cellDataGrid.usedRange;
      if (ur) {
        hasRange = true;
        lastRow = ur.endRowIndex;
        lastCol = ur.endColIndex;
      }
    } catch (e) {}
    if (hasRange) {
      if (lastRow < 0 || lastCol < 0) return { rows: 0, cols: 0 };
    } else {
      try { lastRow = ws.getRowCount() - 1; } catch (e) { lastRow = 0; }
      try { lastCol = ws.getColCount() - 1; } catch (e) { lastCol = 0; }
    }
    lastRow = Math.min(capRows - 1, Math.max(0, lastRow | 0));
    lastCol = Math.min(capCols - 1, Math.max(0, lastCol | 0));
    return { rows: lastRow, cols: lastCol };
  }

  /* 腾讯文档：带类型的取值 */
  function tencentCellValue(cell, ws, r, c) {
    if (!cell) return null;
    var raw;
    try { raw = cell.getValue ? cell.getValue() : cell.value; } catch (e) { raw = cell.value; }
    if (raw === undefined || raw === null) raw = cell.value;
    if (raw && typeof raw === 'object') {
      if (raw.formulaResult && raw.formulaResult.value !== undefined && raw.formulaResult.value !== null && typeof raw.formulaResult.value !== 'object') {
        raw = raw.formulaResult.value;
      } else if (Array.isArray(raw.r)) {
        raw = raw.r.map(function (x) {
          if (x === null || x === undefined) return '';
          if (typeof x === 'object') return x.t !== undefined ? String(x.t) : (x.text !== undefined ? String(x.text) : '');
          return String(x);
        }).join('');
      } else if (raw.text !== undefined && raw.text !== null) {
        raw = raw.text;
      } else if (raw.value !== undefined && raw.value !== null && typeof raw.value !== 'object') {
        raw = raw.value;
      } else {
        return null;
      }
    }
    if (typeof raw === 'number') return isFinite(raw) ? { v: raw, t: 'n' } : null;
    if (typeof raw === 'boolean') return { v: raw, t: 'b' };
    var s = raw === null || raw === undefined ? '' : String(raw);
    return s === '' ? null : { v: s, t: 's' };
  }

  /* 腾讯文档：cell.style -> 统一格式对象 */
  function tencentStyleFromCell(cell) {
    var st = cell && cell.style;
    if (!st) return null;
    var out = {};

    var f = st.font || st.textFormat || null;
    if (f) {
      var font = {};
      if (f.name || f.fontName) font.name = String(f.name || f.fontName);
      var sz = toNum(f.sz !== undefined ? f.sz : (f.size !== undefined ? f.size : f.fontSize));
      if (sz) font.size = sz;
      if (f.b !== undefined || f.bold !== undefined) font.bold = toBool(f.b !== undefined ? f.b : f.bold);
      if (f.i !== undefined || f.italic !== undefined) font.italic = toBool(f.i !== undefined ? f.i : f.italic);
      var u = f.u !== undefined ? f.u : f.underline;
      if (u !== undefined) { var ul = underlineStyle(u); if (ul) font.underline = ul; else if (u) font.underline = 'single'; }
      var strike = f.strike !== undefined ? f.strike : f.strikeout;
      if (strike !== undefined) font.strike = toBool(strike);
      var fc = colorHex((f.color && f.color.rgb) || f.color || f.fontColor);
      if (fc && fc !== '000000') font.color = fc;
      if (Object.keys(font).length) out.font = font;
    }

    var fill = st.fill;
    if (fill) {
      var fhex = null;
      if (fill.fgColor && fill.fgColor.rgb) fhex = colorHex(fill.fgColor.rgb);
      if (!fhex && fill.bgColor && fill.bgColor.rgb) fhex = colorHex(fill.bgColor.rgb);
      if (!fhex && typeof fill.key === 'string') {
        var m = fill.key.match(/-([0-9A-Fa-f]{8})/);
        if (m) fhex = colorHex(m[1]);
      }
      if (!fhex && typeof fill.color === 'string') fhex = colorHex(fill.color);
      if (fhex && fhex !== 'FFFFFF') out.fill = { pattern: 'solid', fg: fhex };
    }

    var a = st.alignment;
    if (a) {
      var al = {};
      var hm = { 1: 'left', 2: 'center', 3: 'general', 4: 'right', 5: 'justify' };
      var vm = { 1: 'top', 2: 'center', 3: 'bottom' };
      if (a.horizontal !== undefined) {
        if (typeof a.horizontal === 'number') { if (hm[a.horizontal] && hm[a.horizontal] !== 'general') al.horizontal = hm[a.horizontal]; }
        else { var h2 = hAlign(a.horizontal); if (h2) al.horizontal = h2; }
      }
      if (a.vertical !== undefined) {
        if (typeof a.vertical === 'number') { if (vm[a.vertical]) al.vertical = vm[a.vertical]; }
        else { var v2 = vAlign(a.vertical); if (v2) al.vertical = v2; }
      }
      if (a.wrapText) al.wrapText = true;
      var ind = toNum(a.indent);
      if (ind) al.indent = Math.max(0, Math.min(250, Math.round(ind)));
      if (Object.keys(al).length) out.align = al;
    }

    var b = st.border;
    if (b) {
      var bd = {};
      ['top', 'right', 'bottom', 'left'].forEach(function (side) {
        var s = b[side];
        if (!s) return;
        var bst = null;
        var sv = s.style !== undefined ? s.style : (s.lineStyle !== undefined ? s.lineStyle : s.width);
        if (typeof sv === 'number') bst = sv >= 2 ? 'medium' : 'thin';
        else bst = borderStyle(sv) || 'thin';
        if (!bst) return;
        bd[side] = { style: bst, color: colorHex(s.color && s.color.rgb) || '000000' };
      });
      if (Object.keys(bd).length) out.border = bd;
    }

    var nf = st.numberFormat;
    if (typeof nf === 'string' && nf && !/^general$/i.test(nf)) out.numFmt = nf;
    else if (nf && typeof nf === 'object') {
      var code = nf.formatCode || nf.code || nf.value;
      if (typeof code === 'string' && code && !/^general$/i.test(code)) out.numFmt = code;
    }

    return Object.keys(out).length ? out : null;
  }

  function tencentMerges(ws, maxR, maxC) {
    var out = [];
    var seen = {};
    var cells = Math.min((maxR + 1) * (maxC + 1), 400000);
    if (cells >= 400000) return out;
    try {
      for (var r = 0; r <= maxR; r++) {
        for (var c = 0; c <= maxC; c++) {
          var cell = ws.getCellDataAtPosition(r, c);
          if (!cell || !cell.getMergeReference) continue;
          var m = null;
          try { m = cell.getMergeReference(); } catch (e) { continue; }
          if (!m) continue;
          var r1 = toNum(m.startRowIndex), r2 = toNum(m.endRowIndex);
          var c1 = toNum(m.startColIndex), c2 = toNum(m.endColIndex);
          if (r1 === null || c1 === null || r2 === null || c2 === null) continue;
          if (r1 !== r || c1 !== c) continue;
          if (r1 === r2 && c1 === c2) continue;
          var key = r1 + ',' + c1 + ',' + r2 + ',' + c2;
          if (seen[key]) continue;
          seen[key] = 1;
          out.push([r1, c1, Math.min(r2, maxR), Math.min(c2, maxC)]);
        }
      }
    } catch (e) {}
    return out;
  }

  function tencentColWidth(ws, c) {
    var names = ['getColWidth', 'getColumnWidth', 'getColWidthByIndex'];
    for (var i = 0; i < names.length; i++) {
      try {
        if (ws[names[i]]) {
          var v = ws[names[i]](c);
          if (typeof v === 'number' && isFinite(v) && v > 0) return v;
        }
      } catch (e) {}
    }
    try {
      var g = ws.cellDataGrid;
      if (g && g.getColWidth) {
        var v2 = g.getColWidth(c);
        if (typeof v2 === 'number' && isFinite(v2) && v2 > 0) return v2;
      }
    } catch (e) {}
    return null;
  }

  function tencentRowHeight(ws, r) {
    var names = ['getRowHeight', 'getRowsHeight'];
    for (var i = 0; i < names.length; i++) {
      try {
        if (ws[names[i]]) {
          var v = ws[names[i]](r);
          if (typeof v === 'number' && isFinite(v) && v > 0) return v;
        }
      } catch (e) {}
    }
    try {
      var g = ws.cellDataGrid;
      if (g && g.getRowHeight) {
        var v2 = g.getRowHeight(r);
        if (typeof v2 === 'number' && isFinite(v2) && v2 > 0) return v2;
      }
    } catch (e) {}
    return null;
  }

  /* ============================================================
   * 轻量 XLSX 生成器（不依赖任何第三方库）
   *  - ZIP（store，无压缩）
   *  - styles.xml：字体 / 颜色 / 填充 / 边框 / 对齐 / 数字格式
   *  - 合并单元格 / 行高 / 列宽 / 多工作表
   * ============================================================ */
  var XLSX_WRITER = (function () {
    /* ---------- UTF-8 ---------- */
    function utf8Bytes(str) {
      str = String(str == null ? '' : str);
      if (typeof TextEncoder !== 'undefined') {
        try { return new TextEncoder().encode(str); } catch (e) {}
      }
      var out = [];
      for (var i = 0; i < str.length; i++) {
        var c = str.charCodeAt(i);
        if (c < 0x80) out.push(c);
        else if (c < 0x800) out.push(0xc0 | (c >> 6), 0x80 | (c & 63));
        else if (c >= 0xd800 && c <= 0xdbff && i + 1 < str.length) {
          var c2 = str.charCodeAt(++i);
          var cp = 0x10000 + ((c - 0xd800) << 10) + (c2 - 0xdc00);
          out.push(0xf0 | (cp >> 18), 0x80 | ((cp >> 12) & 63), 0x80 | ((cp >> 6) & 63), 0x80 | (cp & 63));
        } else {
          out.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
        }
      }
      return new Uint8Array(out);
    }

    /* ---------- 字节缓冲 ---------- */
    function ByteBuf(cap) {
      this.buf = new Uint8Array(cap || 65536);
      this.len = 0;
    }
    ByteBuf.prototype.ensure = function (n) {
      var need = this.len + n;
      if (need <= this.buf.length) return;
      var cap = this.buf.length || 1;
      while (cap < need) cap *= 2;
      var nb = new Uint8Array(cap);
      nb.set(this.buf.subarray(0, this.len));
      this.buf = nb;
    };
    ByteBuf.prototype.bytes = function (arr) {
      this.ensure(arr.length);
      this.buf.set(arr, this.len);
      this.len += arr.length;
    };
    ByteBuf.prototype.u16 = function (v) {
      this.ensure(2);
      this.buf[this.len++] = v & 255;
      this.buf[this.len++] = (v >>> 8) & 255;
    };
    ByteBuf.prototype.u32 = function (v) {
      this.ensure(4);
      this.buf[this.len++] = v & 255;
      this.buf[this.len++] = (v >>> 8) & 255;
      this.buf[this.len++] = (v >>> 16) & 255;
      this.buf[this.len++] = (v >>> 24) & 255;
    };
    ByteBuf.prototype.result = function () { return this.buf.subarray(0, this.len); };

    /* ---------- CRC32 ---------- */
    var CRC_TABLE = (function () {
      var t = new Int32Array(256);
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
        t[n] = c;
      }
      return t;
    })();

    function crc32(bytes) {
      var c = -1;
      for (var i = 0; i < bytes.length; i++) c = (c >>> 8) ^ CRC_TABLE[(c ^ bytes[i]) & 255];
      return (c ^ -1) >>> 0;
    }

    /* ---------- ZIP（store） ---------- */
    function zipFiles(files) {
      var now = new Date();
      var dosTime = ((now.getHours() & 31) << 11) | ((now.getMinutes() & 63) << 5) | ((now.getSeconds() >> 1) & 31);
      var dosDate = (((now.getFullYear() - 1980) & 127) << 9) | (((now.getMonth() + 1) & 15) << 5) | (now.getDate() & 31);
      var out = new ByteBuf(1 << 16);
      var central = [];
      for (var i = 0; i < files.length; i++) {
        var f = files[i];
        var nameBytes = utf8Bytes(f.name);
        var crc = crc32(f.data);
        var size = f.data.length;
        var offset = out.len;
        out.u32(0x04034b50);
        out.u16(20);
        out.u16(0x0800); // UTF-8 文件名
        out.u16(0);      // store
        out.u16(dosTime);
        out.u16(dosDate);
        out.u32(crc);
        out.u32(size);
        out.u32(size);
        out.u16(nameBytes.length);
        out.u16(0);
        out.bytes(nameBytes);
        out.bytes(f.data);
        central.push({ nameBytes: nameBytes, crc: crc, size: size, offset: offset });
      }
      var cdStart = out.len;
      for (var j = 0; j < central.length; j++) {
        var c = central[j];
        out.u32(0x02014b50);
        out.u16(20);
        out.u16(20);
        out.u16(0x0800);
        out.u16(0);
        out.u16(dosTime);
        out.u16(dosDate);
        out.u32(c.crc);
        out.u32(c.size);
        out.u32(c.size);
        out.u16(c.nameBytes.length);
        out.u16(0);
        out.u16(0);
        out.u16(0);
        out.u16(0);
        out.u32(0);
        out.u32(c.offset);
        out.bytes(c.nameBytes);
      }
      var cdSize = out.len - cdStart;
      out.u32(0x06054b50);
      out.u16(0);
      out.u16(0);
      out.u16(central.length);
      out.u16(central.length);
      out.u32(cdSize);
      out.u32(cdStart);
      out.u16(0);
      return out.result();
    }

    function toBase64(bytes) {
      var chunk = 0x2000;
      var parts = [];
      for (var i = 0; i < bytes.length; i += chunk) {
        parts.push(String.fromCharCode.apply(null, bytes.subarray(i, Math.min(i + chunk, bytes.length))));
      }
      return btoa(parts.join(''));
    }

    /* ---------- XML 工具 ---------- */
    function esc(s) {
      return String(s == null ? '' : s)
        .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, ' ')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&apos;');
    }

    function colName(n) {
      var s = '';
      n = n + 1;
      while (n > 0) {
        var m = (n - 1) % 26;
        s = String.fromCharCode(65 + m) + s;
        n = Math.floor((n - 1) / 26);
      }
      return s;
    }

    function ref(r, c) { return colName(c) + (r + 1); }

    /* ---------- 样式表 ---------- */
    var BUILTIN_FMT = {
      'General': 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4,
      '0%': 9, '0.00%': 10, '0.00E+00': 11, '# ?/?': 12, '# ??/??': 13,
      'mm-dd-yy': 14, 'd-mmm-yy': 15, 'd-mmm': 16, 'mmm-yy': 17,
      'h:mm AM/PM': 18, 'h:mm:ss AM/PM': 19, 'h:mm': 20, 'h:mm:ss': 21,
      'm/d/yy h:mm': 22, '#,##0 ;(#,##0)': 37, '#,##0 ;[Red](#,##0)': 38,
      '#,##0.00;(#,##0.00)': 39, '#,##0.00;[Red](#,##0.00)': 40,
      'mm:ss': 45, '[h]:mm:ss': 46, 'mmss.0': 47, '##0.0E+0': 48, '@': 49
    };

    function defFont() { return { name: '等线', size: 11, bold: false, italic: false, underline: null, strike: false, color: null, vertAlign: null }; }

    function normFont(f, base) {
      base = base || defFont();
      f = f || {};
      var out = {
        name: f.name || base.name || '等线',
        size: f.size || base.size || 11,
        bold: !!f.bold,
        italic: !!f.italic,
        underline: f.underline || null,
        strike: !!f.strike,
        color: f.color || null,
        vertAlign: f.vertAlign || null
      };
      return out;
    }

    function fontKey(f) {
      return [f.name, f.size, f.bold ? 1 : 0, f.italic ? 1 : 0, f.underline || '', f.strike ? 1 : 0, f.color || '', f.vertAlign || ''].join('|');
    }

    function fillKey(f) {
      if (!f || !f.pattern || f.pattern === 'none') return 'none';
      return [f.pattern, f.fg || '', f.bg || ''].join('|');
    }

    function borderKey(b) {
      if (!b) return '';
      var parts = [];
      ['left', 'right', 'top', 'bottom'].forEach(function (s) {
        var x = b[s];
        parts.push(s + ':' + (x ? (x.style + ':' + (x.color || '')) : ''));
      });
      return parts.join('|');
    }

    function alignKey(a) {
      if (!a) return '';
      return [a.horizontal || '', a.vertical || '', a.wrapText ? 1 : 0, a.indent || 0, a.textRotation || 0].join('|');
    }

    function StyleBook(defaultStyle) {
      this.fonts = [];
      this.fontIndex = {};
      this.fills = [{ pattern: 'none' }, { pattern: 'gray125' }];
      this.fillIndex = { 'none': 0, 'gray125||': 1 };
      this.borders = [null];
      this.borderIndex = { '': 0 };
      this.numFmts = [];
      this.numFmtIndex = {};
      this.xfs = [];
      this.xfIndex = {};
      this.defaultStyle = defaultStyle || {};
      this.defaultFont = normFont(this.defaultStyle.font);
      this.defaultFill = this.defaultStyle.fill || null;
      this.defaultBorder = this.defaultStyle.border || null;
      this.defaultAlign = this.defaultStyle.align || null;
      this.defaultNumFmt = this.defaultStyle.numFmt || null;
      this.add(this.defaultStyle, true);
    }

    StyleBook.prototype.fontId = function (f) {
      var key = fontKey(f);
      if (this.fontIndex[key] !== undefined) return this.fontIndex[key];
      var id = this.fonts.length;
      this.fonts.push(f);
      this.fontIndex[key] = id;
      return id;
    };

    StyleBook.prototype.fillId = function (f) {
      if (!f || !f.pattern || f.pattern === 'none') return 0;
      var key = fillKey(f);
      if (this.fillIndex[key] !== undefined) return this.fillIndex[key];
      var id = this.fills.length;
      this.fills.push(f);
      this.fillIndex[key] = id;
      return id;
    };

    StyleBook.prototype.borderId = function (b) {
      var key = borderKey(b);
      if (this.borderIndex[key] !== undefined) return this.borderIndex[key];
      var id = this.borders.length;
      this.borders.push(b);
      this.borderIndex[key] = id;
      return id;
    };

    StyleBook.prototype.numFmtId = function (code) {
      if (!code || /^general$/i.test(code)) return 0;
      if (BUILTIN_FMT[code] !== undefined) return BUILTIN_FMT[code];
      if (this.numFmtIndex[code] !== undefined) return this.numFmtIndex[code];
      var id = 164 + this.numFmts.length;
      this.numFmts.push({ id: id, code: code });
      this.numFmtIndex[code] = id;
      return id;
    };

    StyleBook.prototype.add = function (style, isDefault) {
      var font = normFont(style && style.font, this.defaultFont);
      var fill = style && style.fill ? style.fill : null;
      var border = style && style.border ? style.border : null;
      var align = style && style.align ? style.align : null;
      var numFmt = style && style.numFmt ? style.numFmt : null;
      var fid = this.fontId(font);
      var flid = this.fillId(fill);
      var bid = this.borderId(border);
      var nid = this.numFmtId(numFmt);
      var xf = {
        fontId: isDefault ? 0 : fid,
        fillId: flid,
        borderId: bid,
        numFmtId: nid,
        align: align
      };
      var key = [xf.fontId, xf.fillId, xf.borderId, xf.numFmtId, alignKey(align)].join('~');
      if (isDefault) {
        // 确保默认 XF 永远在 0 号
        if (this.xfs.length === 0) {
          this.xfs.push(xf);
          this.xfIndex[key] = 0;
          return 0;
        }
      }
      if (this.xfIndex[key] !== undefined) return this.xfIndex[key];
      var id = this.xfs.length;
      this.xfs.push(xf);
      this.xfIndex[key] = id;
      return id;
    };

    StyleBook.prototype.idFor = function (style) {
      var key = [
        fontKey(normFont(style && style.font, this.defaultFont)),
        fillKey(style && style.fill),
        borderKey(style && style.border),
        (style && style.numFmt) || '',
        alignKey(style && style.align)
      ].join('~~');
      if (this._keyCache === undefined) this._keyCache = {};
      if (this._keyCache[key] !== undefined) return this._keyCache[key];
      var id = this.add(style, false);
      this._keyCache[key] = id;
      return id;
    };

    function colorXml(tag, hex) {
      return '<' + tag + ' rgb="FF' + hex + '"/>';
    }

    StyleBook.prototype.fontXml = function (f) {
      var x = '<font>';
      if (f.bold) x += '<b/>';
      if (f.italic) x += '<i/>';
      if (f.strike) x += '<strike/>';
      if (f.underline) x += '<u val="' + (f.underline === 'single' ? 'single' : f.underline) + '"/>';
      if (f.vertAlign) x += '<vertAlign val="' + f.vertAlign + '"/>';
      x += '<sz val="' + esc(f.size) + '"/>';
      if (f.color) x += colorXml('color', f.color);
      else x += colorXml('color', '000000');
      x += '<name val="' + esc(f.name) + '"/>';
      x += '<family val="2"/>';
      x += '</font>';
      return x;
    };

    StyleBook.prototype.fillXml = function (f) {
      if (!f || !f.pattern || f.pattern === 'none') return '<fill><patternFill patternType="none"/></fill>';
      if (f.pattern === 'gray125' && !f.fg && !f.bg) return '<fill><patternFill patternType="gray125"/></fill>';
      var x = '<fill><patternFill patternType="' + esc(f.pattern) + '">';
      if (f.fg) x += '<fgColor rgb="FF' + f.fg + '"/>';
      if (f.bg) x += '<bgColor rgb="FF' + f.bg + '"/>';
      else if (f.pattern === 'solid') x += '<bgColor indexed="64"/>';
      x += '</patternFill></fill>';
      return x;
    };

    StyleBook.prototype.borderXml = function (b) {
      function side(name, x) {
        if (!x) return '<' + name + '/>';
        return '<' + name + ' style="' + esc(x.style) + '"><color rgb="FF' + (x.color || '000000') + '"/></' + name + '>';
      }
      return '<border>' + side('left', b && b.left) + side('right', b && b.right) +
        side('top', b && b.top) + side('bottom', b && b.bottom) + '<diagonal/></border>';
    };

    StyleBook.prototype.toXml = function () {
      var self = this;
      var fonts = this.fonts.map(function (f) { return self.fontXml(f); }).join('');
      var fills = this.fills.map(function (f) { return self.fillXml(f); }).join('');
      var borders = this.borders.map(function (b) { return self.borderXml(b); }).join('');
      var xfs = this.xfs.map(function (xf) {
        var s = '<xf numFmtId="' + xf.numFmtId + '" fontId="' + xf.fontId + '" fillId="' + xf.fillId +
          '" borderId="' + xf.borderId + '" xfId="0"';
        if (xf.numFmtId) s += ' applyNumberFormat="1"';
        if (xf.fontId) s += ' applyFont="1"';
        if (xf.fillId) s += ' applyFill="1"';
        if (xf.borderId) s += ' applyBorder="1"';
        if (xf.align) {
          s += ' applyAlignment="1"><alignment';
          if (xf.align.horizontal) s += ' horizontal="' + esc(xf.align.horizontal) + '"';
          if (xf.align.vertical) s += ' vertical="' + esc(xf.align.vertical) + '"';
          if (xf.align.wrapText) s += ' wrapText="1"';
          if (xf.align.indent) s += ' indent="' + esc(xf.align.indent) + '"';
          if (xf.align.textRotation) s += ' textRotation="' + esc(xf.align.textRotation) + '"';
          s += '/></xf>';
        } else {
          s += '/>';
        }
        return s;
      }).join('');
      var numFmts = '';
      if (this.numFmts.length) {
        numFmts = '<numFmts count="' + this.numFmts.length + '">' +
          this.numFmts.map(function (n) {
            return '<numFmt numFmtId="' + n.id + '" formatCode="' + esc(n.code) + '"/>';
          }).join('') + '</numFmts>';
      }
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        numFmts +
        '<fonts count="' + this.fonts.length + '">' + fonts + '</fonts>' +
        '<fills count="' + this.fills.length + '">' + fills + '</fills>' +
        '<borders count="' + this.borders.length + '">' + borders + '</borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="' + this.xfs.length + '">' + xfs + '</cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '<dxfs count="0"/>' +
        '<tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/>' +
        '</styleSheet>';
    };

    /* ---------- 富文本 ---------- */
    function runFontXml(f) {
      var x = '<rPr>';
      if (f.bold) x += '<b/>';
      if (f.italic) x += '<i/>';
      if (f.strike) x += '<strike/>';
      if (f.underline) x += '<u val="' + esc(f.underline) + '"/>';
      if (f.vertAlign) x += '<vertAlign val="' + esc(f.vertAlign) + '"/>';
      x += '<sz val="' + esc(f.size) + '"/>';
      if (f.color) x += colorXml('color', f.color);
      x += '<rFont val="' + esc(f.name) + '"/>';
      x += '<family val="2"/>';
      x += '</rPr>';
      return x;
    }

    function richTextXml(runs, baseFont) {
      var x = '<is>';
      for (var i = 0; i < runs.length; i++) {
        var r = runs[i];
        var txt = String(r.text == null ? '' : r.text);
        if (!txt) continue;
        var f = normFont(r.font, baseFont);
        x += '<r>' + runFontXml(f) + '<t xml:space="preserve">' + esc(txt) + '</t></r>';
      }
      x += '</is>';
      return x;
    }

    /* ---------- 工作表 ---------- */
    function sheetXml(sheet, book, hasDrawing) {
      var rows = sheet.rows || [];
      var maxR = rows.length - 1;
      var maxC = -1;
      for (var i = 0; i < rows.length; i++) {
        var row = rows[i] || {};
        for (var k in row) {
          if (row.hasOwnProperty(k)) {
            var ci = +k;
            if (ci > maxC) maxC = ci;
          }
        }
      }
      if (maxR < 0) maxR = 0;
      if (maxC < 0) maxC = 0;

      var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<dimension ref="A1:' + ref(maxR, maxC) + '"/>' +
        '<sheetViews><sheetView' + (sheet.active ? ' tabSelected="1"' : '') + ' workbookViewId="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/>';

      // 列宽
      var cols = '';
      var widths = sheet.colWidths || [];
      for (var c = 0; c <= maxC; c++) {
        var w = widths[c];
        if (w && isFinite(w) && w > 0) {
          var cw = Math.max(0.5, Math.min(255, w));
          cols += '<col min="' + (c + 1) + '" max="' + (c + 1) + '" width="' + (Math.round(cw * 100) / 100) + '" customWidth="1"/>';
        } else if (w === 0) {
          cols += '<col min="' + (c + 1) + '" max="' + (c + 1) + '" width="0" hidden="1" customWidth="1"/>';
        }
      }
      if (cols) xml += '<cols>' + cols + '</cols>';

      xml += '<sheetData>';
      for (var r = 0; r <= maxR; r++) {
        var cells = rows[r] || {};
        var keys = Object.keys(cells);
        var h = sheet.rowHeights && sheet.rowHeights[r];
        if (!keys.length && !(h && h > 0)) continue;
        var rowAttrs = ' r="' + (r + 1) + '"';
        if (h && isFinite(h) && h > 0) rowAttrs += ' ht="' + (Math.round(h * 100) / 100) + '" customHeight="1"';
        xml += '<row' + rowAttrs + '>';
        keys.sort(function (a, b) { return (+a) - (+b); });
        for (var n = 0; n < keys.length; n++) {
          var cc = +keys[n];
          var cell = cells[cc];
          if (!cell) continue;
          var sid = cell.style ? book.idFor(cell.style) : 0;
          var sAttr = sid ? ' s="' + sid + '"' : '';
          var v = cell.v;
          if (v === null || v === undefined || v === '') {
            if (sid) xml += '<c r="' + ref(r, cc) + '"' + sAttr + '/>';
            continue;
          }
          if (cell.rich && cell.rich.length) {
            xml += '<c r="' + ref(r, cc) + '"' + sAttr + ' t="inlineStr">' + richTextXml(cell.rich, book.defaultFont) + '</c>';
          } else if (cell.t === 'n' && typeof v === 'number' && isFinite(v)) {
            xml += '<c r="' + ref(r, cc) + '"' + sAttr + '><v>' + v + '</v></c>';
          } else if (cell.t === 'b') {
            xml += '<c r="' + ref(r, cc) + '"' + sAttr + ' t="b"><v>' + (v ? 1 : 0) + '</v></c>';
          } else {
            var str = String(v);
            if (str.length > 32767) str = str.slice(0, 32767);
            xml += '<c r="' + ref(r, cc) + '"' + sAttr + ' t="inlineStr"><is><t xml:space="preserve">' + esc(str) + '</t></is></c>';
          }
        }
        xml += '</row>';
      }
      xml += '</sheetData>';

      if (sheet.merges && sheet.merges.length) {
        xml += '<mergeCells count="' + sheet.merges.length + '">';
        for (var m = 0; m < sheet.merges.length; m++) {
          var mg = sheet.merges[m];
          xml += '<mergeCell ref="' + ref(mg[0], mg[1]) + ':' + ref(mg[2], mg[3]) + '"/>';
        }
        xml += '</mergeCells>';
      }

      xml += '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
      if (hasDrawing) xml += '<drawing r:id="rId1"/>';
      xml += '</worksheet>';
      return xml;
    }

    /* ---------- 图片 ---------- */
    function base64ToBytes(b64) {
      var bin = atob(String(b64 || ''));
      var out = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
      return out;
    }

    function picXml(im, picId, relId) {
      return '<xdr:pic>' +
        '<xdr:nvPicPr>' +
        '<xdr:cNvPr id="' + picId + '" name="Picture ' + picId + '" descr="' + esc(im.shapeName || '') + '"/>' +
        '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>' +
        '</xdr:nvPicPr>' +
        '<xdr:blipFill><a:blip r:embed="rId' + relId + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
        '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
        '</xdr:pic>';
    }

    function imageAnchor(im, picId, relId) {
      var pic = picXml(im, picId, relId);
      // scaleMode 1 = “缩放以适合单元格”：按原图比例等比缩放并居中，避免拉伸变形
      if (im.scaleMode === 1 && im.width > 0 && im.height > 0 && im.cellW > 0 && im.cellH > 0) {
        var cellW = im.cellW * 7 * 9525;      // 字符宽 -> 像素 -> EMU
        var cellH = im.cellH * 12700;          // 磅 -> EMU
        var scale = Math.min(cellW / im.width, cellH / im.height);
        var cx = Math.max(1, Math.round(im.width * scale));
        var cy = Math.max(1, Math.round(im.height * scale));
        var ox = Math.max(0, Math.round((cellW - cx) / 2));
        var oy = Math.max(0, Math.round((cellH - cy) / 2));
        return '<xdr:oneCellAnchor>' +
          '<xdr:from><xdr:col>' + (im.col | 0) + '</xdr:col><xdr:colOff>' + ox + '</xdr:colOff><xdr:row>' + (im.row | 0) + '</xdr:row><xdr:rowOff>' + oy + '</xdr:rowOff></xdr:from>' +
          '<xdr:ext cx="' + cx + '" cy="' + cy + '"/>' +
          pic +
          '<xdr:clientData/></xdr:oneCellAnchor>';
      }
      // 其它情况：填满整个单元格（scaleMode 0 = 裁剪以填满）
      return '<xdr:twoCellAnchor editAs="twoCell">' +
        '<xdr:from><xdr:col>' + (im.col | 0) + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + (im.row | 0) + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
        '<xdr:to><xdr:col>' + (im.colTo | 0) + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + (im.rowTo | 0) + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
        pic +
        '<xdr:clientData/></xdr:twoCellAnchor>';
    }

    function drawingXml(anchors) {
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        anchors + '</xdr:wsDr>';
    }

    function drawingRelsXml(rels) {
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        rels + '</Relationships>';
    }

    function sheetDrawingRelsXml(drawingIndex) {
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" ' +
        'Target="../drawings/drawing' + drawingIndex + '.xml"/>' +
        '</Relationships>';
    }

    /* ---------- 组装 ---------- */
    function build(workbook) {
      var sheets = workbook.sheets || [];
      var title = workbook.title || 'export';
      var book = new StyleBook(workbook.defaultStyle || null);

      var files = [];
      var sheetOverrides = '';
      var workbookSheets = '';
      var rels = '';
      var mediaFiles = [];
      var mediaIndex = {};
      var drawingOverrides = '';
      var drawingCount = 0;

      for (var i = 0; i < sheets.length; i++) {
        var s = sheets[i];
        s.active = i === 0;

        // 图片：收集本表的锚点，写入 media / drawing 部件
        var anchors = '';
        var drawingRels = '';
        var relN = 0;
        var imgs = s.images || [];
        for (var k = 0; k < imgs.length; k++) {
          var im = imgs[k];
          if (!im || !im.base64) continue;
          var key = im.key || (im.base64.length + ':' + im.base64.slice(0, 40));
          var midx = mediaIndex[key];
          if (midx === undefined) {
            midx = mediaFiles.length + 1;
            mediaIndex[key] = midx;
            mediaFiles.push({ name: 'xl/media/image' + midx + '.png', data: base64ToBytes(im.base64) });
          }
          relN++;
          drawingRels += '<Relationship Id="rId' + relN + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" ' +
            'Target="../media/image' + midx + '.png"/>';
          anchors += imageAnchor(im, relN + 1, relN);
        }

        var hasDrawing = !!anchors;
        files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: utf8Bytes(sheetXml(s, book, hasDrawing)) });
        sheetOverrides += '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ' +
          'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
        workbookSheets += '<sheet name="' + esc(s.excelName || s.name || ('Sheet' + (i + 1))) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
        rels += '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';

        if (hasDrawing) {
          drawingCount++;
          files.push({ name: 'xl/drawings/drawing' + drawingCount + '.xml', data: utf8Bytes(drawingXml(anchors)) });
          files.push({ name: 'xl/drawings/_rels/drawing' + drawingCount + '.xml.rels', data: utf8Bytes(drawingRelsXml(drawingRels)) });
          files.push({ name: 'xl/worksheets/_rels/sheet' + (i + 1) + '.xml.rels', data: utf8Bytes(sheetDrawingRelsXml(drawingCount)) });
          drawingOverrides += '<Override PartName="/xl/drawings/drawing' + drawingCount + '.xml" ' +
            'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>';
        }
      }

      for (var mi = 0; mi < mediaFiles.length; mi++) files.push(mediaFiles[mi]);

      var contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        (mediaFiles.length ? '<Default Extension="png" ContentType="image/png"/>' : '') +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        sheetOverrides +
        drawingOverrides +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
        '</Types>';

      var rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
        '</Relationships>';

      var workbookXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="23426"/>' +
        '<workbookPr defaultThemeVersion="164011"/>' +
        '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="12000"/></bookViews>' +
        '<sheets>' + workbookSheets + '</sheets>' +
        '<calcPr calcId="191029" fullCalcOnLoad="1"/>' +
        '</workbook>';

      var workbookRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        rels +
        '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '</Relationships>';

      var nowIso = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
      var coreXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        '<dc:title>' + esc(title) + '</dc:title>' +
        '<dc:creator>KDocs 表格导出器</dc:creator>' +
        '<cp:lastModifiedBy>KDocs 表格导出器</cp:lastModifiedBy>' +
        '<dcterms:created xsi:type="dcterms:W3CDTF">' + nowIso + '</dcterms:created>' +
        '<dcterms:modified xsi:type="dcterms:W3CDTF">' + nowIso + '</dcterms:modified>' +
        '</cp:coreProperties>';

      var appXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
        '<Application>KDocs Table Exporter</Application>' +
        '</Properties>';

      files.unshift({ name: '[Content_Types].xml', data: utf8Bytes(contentTypes) });
      files.push({ name: '_rels/.rels', data: utf8Bytes(rootRels) });
      files.push({ name: 'xl/workbook.xml', data: utf8Bytes(workbookXml) });
      files.push({ name: 'xl/_rels/workbook.xml.rels', data: utf8Bytes(workbookRels) });
      files.push({ name: 'xl/styles.xml', data: utf8Bytes(book.toXml()) });
      files.push({ name: 'docProps/core.xml', data: utf8Bytes(coreXml) });
      files.push({ name: 'docProps/app.xml', data: utf8Bytes(appXml) });

      return zipFiles(files);
    }

    return { build: build, toBase64: toBase64, colName: colName };
  })();

  /* ============================================================
   * 带格式的表格抽取
   * ============================================================ */
  function styleKeyOf(st) {
    if (!st) return '';
    try { return JSON.stringify(st); } catch (e) { return ''; }
  }

  function mergeStyle(base, extra) {
    if (!extra) return base;
    var out = {};
    var k;
    for (k in base) if (base.hasOwnProperty(k)) out[k] = base[k];
    for (k in extra) if (extra.hasOwnProperty(k)) out[k] = extra[k];
    return out;
  }

  var FALLBACK_FONT = { name: '等线', size: 11, bold: false, italic: false, underline: null, strike: false, color: null, vertAlign: null };

  /* 估算显示宽度：中日韩全角字符按 2 个字符宽计算 */
  function displayWidth(s) {
    s = String(s == null ? '' : s);
    var w = 0;
    for (var i = 0; i < s.length; i++) {
      var code = s.charCodeAt(i);
      w += ((code >= 0x2E80 && code <= 0xA4CF) ||
        (code >= 0xAC00 && code <= 0xD7A3) ||
        (code >= 0xF900 && code <= 0xFAFF) ||
        (code >= 0xFE30 && code <= 0xFE4F) ||
        (code >= 0xFF00 && code <= 0xFF60) ||
        (code >= 0xFFE0 && code <= 0xFFE6)) ? 2 : 1;
    }
    return w;
  }

  function extractSheetXlsx(p, ws, idx, capRows, capCols) {
    var b = p.bounds(ws, capRows, capCols);
    var maxR = 0, maxC = 0;

    var normalRaw = null;
    try { normalRaw = p.normalStyle ? p.normalStyle(ws) : null; } catch (e) {}
    var defaultStyle = {
      font: mergeStyle(FALLBACK_FONT, (normalRaw && normalRaw.font) || {}),
      fill: (normalRaw && normalRaw.fill) || null,
      border: (normalRaw && normalRaw.border) || null,
      align: (normalRaw && normalRaw.align) || null,
      numFmt: (normalRaw && normalRaw.numFmt) || null
    };
    var defaultKey = styleKeyOf(defaultStyle);

    var rows = [];
    var images = [];
    var widthSamples = [];
    var cache = (typeof WeakMap !== 'undefined') ? new WeakMap() : null;

      for (var r = 0; r <= b.rows; r++) {
        var rowObj = {};
        for (var c = 0; c <= b.cols; c++) {
          var cellObj = null;
          try { cellObj = p.cellAt ? p.cellAt(ws, r, c) : null; } catch (e) { cellObj = null; }
          var val = null;
          try { val = cellObj ? p.cellValue(cellObj, ws, r, c) : null; } catch (e) { val = null; }
          var rawStyle = null;
          try { rawStyle = p.cellStyle ? p.cellStyle(cellObj, ws, r, c) : null; } catch (e) { rawStyle = null; }

          var st = null;
          var cacheKey = rawStyle && rawStyle.__obj && typeof rawStyle.__obj === 'object' ? rawStyle.__obj : null;
          if (rawStyle) {
            if (cache && cacheKey && cache.get(cacheKey)) {
              st = cache.get(cacheKey);
            } else {
              st = {
                font: mergeStyle(defaultStyle.font, rawStyle.font || {}),
                fill: rawStyle.fill || null,
                border: rawStyle.border || null,
                align: rawStyle.align || null,
                numFmt: rawStyle.numFmt || null
              };
              if (cache && cacheKey) cache.set(cacheKey, st);
            }
          }

          var hasVal = !!(val && val.v !== null && val.v !== undefined && val.v !== '');
          var hasStyle = !!(st && styleKeyOf(st) !== defaultKey);

          // 单元格内嵌图片（WPS DISPIMG）：记录锚点，不把 =DISPIMG(...) 当文本写进 Excel
          if (hasVal && val.t === 's' && /DISPIMG\s*\(/i.test(String(val.v)) && p.embeddedImageInfo) {
            var embImg = null;
            try { embImg = p.embeddedImageInfo(ws, r, c); } catch (e) { embImg = null; }
            if (embImg) {
              images.push({
                row: r,
                col: c,
                rowTo: r + 1,
                colTo: c + 1,
                shapeName: embImg.shapeName,
                scaleMode: embImg.scaleMode,
                originalText: String(val.v),
                base64: null
              });
              val = null;
              hasVal = false;
              if (r > maxR) maxR = r;
              if (c > maxC) maxC = c;
            }
          }

          if (!hasVal && !hasStyle) continue;

          rowObj[c] = {
            v: hasVal ? val.v : null,
            t: hasVal ? val.t : 's',
            style: hasStyle ? st : null,
            rich: null
          };

          // 记录列宽采样
          var sample = hasVal ? displayWidth(String(val.v)) : 0;
          if (sample > (widthSamples[c] || 0)) widthSamples[c] = Math.min(sample, 120);

          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
        }
        rows.push(rowObj);
      }

    // 裁掉尾部空行
    var usedRows = rows.slice(0, maxR + 1);
    for (var i = 0; i < usedRows.length; i++) {
      var keys = Object.keys(usedRows[i]);
      for (var j = 0; j < keys.length; j++) {
        var cc = +keys[j];
        if (cc > maxC) delete usedRows[i][keys[j]];
      }
    }

    var merges = [];
    try { merges = p.merges ? p.merges(ws, maxR, maxC) : []; } catch (e) { merges = []; }

    // 内嵌图片若落在合并单元格内，锚点扩到整个合并区域
    for (var im = 0; im < images.length; im++) {
      for (var mm = 0; mm < merges.length; mm++) {
        if (merges[mm][0] === images[im].row && merges[mm][1] === images[im].col) {
          images[im].rowTo = merges[mm][2] + 1;
          images[im].colTo = merges[mm][3] + 1;
        }
      }
    }

    // 列宽（像素 -> Excel 字符宽）；没有模型数据时按内容估算
    var colWidths = [];
    for (var c2 = 0; c2 <= maxC; c2++) {
      var px = null;
      try { px = p.colWidth ? p.colWidth(ws, c2) : null; } catch (e) {}
      var w = null;
      if (typeof px === 'number' && isFinite(px) && px > 0) {
        if (px > 1500) w = ((px / 15) - 5) / 7;   // twips
        else if (px > 600) w = ((px / 10) - 5) / 7; // 1/10 像素
        else w = (px - 5) / 7;                    // 像素
        w = Math.max(1, Math.min(255, w));
      }
      if (!w) {
        var len = widthSamples[c2] || 0;
        w = Math.max(8, Math.min(50, len * 1.15 + 2));
      }
      colWidths.push(Math.round(w * 100) / 100);
    }

    // 行高（像素 / twips -> 磅）
    var rowHeights = [];
    for (var r2 = 0; r2 <= maxR; r2++) {
      var rh = null;
      try { rh = p.rowHeight ? p.rowHeight(ws, r2) : null; } catch (e) {}
      if (typeof rh === 'number' && isFinite(rh) && rh > 0) {
        var pt = rh > 600 ? rh / 20 : rh * 0.75;
        rowHeights.push(Math.max(6, Math.min(409, pt)));
      } else {
        rowHeights.push(null);
      }
    }

    // 给内嵌图片记录所在单元格的宽（字符）/高（磅），用于等比缩放
    for (var ii = 0; ii < images.length; ii++) {
      var im2 = images[ii];
      var cw = 0, chh = 0;
      for (var cx = im2.col; cx < im2.colTo; cx++) cw += (colWidths[cx] || 8.43);
      for (var ry = im2.row; ry < im2.rowTo; ry++) chh += (rowHeights[ry] || 15);
      im2.cellW = cw;
      im2.cellH = chh;
    }

    return {
      name: p.sheetName(ws, idx),
      rows: usedRows,
      rowCount: maxR + 1,
      colCount: maxC + 1,
      merges: merges,
      colWidths: colWidths,
      rowHeights: rowHeights,
      images: images,
      defaultStyle: defaultStyle
    };
  }

  /* ============================================================
   * 平台适配层
   * ============================================================ */
  function getPlatform() {
    if (isTencentDocs()) {
      return {
        id: 'tencent',
        label: '腾讯文档',
        getSheets: getTencentSheetObjects,
        sheetName: tencentSheetName,
        cellText: tencentCellText,
        bounds: tencentUsedBounds,
        skipSheet: function () { return false; },
        cellAt: function (ws, r, c) {
          try { return ws.getCellDataAtPosition(r, c); } catch (e) { return null; }
        },
        cellValue: tencentCellValue,
        cellStyle: function (cell, ws, r, c) {
          if (!cell) return null;
          var s = tencentStyleFromCell(cell);
          if (!s) return null;
          s.__obj = cell;
          return s;
        },
        normalStyle: function () { return null; },
        merges: tencentMerges,
        colWidth: tencentColWidth,
        rowHeight: tencentRowHeight,
        embeddedImageInfo: function () { return null; },
        resolveImage: function () { return Promise.resolve(null); },
        notFound: '未找到腾讯文档表格数据模型。请确认：1) 打开的是「在线表格」文档（不是文字/幻灯片/智能表格）；2) 表格已加载完成（稍等几秒）；3) 刷新页面后重试。'
      };
    }
    return {
      id: 'kdocs',
      label: '金山文档/WPS 365',
      getSheets: getSheetObjects,
      sheetName: sheetName,
      cellText: getCellText,
      bounds: usedBounds,
      skipSheet: function (name) { return /^WpsReserved/i.test(name); },
      cellAt: function (ws, r, c) {
        try { return ws.getCell(r, c); } catch (e) { return null; }
      },
      cellValue: wpsCellValue,
      cellStyle: function (cell, ws, r, c) {
        var xf = wpsXf(ws, r, c);
        if (!xf) return null;
        var s = wpsStyle(xf);
        if (!s || !Object.keys(s).length) return null;
        s.__obj = xf;
        return s;
      },
      normalStyle: wpsNormalStyle,
      merges: wpsMerges,
      colWidth: wpsColWidth,
      rowHeight: wpsRowHeight,
      embeddedImageInfo: wpsEmbeddedImageInfo,
      resolveImage: wpsResolveCellImage,
      notFound: '未找到表格数据模型。请确认：1) 打开的是「表格」文档（不是文字/演示）；2) 表格已加载完成（稍等几秒）；3) 刷新页面后重试；4) 如果当前是只读分享预览页（页面只有画面、没有编辑工具栏），请先点「编辑」进入可编辑视图。'
    };
  }

  /* ---------- 抽取单表为二维数组（原始文本，保留换行） ---------- */
  function extractSheet(p, ws, idx, capRows, capCols) {
    var b = p.bounds(ws, capRows, capCols);
    var grid = [];
    var maxR = -1, maxC = -1;
    for (var r = 0; r <= b.rows; r++) {
      var row = [];
      for (var c = 0; c <= b.cols; c++) {
        var t = p.cellText(ws, r, c);
        row.push(t);
        if (t) {
          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
        }
      }
      grid.push(row);
    }
    var rows = grid.slice(0, maxR + 1).map(function (row) {
      return row.slice(0, maxC + 1);
    });
    return {
      name: p.sheetName(ws, idx),
      rows: rows,
      rowCount: rows.length,
      colCount: maxC + 1
    };
  }

  /* ---------- 序列化 ---------- */
  function flat(s) {
    return String(s == null ? '' : s).replace(/[\t\r\n]+/g, ' ').trim();
  }

  function toTSV(sheet) {
    return sheet.rows
      .map(function (row) {
        return row.map(flat).join('\t');
      })
      .join('\n');
  }

  function csvCell(s) {
    s = String(s == null ? '' : s);
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }

  function toCSV(sheet) {
    return sheet.rows
      .map(function (row) {
        return row.map(csvCell).join(',');
      })
      .join('\r\n');
  }

  function toJSON(sheets) {
    var out = {};
    sheets.forEach(function (s) {
      out[s.name] = s.rows;
    });
    return JSON.stringify(out, null, 2);
  }

  function serialize(sheets, format) {
    if (format === 'json') return toJSON(sheets);
    if (format === 'csv') return sheets.map(toCSV).join('\r\n');
    return sheets.map(toTSV).join('\n');
  }

  /* ---------- Excel 工作表名：31 字符、去非法字符、去重 ---------- */
  function excelSheetNames(names) {
    var used = Object.create ? Object.create(null) : {};
    return names.map(function (n, i) {
      var s = String(n == null ? '' : n)
        .replace(/[\\\/\?\*\[\]:]/g, '_')
        .replace(/[\r\n\t]+/g, ' ')
        .replace(/^'+|'+$/g, '')
        .trim();
      if (!s) s = 'Sheet' + (i + 1);
      if (s.length > 31) s = s.slice(0, 31);
      var base = s, n2 = 1;
      while (used[s.toLowerCase()]) {
        var suffix = '(' + (++n2) + ')';
        s = base.slice(0, Math.max(1, 31 - suffix.length)) + suffix;
      }
      used[s.toLowerCase()] = 1;
      return s;
    });
  }

  /* ============================================================
   * 腾讯文档模型诊断：判断打码发生在显示层还是模型层
   * 只统计次数，最多保存 5 条打码预览（前3位****后2位），不保存完整原文。
   * ============================================================ */
  function modelProbe(p) {
    var stats = {
      mode: 'model',
      platform: p.id,
      sheets: 0,
      cellsScanned: 0,
      nonEmptyCells: 0,
      maskedCells: 0,
      maskedWithRawValue: 0,
      valueDiffersFromDisplay: 0,
      truncated: false,
      samples: []
    };
    var sheets = p.getSheets();
    if (!sheets) return { error: p.notFound };
    var MASK_RE = /●{3,}|\*{3,}/;
    for (var si = 0; si < sheets.length; si++) {
      var ws = sheets[si];
      stats.sheets++;
      var b = p.bounds(ws, MAX_ROWS_DEFAULT, MAX_COLS_DEFAULT);
      var maxR = Math.min(b.rows, 5000);
      var maxC = Math.min(b.cols, 64);
      if (maxR < b.rows || maxC < b.cols) stats.truncated = true;
      for (var r = 0; r <= maxR; r++) {
        for (var c = 0; c <= maxC; c++) {
          var cell = null;
          try { cell = ws.getCellDataAtPosition(r, c); } catch (e) { continue; }
          if (!cell) continue;
          stats.cellsScanned++;
          var fv = cell.formattedValue;
          var display = (fv && fv.value !== undefined && fv.value !== null) ? String(fv.value) : '';
          if (display === '') display = tencentRawValue(cell);
          var raw = tencentRawValue(cell);
          if (!display && !raw) continue;
          stats.nonEmptyCells++;
          var displayMasked = MASK_RE.test(display);
          var rawMasked = MASK_RE.test(raw);
          if (displayMasked) stats.maskedCells++;
          if (raw !== display) stats.valueDiffersFromDisplay++;
          if (displayMasked && !rawMasked && raw && raw !== display) {
            stats.maskedWithRawValue++;
            if (stats.samples.length < 5) {
              stats.samples.push({
                sheet: p.sheetName(ws, si),
                row: r + 1,
                col: c + 1,
                display: display.slice(0, 40),
                rawPreview: raw.length > 6 ? raw.slice(0, 3) + '****' + raw.slice(-2) : '***'
              });
            }
          }
        }
      }
    }
    return stats;
  }

  /* ---------- 消息协议（页面世界 <-> content script） ---------- */
  function reply(reqId, payload) {
    var msg = { source: 'kdte-page', reqId: reqId };
    for (var k in payload) msg[k] = payload[k];
    window.postMessage(msg, '*');
  }

  window.addEventListener('message', function (e) {
    if (e.source !== window) return;
    var d = e.data;
    if (!d || d.source !== 'kdte-cmd') return;

    var reqId = d.reqId;
    try {
      var platform = getPlatform();

      if (d.cmd === 'listSheets') {
        var sheets = platform.getSheets();
        if (!sheets) {
          reply(reqId, { ok: false, error: platform.notFound });
          return;
        }
        var list = [];
        for (var i = 0; i < sheets.length; i++) {
          var name = platform.sheetName(sheets[i], i);
          if (platform.skipSheet(name)) continue; // 跳过 WPS 引擎保留表
          var b = platform.bounds(sheets[i], MAX_ROWS_DEFAULT, MAX_COLS_DEFAULT);
          list.push({ index: i, name: name, approxRows: b.rows + 1, approxCols: b.cols + 1 });
        }
        reply(reqId, { ok: true, sheets: list, title: getDocTitle(), platform: platform.id });
        return;
      }

      if (d.cmd === 'export' || d.cmd === 'export-download') {
        var all = platform.getSheets();
        if (!all) {
          reply(reqId, { ok: false, error: platform.notFound });
          return;
        }
        var capRows = Math.max(1, Math.min(200000, parseInt(d.maxRows, 10) || MAX_ROWS_DEFAULT));
        var capCols = Math.max(1, Math.min(1024, parseInt(d.maxCols, 10) || MAX_COLS_DEFAULT));
        var idxs = Array.isArray(d.sheetIndexes) && d.sheetIndexes.length
          ? d.sheetIndexes
          : all.map(function (_, i) { return i; }).filter(function (i) { return !platform.skipSheet(platform.sheetName(all[i], i)); });

        if (d.cmd === 'export') {
          var extracted = idxs.map(function (i) {
            return extractSheet(platform, all[i], i, capRows, capCols);
          });
          reply(reqId, {
            ok: true,
            platform: platform.id,
            format: d.format || 'tsv',
            sheets: extracted.map(function (s) {
              return { name: s.name, rowCount: s.rowCount, colCount: s.colCount };
            }),
            text: serialize(extracted, d.format || 'tsv')
          });
          return;
        }

        var fmt = d.format || 'tsv';

        /* ---------- 新增：Excel（.xlsx，保留格式 + 内嵌图片） ---------- */
        if (fmt === 'xlsx') {
          (function () {
            wpsCellImageShapeCache = null;
            var styled = idxs.map(function (i) {
              return extractSheetXlsx(platform, all[i], i, capRows, capCols);
            });
            var names = excelSheetNames(styled.map(function (s) { return s.name; }));
            styled.forEach(function (s, i) { s.excelName = names[i]; });

            // 图片解码/下载是异步的：全部完成后再生成 xlsx
            var jobs = [];
            styled.forEach(function (s) {
              (s.images || []).forEach(function (img) {
                var job = null;
                try {
                  job = platform.resolveImage ? platform.resolveImage(img) : null;
                } catch (e) {
                  job = null;
                }
                jobs.push(Promise.resolve(job).then(function (r) {
                  if (r && r.base64) {
                    img.base64 = r.base64;
                    img.width = r.width || 0;
                    img.height = r.height || 0;
                    img.key = r.key || img.shapeName;
                  }
                }).catch(function () {}));
              });
            });

            Promise.all(jobs).then(function () {
              styled.forEach(function (s) {
                (s.images || []).forEach(function (im) {
                  if (im.base64) return;
                  // 图片取不到：把原来的 =DISPIMG(...) 文本放回单元格，避免丢数据
                  if (!im.originalText) return;
                  if (!s.rows[im.row]) s.rows[im.row] = {};
                  var cell = s.rows[im.row][im.col];
                  if (!cell) {
                    cell = s.rows[im.row][im.col] = { v: null, t: 's', style: null, rich: null };
                  }
                  cell.v = im.originalText;
                  cell.t = 's';
                });
                s.images = (s.images || []).filter(function (im) { return !!im.base64; });
              });

              var defaultStyle = styled.length ? styled[0].defaultStyle : null;
              var bytes = XLSX_WRITER.build({
                title: getDocTitle(),
                defaultStyle: defaultStyle,
                sheets: styled.map(function (s) {
                  return {
                    name: s.name,
                    excelName: s.excelName,
                    rows: s.rows,
                    merges: s.merges,
                    colWidths: s.colWidths,
                    rowHeights: s.rowHeights,
                    images: s.images
                  };
                })
              });

              var totalRows = styled.reduce(function (a, s) { return a + s.rowCount; }, 0);
              var totalCols = styled.reduce(function (a, s) { return Math.max(a, s.colCount); }, 0);
              var imageCount = styled.reduce(function (a, s) { return a + (s.images ? s.images.length : 0); }, 0);

              reply(reqId, {
                ok: true,
                platform: platform.id,
                format: 'xlsx',
                encoding: 'base64',
                imageCount: imageCount,
                files: [{
                  name: getDocTitle(),
                  rowCount: totalRows,
                  colCount: totalCols,
                  bytes: bytes.length,
                  content: XLSX_WRITER.toBase64(bytes)
                }]
              });
            }).catch(function (err) {
              reply(reqId, { ok: false, error: String((err && err.message) || err) });
            });
          })();
          return;
        }

        /* ---------- 原有：TSV / CSV / JSON ---------- */
        var extracted2 = idxs.map(function (i) {
          return extractSheet(platform, all[i], i, capRows, capCols);
        });

        if (fmt === 'json' && extracted2.length > 1) {
          // 多个工作表合并为一个 JSON 文件
          reply(reqId, {
            ok: true,
            platform: platform.id,
            format: fmt,
            files: [{
              name: 'all',
              rowCount: extracted2.reduce(function (a, s) { return a + s.rowCount; }, 0),
              colCount: extracted2.reduce(function (a, s) { return Math.max(a, s.colCount); }, 0),
              content: toJSON(extracted2)
            }]
          });
          return;
        }
        reply(reqId, {
          ok: true,
          platform: platform.id,
          format: fmt,
          files: extracted2.map(function (s) {
            var body = fmt === 'json' ? toJSON([s]) : serialize([s], fmt);
            return { name: s.name, rowCount: s.rowCount, colCount: s.colCount, content: body };
          })
        });
        return;
      }

      if (d.cmd === 'probe-status') {
        if (platform.id === 'tencent') {
          var mp = modelProbe(platform);
          if (mp.error) {
            reply(reqId, { ok: false, error: mp.error });
            return;
          }
          reply(reqId, { ok: true, mode: 'model', platform: platform.id, stats: mp });
          return;
        }
        reply(reqId, { ok: true, mode: 'network', platform: platform.id, installed: !!window.__KDTE_PROBE__, stats: window.__KDTE_PROBE__ || null });
        return;
      }

      if (d.cmd === 'probe-reset') {
        if (platform.id === 'tencent') {
          reply(reqId, { ok: true, note: 'model' });
          return;
        }
        var pr = window.__KDTE_PROBE__;
        if (!pr) {
          reply(reqId, { ok: false, error: '探针未安装：请确认插件已更新、已在 chrome://extensions 重新加载，并硬刷新页面（Ctrl+Shift+R）。' });
          return;
        }
        ['wsFrames', 'wsBinaryFrames', 'wsGzipFrames', 'wsBytes', 'fetchCount', 'fetchBytes', 'xhrCount', 'xhrBytes', 'dotsInPayloads', 'idLikeHits', 'phoneLikeHits', 'markerPayloads'].forEach(function (k) { pr[k] = 0; });
        pr.idPreviews = [];
        pr.phonePreviews = [];
        pr.payloadSamples = [];
        reply(reqId, { ok: true });
        return;
      }

      if (d.cmd === 'probe-trigger') {
        var tsheets = platform.getSheets() || [];
        var trg = { ok: true, results: [], skipped: false };
        var anyLoaded = false;
        for (var ti = 0; ti < tsheets.length; ti++) {
          var ws = tsheets[ti];
          if (typeof ws.loadSheetData === 'function') {
            anyLoaded = true;
            try {
              var lp = ws.loadSheetData();
              trg.results.push({ sheet: ti, ok: true, isPromise: !!(lp && lp.then) });
            } catch (e2) {
              trg.results.push({ sheet: ti, ok: false, error: String(e2) });
            }
          } else {
            trg.results.push({ sheet: ti, ok: true, skipped: true });
          }
        }
        trg.skipped = !anyLoaded;
        reply(reqId, trg);
        return;
      }

      if (d.cmd === 'ping-page') {
        reply(reqId, { ok: true, platform: platform.id, hasModel: !!platform.getSheets() });
        return;
      }

      reply(reqId, { ok: false, error: '未知命令: ' + d.cmd });
    } catch (err) {
      reply(reqId, { ok: false, error: String((err && err.message) || err) });
    }
  });

  // 供 content script 判断页面世界脚本是否已注入（Chrome < 111 时用于兜底）
  try { document.documentElement.setAttribute('data-kdte-main-world', '1'); } catch (e) {}
  window.postMessage({ source: 'kdte-page', type: 'ready' }, '*');
})();
