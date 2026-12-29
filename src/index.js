/*
 * pptx-canvas — High-Precision Pure-Browser OOXML PPTX to Canvas 2D Rendering Engine
 * https://slidesvideo.com | MIT License
 *
 * Key architectural pillars eliminating text & shape misalignment:
 *  1. Exact 1:1 PowerPoint point (1/72 in = 12700 EMU) logical coordinate system scaled uniformly to 1080p Canvas 2D.
 *  2. Full 4-layer OOXML inheritance chain: presentation defaultTextStyle -> slideMaster -> slideLayout -> slide
 *     (including placeholder xfrm/bodyPr/lstStyle/spPr inheritance, clrMap/clrMapOvr, master & layout decorative shapes).
 *  3. Complete ECMA-376 186 preset shapes + custGeom formula evaluator via Canvas Path2D (with 360-deg arc splitting,
 *     multi-path fill shading modes, stroke="false" flags, and shape-specific <rect> text inscribing boxes).
 *  4. Native Canvas affine matrix stack for nested rotated/flipped/scaled group shapes (p:grpSp).
 *  5. Full OOXML color & transform engine (srgbClr, schemeClr+clrMap+phClr, prstClr, sysClr, scrgbClr, hslClr,
 *     lumMod/lumOff, satMod/satOff, hueMod/hueOff, tint/shade, alpha/alphaMod/alphaOff, p:style fillRef/lnRef/fontRef).
 *  6. Exact rich-text layout engine using true fontBoundingBoxAscent/Descent metrics, bodyPr insets, vertical anchor,
 *     anchorCtr, normAutofit fontScale/lnSpcReduction, wrap="none", hanging bullet marL/indent, CJK/Latin kinsoku wrapping,
 *     multi-run baseline alignment, theme font (+mj-lt/+mn-lt/+mj-ea/+mn-ea) resolution, and vertical text.
 *  7. Unified srcRect crop/pad image rendering + shape-masked image clipping + SmartArt drawing*.xml + Tables + Chart.js charts.
 */
(function (global) {
  'use strict';

  var EMU_PER_PT = 12700;
  var DEG_PER_OOXML = 1 / 60000;

  /* =========================================================================
   * 1. XML & ZIP Helpers (Namespace-Safe, mc:AlternateContent Aware)
   * ========================================================================= */

  function localName(node) {
    if (!node || node.nodeType !== 1) return '';
    if (node.localName) return node.localName;
    var n = node.nodeName || '';
    var i = n.indexOf(':');
    return i >= 0 ? n.slice(i + 1) : n;
  }

  function parseXmlStr(str) {
    if (!str) return null;
    try {
      var clean = str.replace(/^\uFEFF/, '');
      var doc = new DOMParser().parseFromString(clean, 'application/xml');
      if (!doc || !doc.documentElement) return null;
      if (localName(doc.documentElement) === 'parsererror') return null;
      return doc.documentElement;
    } catch (_) {
      return null;
    }
  }

  // Smartly unwrap <mc:AlternateContent> so we never render duplicates AND never drop fallbacks.
  function unwrapAlternateContent(acNode) {
    var choice = null;
    var fallback = null;
    var ch = acNode.childNodes;
    for (var i = 0; i < ch.length; i++) {
      var n = ch[i];
      if (n.nodeType !== 1) continue;
      var ln = localName(n);
      if (ln === 'Choice' && !choice) choice = n;
      else if (ln === 'Fallback' && !fallback) fallback = n;
    }
    if (fallback && fallback.childNodes && fallback.childNodes.length) {
      // Prefer Choice ONLY if it contains standard drawing elements we natively support better than Fallback
      if (choice) {
        var req = (choice.getAttribute('Requires') || '').toLowerCase();
        // Standard a14:m math: if Fallback has runs, Fallback is cleaner; if no Fallback, Choice works
        // For c14/cx/am3d/v/p14/p15/asvg: Fallback contains standard DrawingML sp/pic/chart!
        if (!req || req === 'a' || req === 'p') return elementChildrenRaw(choice);
      }
      return elementChildrenRaw(fallback);
    }
    return choice ? elementChildrenRaw(choice) : [];
  }

  function elementChildrenRaw(el) {
    var out = [];
    if (!el || !el.childNodes) return out;
    for (var i = 0; i < el.childNodes.length; i++) {
      var n = el.childNodes[i];
      if (n.nodeType !== 1) continue;
      if (localName(n) === 'AlternateContent') {
        var unwrapped = unwrapAlternateContent(n);
        for (var j = 0; j < unwrapped.length; j++) out.push(unwrapped[j]);
      } else {
        out.push(n);
      }
    }
    return out;
  }

  function kids(el, name) {
    var all = elementChildrenRaw(el);
    if (!name) return all;
    var out = [];
    for (var i = 0; i < all.length; i++) {
      if (localName(all[i]) === name) out.push(all[i]);
    }
    return out;
  }

  function kid(el, name) {
    var all = elementChildrenRaw(el);
    for (var i = 0; i < all.length; i++) {
      if (!name || localName(all[i]) === name) return all[i];
    }
    return null;
  }

  function pathEl(el, names) {
    var cur = el;
    for (var i = 0; i < names.length && cur; i++) {
      cur = kid(cur, names[i]);
    }
    return cur || null;
  }

  function attr(el, name) {
    if (!el || !el.attributes) return null;
    var v = el.getAttribute(name);
    if (v !== null) return v;
    for (var i = 0; i < el.attributes.length; i++) {
      var a = el.attributes[i];
      var an = a.localName || (a.name.indexOf(':') >= 0 ? a.name.split(':').pop() : a.name);
      if (an === name || a.name === name) return a.value;
    }
    return null;
  }

  function attrInt(el, name, def) {
    var v = attr(el, name);
    if (v === null || v === '') return def;
    var n = parseInt(v, 10);
    return isNaN(n) ? def : n;
  }

  function attrFloat(el, name, def) {
    var v = attr(el, name);
    if (v === null || v === '') return def;
    var n = parseFloat(v);
    return isNaN(n) ? def : n;
  }

  function normalizeZipPath(basePart, target) {
    if (!target) return '';
    var t = String(target).replace(/\\/g, '/');
    try { t = decodeURIComponent(t); } catch (_) {}
    if (/^[a-z]+:\/\//i.test(t)) return t;
    if (t.charAt(0) === '/') return t.replace(/^\/+/, '');
    var baseDir = basePart ? basePart.replace(/[^/]*$/, '') : '';
    var segs = (baseDir + t).split('/');
    var out = [];
    for (var i = 0; i < segs.length; i++) {
      var s = segs[i];
      if (!s || s === '.') continue;
      if (s === '..') out.pop();
      else out.push(s);
    }
    return out.join('/');
  }

  function buildZipIndex(zip) {
    var map = {};
    Object.keys(zip.files).forEach(function (k) {
      map[k.toLowerCase()] = k;
    });
    return map;
  }

  function zipEntry(zip, zipIndex, path) {
    if (!path) return null;
    var clean = path.replace(/^\/+/, '');
    return zip.file(clean) || zip.file(zipIndex[clean.toLowerCase()] || '') || null;
  }

  function readZipXml(zip, zipIndex, path) {
    var entry = zipEntry(zip, zipIndex, path);
    if (!entry) return Promise.resolve(null);
    return entry.async('string').then(parseXmlStr).catch(function () { return null; });
  }

  function readRels(zip, zipIndex, partPath) {
    var idx = partPath.lastIndexOf('/');
    var dir = idx >= 0 ? partPath.slice(0, idx + 1) : '';
    var file = idx >= 0 ? partPath.slice(idx + 1) : partPath;
    var relsPath = dir + '_rels/' + file + '.rels';
    return readZipXml(zip, zipIndex, relsPath).then(function (root) {
      var rels = {};
      if (!root) return rels;
      var nodes = kids(root, 'Relationship');
      for (var i = 0; i < nodes.length; i++) {
        var id = attr(nodes[i], 'Id');
        var type = attr(nodes[i], 'Type') || '';
        var target = attr(nodes[i], 'Target') || '';
        var targetMode = attr(nodes[i], 'TargetMode') || '';
        if (id) {
          rels[id] = {
            type: type,
            target: target,
            external: targetMode.toLowerCase() === 'external',
            resolved: targetMode.toLowerCase() === 'external' ? target : normalizeZipPath(partPath, target)
          };
        }
      }
      return rels;
    });
  }

  function collectAllText(node) {
    if (!node) return '';
    var out = [];
    (function walk(n) {
      if (n.nodeType !== 1) return;
      var ln = localName(n);
      if (ln === 't') {
        out.push(n.textContent || '');
        return;
      }
      var ch = n.childNodes;
      for (var i = 0; i < ch.length; i++) walk(ch[i]);
    })(node);
    return out.join('');
  }

  /* =========================================================================
   * 2. OOXML Color & Transform Engine (ECMA-376 Complete)
   * ========================================================================= */

  var PRESET_COLORS = {
    aliceblue:'F0F8FF',antiquewhite:'FAEBD7',aqua:'00FFFF',aquamarine:'7FFFD4',azure:'F0FFFF',
    beige:'F5F5DC',bisque:'FFE4C4',black:'000000',blanchedalmond:'FFEBCD',blue:'0000FF',
    blueviolet:'8A2BE2',brown:'A52A2A',burlywood:'DEB887',cadetblue:'5F9EA0',chartreuse:'7FFF00',
    chocolate:'D2691E',coral:'FF7F50',cornflowerblue:'6495ED',cornsilk:'FFF8DC',crimson:'DC143C',
    cyan:'00FFFF',darkblue:'00008B',darkcyan:'008B8B',darkgoldenrod:'B8860B',darkgray:'A9A9A9',
    darkgreen:'006400',darkgrey:'A9A9A9',darkkhaki:'BDB76B',darkmagenta:'8B008B',darkolivegreen:'556B2F',
    darkorange:'FF8C00',darkorchid:'9932CC',darkred:'8B0000',darksalmon:'E9967A',darkseagreen:'8FBC8F',
    darkslateblue:'483D8B',darkslategray:'2F4F4F',darkslategrey:'2F4F4F',darkturquoise:'00CED1',
    darkviolet:'9400D3',deeppink:'FF1493',deepskyblue:'00BFFF',dimgray:'696969',dimgrey:'696969',
    dkblue:'00008B',dkcyan:'008B8B',dkgoldenrod:'B8860B',dkgray:'A9A9A9',dkgreen:'006400',
    dkgrey:'A9A9A9',dkkhaki:'BDB76B',dkmagenta:'8B008B',dkolivegreen:'556B2F',dkorange:'FF8C00',
    dkorchid:'9932CC',dkred:'8B0000',dksalmon:'E9967A',dkseagreen:'8FBC8F',dkslateblue:'483D8B',
    dkslategray:'2F4F4F',dkslategrey:'2F4F4F',dkturquoise:'00CED1',dkviolet:'9400D3',
    dodgerblue:'1E90FF',firebrick:'B22222',floralwhite:'FFFAF0',forestgreen:'228B22',fuchsia:'FF00FF',
    gainsboro:'DCDCDC',ghostwhite:'F8F8FF',gold:'FFD700',goldenrod:'DAA520',gray:'808080',
    green:'008000',greenyellow:'ADFF2F',grey:'808080',honeydew:'F0FFF0',hotpink:'FF69B4',
    indianred:'CD5C5C',indigo:'4B0082',ivory:'FFFFF0',khaki:'F0E68C',lavender:'E6E6FA',
    lavenderblush:'FFF0F5',lawngreen:'7CFC00',lemonchiffon:'FFFACD',lightblue:'ADD8E6',
    lightcoral:'F08080',lightcyan:'E0FFFF',lightgoldenrodyellow:'FAFAD2',lightgray:'D3D3D3',
    lightgreen:'90EE90',lightgrey:'D3D3D3',lightpink:'FFB6C1',lightsalmon:'FFA07A',
    lightseagreen:'20B2AA',lightskyblue:'87CEFA',lightslategray:'778899',lightslategrey:'778899',
    lightsteelblue:'B0C4DE',lightyellow:'FFFFE0',lime:'00FF00',limegreen:'32CD32',linen:'FAF0E6',
    ltblue:'ADD8E6',ltcoral:'F08080',ltcyan:'E0FFFF',ltgoldenrodyellow:'FAFAD2',ltgray:'D3D3D3',
    ltgreen:'90EE90',ltgrey:'D3D3D3',ltpink:'FFB6C1',ltsalmon:'FFA07A',ltseagreen:'20B2AA',
    ltskyblue:'87CEFA',ltslategray:'778899',ltslategrey:'778899',ltsteelblue:'B0C4DE',ltyellow:'FFFFE0',
    magenta:'FF00FF',maroon:'800000',medaquamarine:'66CDAA',medblue:'0000CD',medorchid:'BA55D3',
    medpurple:'9370DB',medseagreen:'3CB371',medslateblue:'7B68EE',medspringgreen:'00FA9A',
    medturquoise:'48D1CC',mediumvioletred:'C71585',mediumaquamarine:'66CDAA',mediumblue:'0000CD',
    mediumorchid:'BA55D3',mediumpurple:'9370DB',mediumseagreen:'3CB371',mediumslateblue:'7B68EE',
    mediumspringgreen:'00FA9A',mediumturquoise:'48D1CC',midnightblue:'191970',mintcream:'F5FFFA',
    mistyrose:'FFE4E1',moccasin:'FFE4B5',navajowhite:'FFDEAD',navy:'000080',oldlace:'FDF5E6',
    olive:'808000',olivedrab:'6B8E23',orange:'FFA500',orangered:'FF4500',orchid:'DA70D6',
    palegoldenrod:'EEE8AA',palegreen:'98FB98',paleturquoise:'AFEEEE',palevioletred:'DB7093',
    papayawhip:'FFEFD5',peachpuff:'FFDAB9',peru:'CD853F',pink:'FFC0CB',plum:'DDA0DD',
    powderblue:'B0E0E6',purple:'800080',red:'FF0000',rosybrown:'BC8F8F',royalblue:'4169E1',
    saddlebrown:'8B4513',salmon:'FA8072',sandybrown:'F4A460',seagreen:'2E8B57',seashell:'FFF5EE',
    sienna:'A0522D',silver:'C0C0C0',skyblue:'87CEEB',slateblue:'6A5ACD',slategray:'708090',
    slategrey:'708090',snow:'FFFAFA',springgreen:'00FF7F',steelblue:'4682B4',tan:'D2B48C',
    teal:'008080',thistle:'D8BFD8',tomato:'FF6347',turquoise:'40E0D0',violet:'EE82EE',
    wheat:'F5DEB3',white:'FFFFFF',whitesmoke:'F5F5F5',yellow:'FFFF00',yellowgreen:'9ACD32'
  };

  var DEFAULT_CLRMAP = {
    bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2',
    accent1: 'accent1', accent2: 'accent2', accent3: 'accent3',
    accent4: 'accent4', accent5: 'accent5', accent6: 'accent6',
    hlink: 'hlink', folHlink: 'folHlink'
  };

  function clamp(v, lo, hi) { return v < lo ? lo : v > hi ? hi : v; }

  function hexToRgb(hex) {
    var h = String(hex || '').replace(/^#/, '');
    if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
    if (h.length < 6) return null;
    var r = parseInt(h.slice(0, 2), 16);
    var g = parseInt(h.slice(2, 4), 16);
    var b = parseInt(h.slice(4, 6), 16);
    var a = h.length >= 8 ? parseInt(h.slice(6, 8), 16) / 255 : 1;
    if (isNaN(r) || isNaN(g) || isNaN(b)) return null;
    return { r: r, g: g, b: b, a: isNaN(a) ? 1 : a };
  }

  function rgbToHsl(r, g, b) {
    r /= 255; g /= 255; b /= 255;
    var max = Math.max(r, g, b), min = Math.min(r, g, b);
    var h = 0, s = 0, l = (max + min) / 2;
    if (max !== min) {
      var d = max - min;
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h *= 60;
    }
    return { h: h, s: s, l: l };
  }

  function hslToRgb(h, s, l) {
    h = ((h % 360) + 360) % 360;
    s = clamp(s, 0, 1);
    l = clamp(l, 0, 1);
    if (s === 0) {
      var v = Math.round(l * 255);
      return { r: v, g: v, b: v };
    }
    var q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    var p = 2 * l - q;
    var hk = h / 360;
    function hue2rgb(t) {
      if (t < 0) t += 1;
      if (t > 1) t -= 1;
      if (t < 1 / 6) return p + (q - p) * 6 * t;
      if (t < 1 / 2) return q;
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
      return p;
    }
    return {
      r: Math.round(hue2rgb(hk + 1 / 3) * 255),
      g: Math.round(hue2rgb(hk) * 255),
      b: Math.round(hue2rgb(hk - 1 / 3) * 255)
    };
  }

  function rgbaToCss(c) {
    if (!c) return null;
    var r = clamp(Math.round(c.r), 0, 255);
    var g = clamp(Math.round(c.g), 0, 255);
    var b = clamp(Math.round(c.b), 0, 255);
    var a = c.a != null ? clamp(c.a, 0, 1) : 1;
    if (a >= 0.999) {
      return '#' + ((1 << 24) + (r << 16) + (g << 8) + b).toString(16).slice(1).toUpperCase();
    }
    return 'rgba(' + r + ',' + g + ',' + b + ',' + (Math.round(a * 1000) / 1000) + ')';
  }

  function applyColorTransforms(rgba, colorEl) {
    var c = { r: rgba.r, g: rgba.g, b: rgba.b, a: rgba.a != null ? rgba.a : 1 };
    var ch = elementChildrenRaw(colorEl);
    for (var i = 0; i < ch.length; i++) {
      var n = ch[i];
      var op = localName(n);
      var raw = attrInt(n, 'val', null);
      if (op === 'alpha' && raw !== null) {
        c.a = clamp(raw / 100000, 0, 1);
      } else if (op === 'alphaMod' && raw !== null) {
        c.a = clamp(c.a * (raw / 100000), 0, 1);
      } else if (op === 'alphaOff' && raw !== null) {
        c.a = clamp(c.a + raw / 100000, 0, 1);
      } else if (op === 'tint' && raw !== null) {
        var t = clamp(raw / 100000, 0, 1);
        c.r = c.r * t + 255 * (1 - t);
        c.g = c.g * t + 255 * (1 - t);
        c.b = c.b * t + 255 * (1 - t);
      } else if (op === 'shade' && raw !== null) {
        var sh = clamp(raw / 100000, 0, 1);
        c.r *= sh; c.g *= sh; c.b *= sh;
      } else if ((op === 'lumMod' || op === 'lumOff' || op === 'satMod' || op === 'satOff' || op === 'hueMod' || op === 'hueOff') && raw !== null) {
        var hsl = rgbToHsl(c.r, c.g, c.b);
        if (op === 'lumMod') hsl.l = clamp(hsl.l * (raw / 100000), 0, 1);
        else if (op === 'lumOff') hsl.l = clamp(hsl.l + raw / 100000, 0, 1);
        else if (op === 'satMod') hsl.s = clamp(hsl.s * (raw / 100000), 0, 1);
        else if (op === 'satOff') hsl.s = clamp(hsl.s + raw / 100000, 0, 1);
        else if (op === 'hueMod') hsl.h = (hsl.h * (raw / 100000)) % 360;
        else if (op === 'hueOff') hsl.h = (hsl.h + raw / 60000) % 360;
        var rgb = hslToRgb(hsl.h, hsl.s, hsl.l);
        c.r = rgb.r; c.g = rgb.g; c.b = rgb.b;
      } else if (op === 'comp') {
        var mx = Math.max(c.r, c.g, c.b), mn = Math.min(c.r, c.g, c.b), sm = mx + mn;
        c.r = sm - c.r; c.g = sm - c.g; c.b = sm - c.b;
      } else if (op === 'inv') {
        c.r = 255 - c.r; c.g = 255 - c.g; c.b = 255 - c.b;
      } else if (op === 'gray') {
        var gr = 0.2126 * c.r + 0.7152 * c.g + 0.0722 * c.b;
        c.r = gr; c.g = gr; c.b = gr;
      } else if (op === 'redMod' && raw !== null) {
        c.r = clamp(c.r * (raw / 100000), 0, 255);
      } else if (op === 'greenMod' && raw !== null) {
        c.g = clamp(c.g * (raw / 100000), 0, 255);
      } else if (op === 'blueMod' && raw !== null) {
        c.b = clamp(c.b * (raw / 100000), 0, 255);
      }
    }
    c.css = rgbaToCss(c);
    return c;
  }

  function resolveColorNode(containerEl, themeCtx, phClr) {
    if (!containerEl) return null;
    var node = containerEl;
    var tag = localName(node);
    if (tag !== 'srgbClr' && tag !== 'schemeClr' && tag !== 'prstClr' && tag !== 'sysClr' && tag !== 'scrgbClr' && tag !== 'hslClr') {
      node = kid(containerEl, 'srgbClr') || kid(containerEl, 'schemeClr') ||
             kid(containerEl, 'prstClr') || kid(containerEl, 'sysClr') ||
             kid(containerEl, 'scrgbClr') || kid(containerEl, 'hslClr');
      if (!node) return null;
      tag = localName(node);
    }
    var base = null;
    if (tag === 'srgbClr') {
      base = hexToRgb(attr(node, 'val'));
    } else if (tag === 'schemeClr') {
      var sv = attr(node, 'val') || '';
      if (sv === 'phClr') {
        base = phClr ? { r: phClr.r, g: phClr.g, b: phClr.b, a: phClr.a } : { r: 0, g: 0, b: 0, a: 1 };
      } else {
        var clrMap = (themeCtx && themeCtx.clrMap) || DEFAULT_CLRMAP;
        var mapped = clrMap[sv] || DEFAULT_CLRMAP[sv] || sv;
        var scheme = (themeCtx && themeCtx.theme && themeCtx.theme.clrScheme) || {};
        var hex = scheme[mapped] || scheme[sv] ||
          (mapped === 'lt1' ? 'FFFFFF' : mapped === 'dk1' ? '000000' : mapped === 'lt2' ? 'E7E6E6' : mapped === 'dk2' ? '44546A' : '4472C4');
        base = hexToRgb(hex);
      }
    } else if (tag === 'prstClr') {
      var pv = (attr(node, 'val') || '').toLowerCase();
      base = hexToRgb(PRESET_COLORS[pv] || '000000');
    } else if (tag === 'sysClr') {
      var last = attr(node, 'lastClr');
      var sysVal = attr(node, 'val') || '';
      base = hexToRgb(last || (sysVal === 'window' ? 'FFFFFF' : '000000'));
    } else if (tag === 'scrgbClr') {
      base = {
        r: clamp(attrInt(node, 'r', 0) / 100000 * 255, 0, 255),
        g: clamp(attrInt(node, 'g', 0) / 100000 * 255, 0, 255),
        b: clamp(attrInt(node, 'b', 0) / 100000 * 255, 0, 255),
        a: 1
      };
    } else if (tag === 'hslClr') {
      var h = attrInt(node, 'hue', 0) / 60000;
      var s = attrInt(node, 'sat', 0) / 100000;
      var l = attrInt(node, 'lum', 0) / 100000;
      var rgb = hslToRgb(h, s, l);
      base = { r: rgb.r, g: rgb.g, b: rgb.b, a: 1 };
    }
    if (!base) return null;
    return applyColorTransforms(base, node);
  }

  function modulateFillModeColor(rgba, fillMode) {
    if (!rgba) return null;
    if (fillMode === 0 || fillMode === 'norm') return rgba;
    var c = { r: rgba.r, g: rgba.g, b: rgba.b, a: rgba.a };
    if (fillMode === 2 || fillMode === 'darken') { c.r *= 0.6; c.g *= 0.6; c.b *= 0.6; }
    else if (fillMode === 3 || fillMode === 'darkenLess') { c.r *= 0.8; c.g *= 0.8; c.b *= 0.8; }
    else if (fillMode === 4 || fillMode === 'lighten') { c.r += (255 - c.r) * 0.4; c.g += (255 - c.g) * 0.4; c.b += (255 - c.b) * 0.4; }
    else if (fillMode === 5 || fillMode === 'lightenLess') { c.r += (255 - c.r) * 0.2; c.g += (255 - c.g) * 0.2; c.b += (255 - c.b) * 0.2; }
    c.css = rgbaToCss(c);
    return c;
  }

  /* =========================================================================
   * 3. ECMA-376 Preset Shape + custGeom Geometry Engine (186 Shapes -> Path2D)
   * ========================================================================= */

  var ANGLE_CONSTS = {
    cd2: 10800000, cd4: 5400000, cd8: 2700000,
    '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000,
    cd6: 1800000, '5cd6': 9000000
  };

  function ooxmlRad(a60000) {
    return (a60000 * DEG_PER_OOXML) * (Math.PI / 180);
  }

  function makeGeomEnv(w, h) {
    var ss = Math.min(w, h);
    var ls = Math.max(w, h);
    var env = {
      l: 0, t: 0, r: w, b: h,
      hc: w / 2, vc: h / 2,
      w: w, h: h, wd2: w / 2, hd2: h / 2,
      ss: ss, ls: ls, ssd2: ss / 2,
      cd2: 10800000, cd4: 5400000, cd8: 2700000,
      '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000,
      cd6: 1800000, '5cd6': 9000000
    };
    return env;
  }

  function lookupGeomVal(tok, env) {
    if (tok === undefined || tok === null || tok === '') return 0;
    var n = Number(tok);
    if (!isNaN(n) && tok !== '') return n;
    if (Object.prototype.hasOwnProperty.call(env, tok)) return env[tok];
    var m = /^(w|h|ss|ls)d(\d+)$/.exec(tok);
    if (m) {
      var base = m[1] === 'w' ? env.w : m[1] === 'h' ? env.h : m[1] === 'ss' ? env.ss : env.ls;
      var div = Number(m[2]) || 1;
      var v = base / div;
      env[tok] = v;
      return v;
    }
    if (Object.prototype.hasOwnProperty.call(ANGLE_CONSTS, tok)) return ANGLE_CONSTS[tok];
    return 0;
  }

  function evalGeomFmla(fmla, env) {
    var toks = String(fmla || '').trim().split(/\s+/);
    var op = toks[0];
    var a = function () { return lookupGeomVal(toks[1], env); };
    var b = function () { return lookupGeomVal(toks[2], env); };
    var c = function () { return lookupGeomVal(toks[3], env); };
    switch (op) {
      case 'val': return a();
      case '*/': { var cv = c(); return cv === 0 ? 0 : (a() * b()) / cv; }
      case '+-': return a() + b() - c();
      case '+/': { var cv2 = c(); return cv2 === 0 ? 0 : (a() + b()) / cv2; }
      case '?:': return a() > 0 ? b() : c();
      case 'abs': return Math.abs(a());
      case 'min': return Math.min(a(), b());
      case 'max': return Math.max(a(), b());
      case 'pin': return Math.min(Math.max(b(), a()), c());
      case 'sqrt': return Math.sqrt(Math.max(0, a()));
      case 'sin': return a() * Math.sin(ooxmlRad(b()));
      case 'cos': return a() * Math.cos(ooxmlRad(b()));
      case 'tan': return a() * Math.tan(ooxmlRad(b()));
      case 'at2': return (Math.atan2(b(), a()) * 180 / Math.PI) * 60000;
      case 'cat2': return a() * Math.cos(Math.atan2(c(), b()));
      case 'sat2': return a() * Math.sin(Math.atan2(c(), b()));
      case 'mod': { var x = a(), y = b(), z = c(); return Math.sqrt(x * x + y * y + z * z); }
      default: return lookupGeomVal(op, env);
    }
  }

  function round2(v) { return Math.round(v * 100) / 100; }

  // Emit SVG arc command(s) for OOXML arcTo; splits full 360-deg arcs into two 180-deg arcs
  // so Canvas Path2D never drops full circles/ellipses!
  function appendArcSvg(cx, cy, wr, hr, st, sw) {
    if (!(wr > 0) || !(hr > 0) || Math.abs(sw) < 1e-3) {
      return { d: '', ex: cx, ey: cy };
    }
    var stRad = ooxmlRad(st);
    var ctrX = cx - wr * Math.cos(stRad);
    var ctrY = cy - hr * Math.sin(stRad);
    // Split full-circle (>= 359.98 deg) into two halves so start != end in SVG Arc
    if (Math.abs(sw) >= 21599000) {
      var half = sw / 2;
      var midRad = ooxmlRad(st + half);
      var mx = ctrX + wr * Math.cos(midRad);
      var my = ctrY + hr * Math.sin(midRad);
      var endRadFull = ooxmlRad(st + sw);
      var fx = ctrX + wr * Math.cos(endRadFull);
      var fy = ctrY + hr * Math.sin(endRadFull);
      var sweepF = sw > 0 ? 1 : 0;
      var dFull = 'A' + round2(wr) + ' ' + round2(hr) + ' 0 0 ' + sweepF + ' ' + round2(mx) + ' ' + round2(my) +
                  'A' + round2(wr) + ' ' + round2(hr) + ' 0 0 ' + sweepF + ' ' + round2(fx) + ' ' + round2(fy);
      return { d: dFull, ex: fx, ey: fy };
    }
    var endRad = ooxmlRad(st + sw);
    var ex = ctrX + wr * Math.cos(endRad);
    var ey = ctrY + hr * Math.sin(endRad);
    var large = Math.abs(sw) > 10800000 ? 1 : 0;
    var sweep = sw > 0 ? 1 : 0;
    return {
      d: 'A' + round2(wr) + ' ' + round2(hr) + ' 0 ' + large + ' ' + sweep + ' ' + round2(ex) + ' ' + round2(ey),
      ex: ex,
      ey: ey
    };
  }

  function evalCompactPathCmds(cmdStr, env, pw, ph, w, h) {
    var sx = pw ? w / pw : 1;
    var sy = ph ? h / ph : 1;
    var parts = cmdStr.split(';');
    var d = '';
    var cx = 0, cy = 0;
    var firstPt = null, lastPt = null, secondPt = null, prevPt = null;
    function gv(tok) {
      if (tok.indexOf('|') >= 0) return evalGeomFmla(tok.replace(/\|/g, ' '), env);
      return lookupGeomVal(tok, env);
    }
    for (var i = 0; i < parts.length; i++) {
      var p = parts[i];
      if (!p) continue;
      var toks = p.split(' ');
      var op = toks[0];
      if (op === 'M') {
        cx = gv(toks[1]) * sx; cy = gv(toks[2]) * sy;
        d += 'M' + round2(cx) + ' ' + round2(cy);
        if (!firstPt) firstPt = [cx, cy];
        prevPt = lastPt; lastPt = [cx, cy];
      } else if (op === 'L') {
        var nx = gv(toks[1]) * sx, ny = gv(toks[2]) * sy;
        d += 'L' + round2(nx) + ' ' + round2(ny);
        if (firstPt && !secondPt) secondPt = [nx, ny];
        prevPt = [cx, cy]; cx = nx; cy = ny; lastPt = [cx, cy];
      } else if (op === 'C') {
        var x1 = gv(toks[1]) * sx, y1 = gv(toks[2]) * sy;
        var x2 = gv(toks[3]) * sx, y2 = gv(toks[4]) * sy;
        var x3 = gv(toks[5]) * sx, y3 = gv(toks[6]) * sy;
        d += 'C' + round2(x1) + ' ' + round2(y1) + ' ' + round2(x2) + ' ' + round2(y2) + ' ' + round2(x3) + ' ' + round2(y3);
        if (firstPt && !secondPt) secondPt = [x1, y1];
        prevPt = [x2, y2]; cx = x3; cy = y3; lastPt = [cx, cy];
      } else if (op === 'Q') {
        var qx1 = gv(toks[1]) * sx, qy1 = gv(toks[2]) * sy;
        var qx2 = gv(toks[3]) * sx, qy2 = gv(toks[4]) * sy;
        d += 'Q' + round2(qx1) + ' ' + round2(qy1) + ' ' + round2(qx2) + ' ' + round2(qy2);
        if (firstPt && !secondPt) secondPt = [qx1, qy1];
        prevPt = [qx1, qy1]; cx = qx2; cy = qy2; lastPt = [cx, cy];
      } else if (op === 'A') {
        var wr = gv(toks[1]) * sx;
        var hr = gv(toks[2]) * sy;
        var st = gv(toks[3]);
        var sw = gv(toks[4]);
        var arc = appendArcSvg(cx, cy, wr, hr, st, sw);
        d += arc.d;
        prevPt = [cx, cy]; cx = arc.ex; cy = arc.ey; lastPt = [cx, cy];
      } else if (op === 'Z') {
        d += 'Z';
      }
    }
    return { d: d, firstPt: firstPt, secondPt: secondPt, prevPt: prevPt, lastPt: lastPt };
  }

  function parseAvOverrides(avLstEl) {
    var ov = {};
    if (!avLstEl) return ov;
    var gds = kids(avLstEl, 'gd');
    for (var i = 0; i < gds.length; i++) {
      var name = attr(gds[i], 'name');
      var fmla = attr(gds[i], 'fmla') || '';
      var m = /^val\s+(-?\d+(?:\.\d+)?)$/.exec(fmla.trim());
      if (name && m) ov[name] = parseFloat(m[1]);
    }
    return ov;
  }

  function evalPresetGeom(prstName, w, h, avOverrides) {
    var table = global.SV_PRESET_SHAPES || (typeof SV_PRESET_SHAPES !== 'undefined' ? SV_PRESET_SHAPES : null);
    var def = table && table[prstName];
    if (!def) {
      return {
        segs: [{ d: 'M0 0L' + round2(w) + ' 0L' + round2(w) + ' ' + round2(h) + 'L0 ' + round2(h) + 'Z', fillMode: 0, stroke: 1 }],
        textRect: [0, 0, w, h]
      };
    }
    var env = makeGeomEnv(w, h);
    // 1. Default avLst
    if (def[0]) {
      var avPairs = def[0].split(',');
      for (var i = 0; i < avPairs.length; i++) {
        var eq = avPairs[i].indexOf('=');
        if (eq > 0) env[avPairs[i].slice(0, eq)] = evalGeomFmla(avPairs[i].slice(eq + 1), env);
      }
    }
    // 2. Shape-specific avOverrides
    if (avOverrides) {
      Object.keys(avOverrides).forEach(function (k) {
        if (avOverrides[k] !== undefined && avOverrides[k] !== null) env[k] = avOverrides[k];
      });
    }
    // 3. gdLst formulas
    if (def[1]) {
      var gdPairs = def[1].split(',');
      for (var j = 0; j < gdPairs.length; j++) {
        var geq = gdPairs[j].indexOf('=');
        if (geq > 0) env[gdPairs[j].slice(0, geq)] = evalGeomFmla(gdPairs[j].slice(geq + 1), env);
      }
    }
    // 4. Paths
    var segs = [];
    var rawPaths = def[2] || [];
    for (var k = 0; k < rawPaths.length; k++) {
      var rp = rawPaths[k];
      var cmdStr = rp[0];
      var fillMode = rp.length > 1 ? rp[1] : 0;
      var stroke = rp.length > 2 ? rp[2] : 1;
      var pw = rp.length > 3 ? rp[3] : 0;
      var ph = rp.length > 4 ? rp[4] : 0;
      var res = evalCompactPathCmds(cmdStr, env, pw, ph, w, h);
      if (res.d) {
        segs.push({
          d: res.d,
          fillMode: fillMode,
          stroke: stroke,
          firstPt: res.firstPt,
          secondPt: res.secondPt,
          prevPt: res.prevPt,
          lastPt: res.lastPt
        });
      }
    }
    // 5. Text inscribing rectangle
    var textRect = [0, 0, w, h];
    if (def[3]) {
      var rtoks = def[3].split(' ');
      if (rtoks.length === 4) {
        var rl = lookupGeomVal(rtoks[0], env);
        var rt = lookupGeomVal(rtoks[1], env);
        var rr = lookupGeomVal(rtoks[2], env);
        var rb = lookupGeomVal(rtoks[3], env);
        if (rr > rl && rb > rt) textRect = [rl, rt, rr, rb];
      }
    }
    return { segs: segs, textRect: textRect };
  }

  function evalCustGeom(custEl, w, h) {
    var env = makeGeomEnv(w, h);
    var avLst = kid(custEl, 'avLst');
    if (avLst) {
      var avGds = kids(avLst, 'gd');
      for (var i = 0; i < avGds.length; i++) {
        var n = attr(avGds[i], 'name');
        if (n) env[n] = evalGeomFmla(attr(avGds[i], 'fmla') || '0', env);
      }
    }
    var gdLst = kid(custEl, 'gdLst');
    if (gdLst) {
      var gds = kids(gdLst, 'gd');
      for (var j = 0; j < gds.length; j++) {
        var gn = attr(gds[j], 'name');
        if (gn) env[gn] = evalGeomFmla(attr(gds[j], 'fmla') || '0', env);
      }
    }
    var FILL_MAP = { norm: 0, none: 1, darken: 2, darkenLess: 3, lighten: 4, lightenLess: 5 };
    var segs = [];
    var pathLst = kid(custEl, 'pathLst');
    if (pathLst) {
      var paths = kids(pathLst, 'path');
      for (var k = 0; k < paths.length; k++) {
        var pEl = paths[k];
        var pw = attrFloat(pEl, 'w', 0);
        var ph = attrFloat(pEl, 'h', 0);
        var sx = pw > 0 ? w / pw : (w > 0 ? 1 / EMU_PER_PT : 1);
        var sy = ph > 0 ? h / ph : (h > 0 ? 1 / EMU_PER_PT : 1);
        // Wait: if pw and ph are omitted on a:path, coordinates are in EMU relative to shape!
        // Unless they are guide names referencing w/h (which are already in pt!).
        var useEmu = !(pw > 0) && !(ph > 0);
        var fillStr = attr(pEl, 'fill') || 'norm';
        var fillMode = Object.prototype.hasOwnProperty.call(FILL_MAP, fillStr) ? FILL_MAP[fillStr] : 0;
        var strokeAttr = attr(pEl, 'stroke');
        var stroke = (strokeAttr === '0' || strokeAttr === 'false') ? 0 : 1;
        var d = '';
        var cx = 0, cy = 0;
        var firstPt = null, secondPt = null, prevPt = null, lastPt = null;
        var coordVal = function (raw, scale, isEmuAxis) {
          if (raw === null || raw === '') return 0;
          var num = Number(raw);
          if (!isNaN(num)) return isEmuAxis ? (num / EMU_PER_PT) : (num * scale);
          return lookupGeomVal(raw, env) * (isEmuAxis ? 1 : scale);
        };
        var cmds = elementChildrenRaw(pEl);
        for (var ci = 0; ci < cmds.length; ci++) {
          var c = cmds[ci];
          var cn = localName(c);
          if (cn === 'moveTo') {
            var pt = kid(c, 'pt');
            if (!pt) continue;
            cx = coordVal(attr(pt, 'x'), sx, useEmu);
            cy = coordVal(attr(pt, 'y'), sy, useEmu);
            d += 'M' + round2(cx) + ' ' + round2(cy);
            if (!firstPt) firstPt = [cx, cy];
            prevPt = lastPt; lastPt = [cx, cy];
          } else if (cn === 'lnTo') {
            var lpt = kid(c, 'pt');
            if (!lpt) continue;
            var nx = coordVal(attr(lpt, 'x'), sx, useEmu);
            var ny = coordVal(attr(lpt, 'y'), sy, useEmu);
            d += 'L' + round2(nx) + ' ' + round2(ny);
            if (firstPt && !secondPt) secondPt = [nx, ny];
            prevPt = [cx, cy]; cx = nx; cy = ny; lastPt = [cx, cy];
          } else if (cn === 'cubicBezTo') {
            var cpts = kids(c, 'pt');
            if (cpts.length === 3) {
              var x1 = coordVal(attr(cpts[0], 'x'), sx, useEmu), y1 = coordVal(attr(cpts[0], 'y'), sy, useEmu);
              var x2 = coordVal(attr(cpts[1], 'x'), sx, useEmu), y2 = coordVal(attr(cpts[1], 'y'), sy, useEmu);
              var x3 = coordVal(attr(cpts[2], 'x'), sx, useEmu), y3 = coordVal(attr(cpts[2], 'y'), sy, useEmu);
              d += 'C' + round2(x1) + ' ' + round2(y1) + ' ' + round2(x2) + ' ' + round2(y2) + ' ' + round2(x3) + ' ' + round2(y3);
              if (firstPt && !secondPt) secondPt = [x1, y1];
              prevPt = [x2, y2]; cx = x3; cy = y3; lastPt = [cx, cy];
            }
          } else if (cn === 'quadBezTo') {
            var qpts = kids(c, 'pt');
            if (qpts.length === 2) {
              var qx1 = coordVal(attr(qpts[0], 'x'), sx, useEmu), qy1 = coordVal(attr(qpts[0], 'y'), sy, useEmu);
              var qx2 = coordVal(attr(qpts[1], 'x'), sx, useEmu), qy2 = coordVal(attr(qpts[1], 'y'), sy, useEmu);
              d += 'Q' + round2(qx1) + ' ' + round2(qy1) + ' ' + round2(qx2) + ' ' + round2(qy2);
              if (firstPt && !secondPt) secondPt = [qx1, qy1];
              prevPt = [qx1, qy1]; cx = qx2; cy = qy2; lastPt = [cx, cy];
            }
          } else if (cn === 'arcTo') {
            var wr = coordVal(attr(c, 'wR'), sx, useEmu);
            var hr = coordVal(attr(c, 'hR'), sy, useEmu);
            var st = lookupGeomVal(attr(c, 'stAng'), env);
            var sw = lookupGeomVal(attr(c, 'swAng'), env);
            var arc = appendArcSvg(cx, cy, wr, hr, st, sw);
            d += arc.d;
            prevPt = [cx, cy]; cx = arc.ex; cy = arc.ey; lastPt = [cx, cy];
          } else if (cn === 'close') {
            d += 'Z';
          }
        }
        if (d) segs.push({ d: d, fillMode: fillMode, stroke: stroke, firstPt: firstPt, secondPt: secondPt, prevPt: prevPt, lastPt: lastPt });
      }
    }
    var textRect = [0, 0, w, h];
    var rEl = kid(custEl, 'rect');
    if (rEl) {
      var rl = lookupGeomVal(attr(rEl, 'l') || 'l', env);
      var rt = lookupGeomVal(attr(rEl, 't') || 't', env);
      var rr = lookupGeomVal(attr(rEl, 'r') || 'r', env);
      var rb = lookupGeomVal(attr(rEl, 'b') || 'b', env);
      if (rr > rl && rb > rt) textRect = [rl, rt, rr, rb];
    }
    if (!segs.length) return evalPresetGeom('rect', w, h, null);
    return { segs: segs, textRect: textRect };
  }

  /* =========================================================================
   * 4. Font Stack Mapping & Theme Font Resolution
   * ========================================================================= */

  var FONT_FALLBACKS = {
    'calibri': '"Calibri", "Carlito", "Helvetica Neue", Arial, sans-serif',
    'calibri light': '"Calibri Light", "Calibri", "Helvetica Neue", Arial, sans-serif',
    'cambria': '"Cambria", "Caladea", Georgia, "Times New Roman", serif',
    'segoe ui': '"Segoe UI", -apple-system, BlinkMacSystemFont, "Helvetica Neue", Arial, sans-serif',
    'arial': 'Arial, "Helvetica Neue", Helvetica, sans-serif',
    'arial black': '"Arial Black", "Helvetica Neue", Arial, sans-serif',
    'helvetica': '"Helvetica Neue", Helvetica, Arial, sans-serif',
    'helvetica neue': '"Helvetica Neue", Helvetica, Arial, sans-serif',
    'verdana': 'Verdana, Geneva, sans-serif',
    'tahoma': 'Tahoma, Geneva, Verdana, sans-serif',
    'trebuchet ms': '"Trebuchet MS", Helvetica, sans-serif',
    'georgia': 'Georgia, "Times New Roman", serif',
    'times new roman': '"Times New Roman", Times, Georgia, serif',
    'courier new': '"Courier New", Courier, Menlo, monospace',
    'consolas': 'Consolas, Menlo, Monaco, "Courier New", monospace',
    'comic sans ms': '"Comic Sans MS", "Marker Felt", cursive',
    'impact': 'Impact, "Arial Black", sans-serif',
    'microsoft yahei': '"Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans SC", sans-serif',
    '微软雅黑': '"Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans SC", sans-serif',
    'pingfang sc': '"PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", "Noto Sans SC", sans-serif',
    'simhei': '"SimHei", "Heiti SC", "PingFang SC", "Microsoft YaHei", sans-serif',
    '黑体': '"SimHei", "Heiti SC", "PingFang SC", "Microsoft YaHei", sans-serif',
    'simsun': '"SimSun", "Songti SC", "STSong", "Noto Serif SC", serif',
    '宋体': '"SimSun", "Songti SC", "STSong", "Noto Serif SC", serif',
    'nsimsun': '"NSimSun", "SimSun", "Songti SC", "STSong", serif',
    '新宋体': '"NSimSun", "SimSun", "Songti SC", "STSong", serif',
    'kaiti': '"KaiTi", "Kaiti SC", "STKaiti", serif',
    '楷体': '"KaiTi", "Kaiti SC", "STKaiti", serif',
    'fangsong': '"FangSong", "FangSong SC", "STFangsong", serif',
    '仿宋': '"FangSong", "FangSong SC", "STFangsong", serif',
    'dengxian': '"DengXian", "PingFang SC", "Microsoft YaHei", sans-serif',
    '等线': '"DengXian", "PingFang SC", "Microsoft YaHei", sans-serif',
    'misans': '"MiSans", "PingFang SC", "Microsoft YaHei", sans-serif',
    'noto sans sc': '"Noto Sans SC", "PingFang SC", "Microsoft YaHei", sans-serif',
    '思源黑体': '"Source Han Sans SC", "Noto Sans SC", "PingFang SC", "Microsoft YaHei", sans-serif',
    '思源宋体': '"Source Han Serif SC", "Songti SC", "SimSun", serif'
  };

  function resolveThemeTypeface(tf, fontScheme) {
    if (!tf) return '';
    if (tf === '+mj-lt') return (fontScheme && fontScheme.majorLatin) || 'Arial';
    if (tf === '+mn-lt') return (fontScheme && fontScheme.minorLatin) || 'Arial';
    if (tf === '+mj-ea') return (fontScheme && fontScheme.majorEa) || 'PingFang SC';
    if (tf === '+mn-ea') return (fontScheme && fontScheme.minorEa) || 'PingFang SC';
    if (tf === '+mj-cs') return (fontScheme && fontScheme.majorCs) || (fontScheme && fontScheme.majorLatin) || 'Arial';
    if (tf === '+mn-cs') return (fontScheme && fontScheme.minorCs) || (fontScheme && fontScheme.minorLatin) || 'Arial';
    return tf;
  }

  function buildCssFontStack(latinTf, eaTf, fontScheme) {
    var lt = resolveThemeTypeface(latinTf, fontScheme);
    var ea = resolveThemeTypeface(eaTf, fontScheme);
    var parts = [];
    function pushMapped(name) {
      if (!name) return;
      var low = name.trim().toLowerCase();
      if (FONT_FALLBACKS[low]) {
        parts.push(FONT_FALLBACKS[low]);
      } else {
        var clean = name.replace(/["']/g, '');
        parts.push('"' + clean + '"');
      }
    }
    if (lt) pushMapped(lt);
    if (ea && ea.toLowerCase() !== (lt || '').toLowerCase()) pushMapped(ea);
    if (!parts.length) {
      return '"PingFang SC", "Microsoft YaHei", "Helvetica Neue", Arial, sans-serif';
    }
    return parts.join(', ') + ', "PingFang SC", "Microsoft YaHei", Arial, sans-serif';
  }

  /* =========================================================================
   * 5. Theme, Master, Layout, TableStyle & Text Style Cascade Parsers
   * ========================================================================= */

  function parseThemeXml(root) {
    var theme = {
      clrScheme: {
        dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6',
        accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5',
        accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47',
        hlink: '0563C1', folHlink: '954F72'
      },
      fontScheme: {
        majorLatin: 'Calibri Light', majorEa: 'PingFang SC', majorCs: 'Calibri Light',
        minorLatin: 'Calibri', minorEa: 'PingFang SC', minorCs: 'Calibri'
      },
      fmtScheme: { fillStyles: [], bgFillStyles: [], lnStyles: [], effectStyles: [] }
    };
    if (!root) return theme;
    var te = kid(root, 'themeElements');
    if (!te) return theme;

    // Color scheme
    var cs = kid(te, 'clrScheme');
    if (cs) {
      var csKids = elementChildrenRaw(cs);
      for (var i = 0; i < csKids.length; i++) {
        var cNode = csKids[i];
        var cname = localName(cNode);
        var srgb = kid(cNode, 'srgbClr');
        var sys = kid(cNode, 'sysClr');
        if (srgb && attr(srgb, 'val')) theme.clrScheme[cname] = attr(srgb, 'val').toUpperCase();
        else if (sys && attr(sys, 'lastClr')) theme.clrScheme[cname] = attr(sys, 'lastClr').toUpperCase();
      }
    }

    // Font scheme (checks <a:font script="Hans"> when <a:ea typeface=""/> is empty!)
    var fs = kid(te, 'fontScheme');
    if (fs) {
      var parseFontGroup = function (grp, prefix) {
        if (!grp) return;
        var lat = kid(grp, 'latin');
        var ea = kid(grp, 'ea');
        var csEl = kid(grp, 'cs');
        if (lat && attr(lat, 'typeface')) theme.fontScheme[prefix + 'Latin'] = attr(lat, 'typeface');
        var eaTf = ea ? attr(ea, 'typeface') : '';
        if (!eaTf) {
          var fList = kids(grp, 'font');
          for (var fi = 0; fi < fList.length; fi++) {
            if (attr(fList[fi], 'script') === 'Hans' && attr(fList[fi], 'typeface')) {
              eaTf = attr(fList[fi], 'typeface');
              break;
            }
          }
        }
        if (eaTf) theme.fontScheme[prefix + 'Ea'] = eaTf;
        if (csEl && attr(csEl, 'typeface')) theme.fontScheme[prefix + 'Cs'] = attr(csEl, 'typeface');
      };
      parseFontGroup(kid(fs, 'majorFont'), 'major');
      parseFontGroup(kid(fs, 'minorFont'), 'minor');
    }

    // Format scheme (fillStyleLst, bgFillStyleLst, lnStyleLst, effectStyleLst)
    var fmt = kid(te, 'fmtScheme');
    if (fmt) {
      var fl = kid(fmt, 'fillStyleLst');
      if (fl) theme.fmtScheme.fillStyles = elementChildrenRaw(fl);
      var bfl = kid(fmt, 'bgFillStyleLst');
      if (bfl) theme.fmtScheme.bgFillStyles = elementChildrenRaw(bfl);
      var ll = kid(fmt, 'lnStyleLst');
      if (ll) theme.fmtScheme.lnStyles = kids(ll, 'ln');
      var el = kid(fmt, 'effectStyleLst');
      if (el) theme.fmtScheme.effectStyles = kids(el, 'effectStyle');
    }
    return theme;
  }

  function parseClrMap(el, baseMap) {
    var out = Object.assign({}, baseMap || DEFAULT_CLRMAP);
    if (!el) return out;
    var keys = Object.keys(DEFAULT_CLRMAP);
    for (var i = 0; i < keys.length; i++) {
      var v = attr(el, keys[i]);
      if (v) out[keys[i]] = v;
    }
    return out;
  }

  function parseClrMapOvr(root, baseMap) {
    var ovr = kid(root, 'clrMapOvr');
    if (!ovr) return baseMap;
    var override = kid(ovr, 'overrideClrMapping');
    if (override) return parseClrMap(override, baseMap);
    return baseMap;
  }

  function parseRPr(rPrEl) {
    if (!rPrEl) return null;
    var r = {};
    var sz = attrInt(rPrEl, 'sz', null);
    if (sz !== null && sz > 0) r.fontSize = sz / 100;
    var b = attr(rPrEl, 'b');
    if (b !== null) r.bold = (b === '1' || b === 'true');
    var it = attr(rPrEl, 'i');
    if (it !== null) r.italic = (it === '1' || it === 'true');
    var u = attr(rPrEl, 'u');
    if (u !== null) r.underline = (u !== 'none' && u !== '0');
    var st = attr(rPrEl, 'strike');
    if (st !== null) r.strike = (st !== 'noStrike' && st !== 'none' && st !== '0');
    var cap = attr(rPrEl, 'cap');
    if (cap !== null) r.cap = cap;
    var spc = attrInt(rPrEl, 'spc', null);
    if (spc !== null) r.letterSpacing = spc / 100;
    var bl = attrInt(rPrEl, 'baseline', null);
    if (bl !== null) r.baseline = bl;

    var lat = kid(rPrEl, 'latin');
    if (lat && attr(lat, 'typeface')) r.latinFont = attr(lat, 'typeface');
    var ea = kid(rPrEl, 'ea');
    if (ea && attr(ea, 'typeface')) r.eaFont = attr(ea, 'typeface');

    var solid = kid(rPrEl, 'solidFill');
    var grad = kid(rPrEl, 'gradFill');
    var noFill = kid(rPrEl, 'noFill');
    if (solid) r.fillEl = solid;
    else if (grad) r.gradFillEl = grad;
    else if (noFill) r.noFill = true;

    var hl = kid(rPrEl, 'highlight');
    if (hl) r.highlightEl = hl;

    var eff = kid(rPrEl, 'effectLst');
    if (eff) {
      var sh = kid(eff, 'outerShdw');
      if (sh) r.shadowEl = sh;
    }
    return r;
  }

  function parseSpacingNode(node) {
    if (!node) return null;
    var pct = kid(node, 'spcPct');
    if (pct) return { type: 'pct', val: attrInt(pct, 'val', 100000) / 100000 };
    var pts = kid(node, 'spcPts');
    if (pts) return { type: 'pts', val: attrInt(pts, 'val', 0) / 100 };
    return null;
  }

  function parsePPr(pPrEl) {
    if (!pPrEl) return null;
    var p = {};
    var algn = attr(pPrEl, 'algn');
    if (algn) p.algn = algn;
    var lvl = attrInt(pPrEl, 'lvl', null);
    if (lvl !== null) p.lvl = lvl;
    var marL = attrInt(pPrEl, 'marL', null);
    if (marL !== null) p.marL = marL / EMU_PER_PT;
    var marR = attrInt(pPrEl, 'marR', null);
    if (marR !== null) p.marR = marR / EMU_PER_PT;
    var indent = attrInt(pPrEl, 'indent', null);
    if (indent !== null) p.indent = indent / EMU_PER_PT;
    var lnSpc = parseSpacingNode(kid(pPrEl, 'lnSpc'));
    if (lnSpc) p.lnSpc = lnSpc;
    var spcBef = parseSpacingNode(kid(pPrEl, 'spcBef'));
    if (spcBef) p.spcBef = spcBef;
    var spcAft = parseSpacingNode(kid(pPrEl, 'spcAft'));
    if (spcAft) p.spcAft = spcAft;

    // Bullets
    if (kid(pPrEl, 'buNone')) {
      p.bullet = { type: 'none' };
    } else if (kid(pPrEl, 'buChar')) {
      p.bullet = { type: 'char', char: attr(kid(pPrEl, 'buChar'), 'char') || '•' };
    } else if (kid(pPrEl, 'buAutoNum')) {
      var ban = kid(pPrEl, 'buAutoNum');
      p.bullet = { type: 'autoNum', scheme: attr(ban, 'type') || 'arabicPeriod', startAt: attrInt(ban, 'startAt', 1) };
    }
    var buClr = kid(pPrEl, 'buClr');
    if (buClr) p.buClrEl = buClr;
    var buSzPct = kid(pPrEl, 'buSzPct');
    if (buSzPct) p.buSzPct = attrInt(buSzPct, 'val', 100000) / 100000;
    var buSzPts = kid(pPrEl, 'buSzPts');
    if (buSzPts) p.buSzPts = attrInt(buSzPts, 'val', 0) / 100;
    var buFont = kid(pPrEl, 'buFont');
    if (buFont && attr(buFont, 'typeface')) p.buFont = attr(buFont, 'typeface');

    var defRPr = kid(pPrEl, 'defRPr');
    if (defRPr) p.defRPr = parseRPr(defRPr);
    return p;
  }

  function parseLstStyle(lstEl) {
    if (!lstEl) return null;
    var levels = {};
    var defPPr = kid(lstEl, 'defPPr');
    if (defPPr) levels.def = parsePPr(defPPr);
    for (var i = 1; i <= 9; i++) {
      var lp = kid(lstEl, 'lvl' + i + 'pPr');
      if (lp) levels[i - 1] = parsePPr(lp);
    }
    return levels;
  }

  function parseBodyPr(bEl) {
    if (!bEl) return null;
    var bp = {};
    var lIns = attrInt(bEl, 'lIns', null);
    var rIns = attrInt(bEl, 'rIns', null);
    var tIns = attrInt(bEl, 'tIns', null);
    var bIns = attrInt(bEl, 'bIns', null);
    if (lIns !== null) bp.lIns = lIns / EMU_PER_PT;
    if (rIns !== null) bp.rIns = rIns / EMU_PER_PT;
    if (tIns !== null) bp.tIns = tIns / EMU_PER_PT;
    if (bIns !== null) bp.bIns = bIns / EMU_PER_PT;
    var anchor = attr(bEl, 'anchor');
    if (anchor) bp.anchor = anchor;
    var anchorCtr = attr(bEl, 'anchorCtr');
    if (anchorCtr !== null) bp.anchorCtr = (anchorCtr === '1' || anchorCtr === 'true');
    var wrap = attr(bEl, 'wrap');
    if (wrap) bp.wrap = wrap;
    var vert = attr(bEl, 'vert');
    if (vert) bp.vert = vert;
    var rot = attrInt(bEl, 'rot', null);
    if (rot !== null) bp.rot = rot * DEG_PER_OOXML;
    var upright = attr(bEl, 'upright');
    if (upright !== null) bp.upright = (upright === '1' || upright === 'true');
    var spcFL = attr(bEl, 'spcFirstLastPara');
    if (spcFL !== null) bp.spcFirstLastPara = (spcFL === '1' || spcFL === 'true');

    var normAF = kid(bEl, 'normAutofit');
    if (normAF) {
      bp.autofit = 'norm';
      var fs = attrInt(normAF, 'fontScale', null);
      if (fs !== null) bp.fontScale = fs / 100000;
      var lsr = attrInt(normAF, 'lnSpcReduction', null);
      if (lsr !== null) bp.lnSpcReduction = lsr / 100000;
    } else if (kid(bEl, 'spAutoFit')) {
      bp.autofit = 'shape';
    } else if (kid(bEl, 'noAutofit')) {
      bp.autofit = 'none';
    }
    return bp;
  }

  function parseXfrm(xfrmEl) {
    if (!xfrmEl) return null;
    var out = {};
    var off = kid(xfrmEl, 'off');
    var ext = kid(xfrmEl, 'ext');
    var chOff = kid(xfrmEl, 'chOff');
    var chExt = kid(xfrmEl, 'chExt');
    if (off) {
      out.x = attrFloat(off, 'x', 0) / EMU_PER_PT;
      out.y = attrFloat(off, 'y', 0) / EMU_PER_PT;
    }
    if (ext) {
      out.w = attrFloat(ext, 'cx', 0) / EMU_PER_PT;
      out.h = attrFloat(ext, 'cy', 0) / EMU_PER_PT;
    }
    if (chOff) {
      out.chX = attrFloat(chOff, 'x', 0) / EMU_PER_PT;
      out.chY = attrFloat(chOff, 'y', 0) / EMU_PER_PT;
    }
    if (chExt) {
      out.chW = attrFloat(chExt, 'cx', 0) / EMU_PER_PT;
      out.chH = attrFloat(chExt, 'cy', 0) / EMU_PER_PT;
    }
    var rot = attrInt(xfrmEl, 'rot', null);
    if (rot !== null) out.rot = rot * DEG_PER_OOXML;
    var fh = attr(xfrmEl, 'flipH');
    if (fh !== null) out.flipH = (fh === '1' || fh === 'true');
    var fv = attr(xfrmEl, 'flipV');
    if (fv !== null) out.flipV = (fv === '1' || fv === 'true');
    return out;
  }

  function mergeXfrm(base, over) {
    if (!base) return over;
    if (!over) return base;
    var out = Object.assign({}, base);
    ['x', 'y', 'w', 'h', 'rot', 'flipH', 'flipV'].forEach(function (k) {
      if (over[k] !== undefined) out[k] = over[k];
    });
    return out;
  }

  function getPhInfo(node) {
    var nv = kid(node, 'nvSpPr') || kid(node, 'nvPicPr') || kid(node, 'nvGraphicFramePr');
    var nvPr = nv ? kid(nv, 'nvPr') : null;
    var ph = nvPr ? kid(nvPr, 'ph') : null;
    if (!ph) return null;
    return {
      type: attr(ph, 'type') || '',
      idx: attr(ph, 'idx')
    };
  }

  function extractPlaceholdersAndBgShapes(spTree) {
    var phByIdx = {};
    var phByType = {};
    var bgShapes = [];
    if (!spTree) return { phByIdx: phByIdx, phByType: phByType, bgShapes: bgShapes };
    var children = elementChildrenRaw(spTree);
    for (var i = 0; i < children.length; i++) {
      var ch = children[i];
      var tag = localName(ch);
      if (tag === 'nvGrpSpPr' || tag === 'grpSpPr') continue;
      var ph = getPhInfo(ch);
      if (ph) {
        var spPr = kid(ch, 'spPr');
        var txBody = kid(ch, 'txBody');
        var entry = {
          node: ch,
          ph: ph,
          spPr: spPr,
          styleEl: kid(ch, 'style'),
          xfrm: spPr ? parseXfrm(kid(spPr, 'xfrm')) : parseXfrm(kid(ch, 'xfrm')),
          bodyPr: txBody ? parseBodyPr(kid(txBody, 'bodyPr')) : null,
          lstStyle: txBody ? parseLstStyle(kid(txBody, 'lstStyle')) : null
        };
        if (ph.idx !== null && ph.idx !== undefined && ph.idx !== '') phByIdx[String(ph.idx)] = entry;
        if (ph.type) phByType[ph.type] = entry;
        else if (!phByType.body && (ph.idx === null || ph.idx === '')) phByType.body = entry;
      } else {
        bgShapes.push(ch);
      }
    }
    return { phByIdx: phByIdx, phByType: phByType, bgShapes: bgShapes };
  }

  function lookupPlaceholder(phMap, ph) {
    if (!phMap || !ph) return null;
    if (ph.idx !== null && ph.idx !== undefined && ph.idx !== '' && phMap.phByIdx[String(ph.idx)]) {
      return phMap.phByIdx[String(ph.idx)];
    }
    if (ph.type) {
      if (phMap.phByType[ph.type]) return phMap.phByType[ph.type];
      if (ph.type === 'ctrTitle' && phMap.phByType.title) return phMap.phByType.title;
      if (ph.type === 'subTitle' && phMap.phByType.body) return phMap.phByType.body;
      if (ph.type === 'obj' && phMap.phByType.body) return phMap.phByType.body;
    }
    if (!ph.type && phMap.phByType.body) return phMap.phByType.body;
    return null;
  }

  function parseTableStylesXml(root) {
    var map = {};
    if (!root) return map;
    var styles = kids(root, 'tblStyle');
    for (var i = 0; i < styles.length; i++) {
      var st = styles[i];
      var id = attr(st, 'styleId');
      if (id) map[id.toUpperCase()] = st;
    }
    return map;
  }

  /* =========================================================================
   * 6. Fill, Stroke, Shadow & Image Helpers (Canvas 2D)
   * ========================================================================= */

  function parseFillSpec(containerEl, themeCtx, rels, phClr, grpFill) {
    if (!containerEl) return null;
    if (kid(containerEl, 'noFill')) return { type: 'none' };
    if (kid(containerEl, 'grpFill') && grpFill) return grpFill;
    var solid = kid(containerEl, 'solidFill');
    if (solid) {
      var col = resolveColorNode(solid, themeCtx, phClr);
      return col ? { type: 'solid', color: col } : { type: 'none' };
    }
    var grad = kid(containerEl, 'gradFill');
    if (grad) {
      var gsLst = kid(grad, 'gsLst');
      var stops = [];
      if (gsLst) {
        var gs = kids(gsLst, 'gs');
        for (var i = 0; i < gs.length; i++) {
          var pos = clamp(attrInt(gs[i], 'pos', 0) / 100000, 0, 1);
          var sc = resolveColorNode(gs[i], themeCtx, phClr);
          if (sc) stops.push({ pos: pos, color: sc });
        }
        stops.sort(function (a, b) { return a.pos - b.pos; });
      }
      var lin = kid(grad, 'lin');
      var path = kid(grad, 'path');
      if (path) {
        var ftr = kid(path, 'fillToRect');
        var cx = 0.5, cy = 0.5;
        if (ftr) {
          var fl = attrInt(ftr, 'l', 50000) / 100000;
          var ft = attrInt(ftr, 't', 50000) / 100000;
          var fr = 1 - attrInt(ftr, 'r', 50000) / 100000;
          var fb = 1 - attrInt(ftr, 'b', 50000) / 100000;
          cx = (fl + fr) / 2;
          cy = (ft + fb) / 2;
        }
        return { type: 'radial', stops: stops, cx: cx, cy: cy, pathType: attr(path, 'path') || 'circle' };
      }
      var angDeg = lin ? (attrInt(lin, 'ang', 0) * DEG_PER_OOXML) : 0;
      return { type: 'linear', stops: stops, angle: angDeg };
    }
    var blipFill = kid(containerEl, 'blipFill');
    if (blipFill) {
      return parseBlipFill(blipFill, rels);
    }
    var pattFill = kid(containerEl, 'pattFill');
    if (pattFill) {
      var fg = resolveColorNode(kid(pattFill, 'fgClr'), themeCtx, phClr);
      var bg = resolveColorNode(kid(pattFill, 'bgClr'), themeCtx, phClr);
      var c = fg || bg;
      return c ? { type: 'solid', color: c } : null;
    }
    return null;
  }

  function parseBlipFill(blipFill, rels) {
    if (!blipFill) return null;
    var blip = kid(blipFill, 'blip');
    if (!blip) return null;
    var rid = attr(blip, 'embed') || attr(blip, 'link');
    // Check svgBlip extension if embed is missing
    if (!rid) {
      var extLst = kid(blip, 'extLst');
      if (extLst) {
        var exts = kids(extLst, 'ext');
        for (var i = 0; i < exts.length; i++) {
          var svgb = kid(exts[i], 'svgBlip');
          if (svgb && attr(svgb, 'embed')) { rid = attr(svgb, 'embed'); break; }
        }
      }
    }
    if (!rid || !rels || !rels[rid]) return null;
    var rel = rels[rid];
    var amf = kid(blip, 'alphaModFix');
    var opacity = amf ? clamp(attrInt(amf, 'amt', 100000) / 100000, 0, 1) : 1;
    var srcRectEl = kid(blipFill, 'srcRect');
    var srcRect = null;
    if (srcRectEl) {
      srcRect = {
        l: attrInt(srcRectEl, 'l', 0) / 100000,
        t: attrInt(srcRectEl, 't', 0) / 100000,
        r: attrInt(srcRectEl, 'r', 0) / 100000,
        b: attrInt(srcRectEl, 'b', 0) / 100000
      };
    }
    var stretch = kid(blipFill, 'stretch');
    var fillRectEl = stretch ? kid(stretch, 'fillRect') : null;
    var fillRect = null;
    if (fillRectEl) {
      fillRect = {
        l: attrInt(fillRectEl, 'l', 0) / 100000,
        t: attrInt(fillRectEl, 't', 0) / 100000,
        r: attrInt(fillRectEl, 'r', 0) / 100000,
        b: attrInt(fillRectEl, 'b', 0) / 100000
      };
    }
    var tile = kid(blipFill, 'tile');
    return {
      type: 'image',
      partPath: rel.resolved,
      external: rel.external,
      opacity: opacity,
      srcRect: srcRect,
      fillRect: fillRect,
      tile: !!tile,
      grayscale: !!kid(blip, 'grayscl')
    };
  }

  function parseLineSpec(lnEl, themeCtx, phClr) {
    if (!lnEl) return null;
    if (kid(lnEl, 'noFill')) return { type: 'none' };
    var wEmu = attrInt(lnEl, 'w', null);
    var width = wEmu !== null ? Math.max(0.25, wEmu / EMU_PER_PT) : 1;
    var fill = parseFillSpec(lnEl, themeCtx, null, phClr);
    if (!fill || fill.type === 'none') {
      if (phClr) fill = { type: 'solid', color: phClr };
      else return null;
    }
    var dashEl = kid(lnEl, 'prstDash');
    var dash = dashEl ? (attr(dashEl, 'val') || 'solid') : 'solid';
    var cap = attr(lnEl, 'cap') || 'flat';
    var headEndEl = kid(lnEl, 'headEnd');
    var tailEndEl = kid(lnEl, 'tailEnd');
    var parseEnd = function (e) {
      if (!e) return null;
      var t = attr(e, 'type');
      if (!t || t === 'none') return null;
      return { type: t, w: attr(e, 'w') || 'med', len: attr(e, 'len') || 'med' };
    };
    return {
      type: 'line',
      width: width,
      fill: fill,
      dash: dash,
      cap: cap === 'rnd' ? 'round' : cap === 'sq' ? 'square' : 'butt',
      join: kid(lnEl, 'round') ? 'round' : kid(lnEl, 'bevel') ? 'bevel' : 'miter',
      headEnd: parseEnd(headEndEl),
      tailEnd: parseEnd(tailEndEl)
    };
  }

  function parseOuterShadow(effectLstEl, themeCtx, phClr) {
    if (!effectLstEl) return null;
    var sh = kid(effectLstEl, 'outerShdw');
    if (!sh) return null;
    var col = resolveColorNode(sh, themeCtx, phClr) || { r: 0, g: 0, b: 0, a: 0.35, css: 'rgba(0,0,0,0.35)' };
    var blur = attrFloat(sh, 'blurRad', 0) / EMU_PER_PT;
    var dist = attrFloat(sh, 'dist', 0) / EMU_PER_PT;
    var dir = attrFloat(sh, 'dir', 0) * DEG_PER_OOXML;
    var rad = dir * Math.PI / 180;
    return {
      color: col,
      blur: blur,
      ox: dist * Math.cos(rad),
      oy: dist * Math.sin(rad)
    };
  }

  function resolveStyleFill(styleEl, themeCtx, rels) {
    if (!styleEl || !themeCtx || !themeCtx.theme) return null;
    var fillRef = kid(styleEl, 'fillRef');
    if (!fillRef) return null;
    var idx = attrInt(fillRef, 'idx', 0);
    if (idx <= 0) return { type: 'none' };
    var phClr = resolveColorNode(fillRef, themeCtx, null);
    var fmt = themeCtx.theme.fmtScheme;
    var styleNode = null;
    if (idx >= 1001 && fmt.bgFillStyles.length) {
      styleNode = fmt.bgFillStyles[idx - 1001] || fmt.bgFillStyles[0];
    } else if (fmt.fillStyles.length) {
      styleNode = fmt.fillStyles[idx - 1] || fmt.fillStyles[0];
    }
    if (styleNode) {
      // Wrap styleNode in a dummy check: parseFillSpec expects container, or check directly
      var tag = localName(styleNode);
      if (tag === 'solidFill' || tag === 'gradFill' || tag === 'blipFill' || tag === 'noFill') {
        var fakeContainer = { childNodes: [styleNode] };
        return parseFillSpec(fakeContainer, themeCtx, rels, phClr);
      }
    }
    return phClr ? { type: 'solid', color: phClr } : null;
  }

  function resolveStyleLine(styleEl, themeCtx) {
    if (!styleEl || !themeCtx || !themeCtx.theme) return null;
    var lnRef = kid(styleEl, 'lnRef');
    if (!lnRef) return null;
    var idx = attrInt(lnRef, 'idx', 0);
    if (idx <= 0) return { type: 'none' };
    var phClr = resolveColorNode(lnRef, themeCtx, null);
    var lnStyles = themeCtx.theme.fmtScheme.lnStyles || [];
    var lnNode = lnStyles[idx - 1] || lnStyles[0];
    if (lnNode) return parseLineSpec(lnNode, themeCtx, phClr);
    return phClr ? { type: 'line', width: 1, fill: { type: 'solid', color: phClr }, dash: 'solid', cap: 'butt', join: 'miter' } : null;
  }

  function resolveStyleFontRef(styleEl, themeCtx) {
    if (!styleEl) return null;
    var fr = kid(styleEl, 'fontRef');
    if (!fr) return null;
    var idx = attr(fr, 'idx') || 'minor';
    var col = resolveColorNode(fr, themeCtx, null);
    return {
      color: col,
      latinFont: idx === 'major' ? '+mj-lt' : '+mn-lt',
      eaFont: idx === 'major' ? '+mj-ea' : '+mn-ea'
    };
  }

  function makeCanvasFill(ctx, fillSpec, w, h, fillMode) {
    if (!fillSpec || fillSpec.type === 'none') return null;
    if (fillSpec.type === 'solid') {
      var col = modulateFillModeColor(fillSpec.color, fillMode);
      return col ? col.css : null;
    }
    if (fillSpec.type === 'linear' && fillSpec.stops && fillSpec.stops.length) {
      var rad = (fillSpec.angle || 0) * Math.PI / 180;
      var dx = Math.cos(rad), dy = Math.sin(rad);
      var half = (Math.abs(dx) * w + Math.abs(dy) * h) / 2 || 1;
      var cx = w / 2, cy = h / 2;
      var g = ctx.createLinearGradient(cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half);
      for (var i = 0; i < fillSpec.stops.length; i++) {
        var sc = modulateFillModeColor(fillSpec.stops[i].color, fillMode);
        g.addColorStop(fillSpec.stops[i].pos, sc.css);
      }
      return g;
    }
    if (fillSpec.type === 'radial' && fillSpec.stops && fillSpec.stops.length) {
      var rcx = (fillSpec.cx != null ? fillSpec.cx : 0.5) * w;
      var rcy = (fillSpec.cy != null ? fillSpec.cy : 0.5) * h;
      var radLen = Math.max(
        Math.hypot(rcx, rcy), Math.hypot(w - rcx, rcy),
        Math.hypot(rcx, h - rcy), Math.hypot(w - rcx, h - rcy)
      ) || 1;
      var rg = ctx.createRadialGradient(rcx, rcy, 0, rcx, rcy, radLen);
      for (var j = 0; j < fillSpec.stops.length; j++) {
        var rsc = modulateFillModeColor(fillSpec.stops[j].color, fillMode);
        rg.addColorStop(fillSpec.stops[j].pos, rsc.css);
      }
      return rg;
    }
    return null;
  }

  function applyLineDash(ctx, dash, lw) {
    var u = Math.max(1, lw);
    switch (dash) {
      case 'dot': case 'sysDot': ctx.setLineDash([u, u * 2.5]); break;
      case 'dash': case 'sysDash': ctx.setLineDash([u * 4, u * 3]); break;
      case 'lgDash': ctx.setLineDash([u * 8, u * 3]); break;
      case 'dashDot': case 'sysDashDot': ctx.setLineDash([u * 4, u * 2.5, u, u * 2.5]); break;
      case 'lgDashDot': ctx.setLineDash([u * 8, u * 2.5, u, u * 2.5]); break;
      case 'lgDashDotDot': case 'sysDashDotDot': ctx.setLineDash([u * 8, u * 2, u, u * 2, u, u * 2]); break;
      default: ctx.setLineDash([]); break;
    }
  }

  function applyCanvasShadow(ctx, shadow, renderScale) {
    if (!shadow) return;
    ctx.shadowColor = shadow.color.css;
    ctx.shadowBlur = shadow.blur * renderScale;
    ctx.shadowOffsetX = shadow.ox * renderScale;
    ctx.shadowOffsetY = shadow.oy * renderScale;
  }

  function clearCanvasShadow(ctx) {
    ctx.shadowColor = 'transparent';
    ctx.shadowBlur = 0;
    ctx.shadowOffsetX = 0;
    ctx.shadowOffsetY = 0;
  }

  // Draw an image into (0, 0, w, h) honoring OOXML srcRect (crop/pad) & fillRect & tile!
  function drawBlipImage(ctx, img, fillSpec, w, h) {
    if (!img || !img.naturalWidth || !img.naturalHeight) return;
    var iw = img.naturalWidth, ih = img.naturalHeight;
    var dx0 = 0, dy0 = 0, dw = w, dh = h;
    if (fillSpec.fillRect) {
      var fr = fillSpec.fillRect;
      dx0 = fr.l * w; dy0 = fr.t * h;
      dw = w * (1 - fr.l - fr.r);
      dh = h * (1 - fr.t - fr.b);
    }
    if (dw <= 0 || dh <= 0) return;

    ctx.save();
    if (fillSpec.opacity != null && fillSpec.opacity < 1) ctx.globalAlpha *= fillSpec.opacity;
    if (fillSpec.grayscale && typeof ctx.filter === 'string') ctx.filter = 'grayscale(100%)';

    if (fillSpec.tile) {
      var pat = ctx.createPattern(img, 'repeat');
      if (pat) {
        ctx.fillStyle = pat;
        ctx.fillRect(dx0, dy0, dw, dh);
      }
      ctx.restore();
      return;
    }

    var sr = fillSpec.srcRect;
    if (!sr || (sr.l === 0 && sr.t === 0 && sr.r === 0 && sr.b === 0)) {
      ctx.drawImage(img, dx0, dy0, dw, dh);
    } else {
      var spanX = 1 - sr.l - sr.r;
      var spanY = 1 - sr.t - sr.b;
      if (spanX > 0.001 && spanY > 0.001) {
        var sl = clamp(sr.l, 0, 1), sr2 = clamp(1 - sr.r, 0, 1);
        var st = clamp(sr.t, 0, 1), sb = clamp(1 - sr.b, 0, 1);
        if (sr2 > sl && sb > st) {
          var sx = sl * iw, sy = st * ih;
          var sw = (sr2 - sl) * iw, sh = (sb - st) * ih;
          var dLeft = dx0 + ((sl - sr.l) / spanX) * dw;
          var dTop = dy0 + ((st - sr.t) / spanY) * dh;
          var dWidth = ((sr2 - sl) / spanX) * dw;
          var dHeight = ((sb - st) / spanY) * dh;
          ctx.drawImage(img, sx, sy, sw, sh, dLeft, dTop, dWidth, dHeight);
        }
      }
    }
    ctx.restore();
  }

  function drawArrowHead(ctx, tip, from, endSpec, lw, colorCss) {
    if (!endSpec || !tip || !from) return;
    var dx = tip[0] - from[0], dy = tip[1] - from[1];
    if (Math.hypot(dx, dy) < 0.01) return;
    var ang = Math.atan2(dy, dx);
    var wMul = endSpec.w === 'sm' ? 2.5 : endSpec.w === 'lg' ? 5.2 : 3.6;
    var lMul = endSpec.len === 'sm' ? 2.8 : endSpec.len === 'lg' ? 5.8 : 4.2;
    var aw = Math.max(4, lw * wMul);
    var al = Math.max(5, lw * lMul);
    ctx.save();
    ctx.translate(tip[0], tip[1]);
    ctx.rotate(ang);
    ctx.fillStyle = colorCss;
    ctx.strokeStyle = colorCss;
    ctx.lineWidth = lw;
    ctx.setLineDash([]);
    if (endSpec.type === 'oval') {
      ctx.beginPath();
      ctx.ellipse(0, 0, al * 0.45, aw * 0.45, 0, 0, Math.PI * 2);
      ctx.fill();
    } else if (endSpec.type === 'diamond') {
      ctx.beginPath();
      ctx.moveTo(al * 0.5, 0); ctx.lineTo(0, -aw * 0.5);
      ctx.lineTo(-al * 0.5, 0); ctx.lineTo(0, aw * 0.5);
      ctx.closePath(); ctx.fill();
    } else if (endSpec.type === 'arrow') {
      ctx.beginPath();
      ctx.moveTo(-al, -aw * 0.5); ctx.lineTo(0, 0); ctx.lineTo(-al, aw * 0.5);
      ctx.stroke();
    } else if (endSpec.type === 'stealth') {
      ctx.beginPath();
      ctx.moveTo(0, 0); ctx.lineTo(-al, -aw * 0.5);
      ctx.lineTo(-al * 0.68, 0); ctx.lineTo(-al, aw * 0.5);
      ctx.closePath(); ctx.fill();
    } else {
      // triangle default
      ctx.beginPath();
      ctx.moveTo(0, 0); ctx.lineTo(-al, -aw * 0.5); ctx.lineTo(-al, aw * 0.5);
      ctx.closePath(); ctx.fill();
    }
    ctx.restore();
  }

  /* =========================================================================
   * 7. High-Precision Rich Text Engine (a:txBody)
   * ========================================================================= */

  var fontMetricsCache = {};
  function getFontMetrics(ctx, fontCss, fontSizePt) {
    var key = fontCss;
    if (fontMetricsCache[key]) return fontMetricsCache[key];
    ctx.font = fontCss;
    var m = ctx.measureText('汉Mg');
    var asc = m.fontBoundingBoxAscent;
    var desc = m.fontBoundingBoxDescent;
    if (!isFinite(asc) || !isFinite(desc) || asc + desc <= 0) {
      asc = m.actualBoundingBoxAscent;
      desc = m.actualBoundingBoxDescent;
    }
    if (!isFinite(asc) || !isFinite(desc) || asc + desc <= 0) {
      asc = fontSizePt * 0.86;
      desc = fontSizePt * 0.22;
    }
    var res = { asc: asc, desc: desc };
    fontMetricsCache[key] = res;
    return res;
  }

  function mergeObjects(list) {
    var out = {};
    for (var i = 0; i < list.length; i++) {
      var obj = list[i];
      if (!obj) continue;
      var ks = Object.keys(obj);
      for (var j = 0; j < ks.length; j++) {
        if (obj[ks[j]] !== undefined) out[ks[j]] = obj[ks[j]];
      }
    }
    return out;
  }

  function formatAutoNumber(scheme, n) {
    var toAlpha = function (num, upper) {
      var s = '';
      var v = Math.max(1, num);
      while (v > 0) {
        v--;
        s = String.fromCharCode((upper ? 65 : 97) + (v % 26)) + s;
        v = Math.floor(v / 26);
      }
      return s;
    };
    var toRoman = function (num, upper) {
      var vals = [1000,900,500,400,100,90,50,40,10,9,5,4,1];
      var syms = ['M','CM','D','CD','C','XC','L','XL','X','IX','V','IV','I'];
      var v = Math.max(1, Math.min(3999, num)), out = '';
      for (var i = 0; i < vals.length; i++) {
        while (v >= vals[i]) { out += syms[i]; v -= vals[i]; }
      }
      return upper ? out : out.toLowerCase();
    };
    switch (scheme) {
      case 'alphaLcPeriod': return toAlpha(n, false) + '.';
      case 'alphaUcPeriod': return toAlpha(n, true) + '.';
      case 'alphaLcParenR': return toAlpha(n, false) + ')';
      case 'alphaUcParenR': return toAlpha(n, true) + ')';
      case 'alphaLcParenBoth': return '(' + toAlpha(n, false) + ')';
      case 'alphaUcParenBoth': return '(' + toAlpha(n, true) + ')';
      case 'romanLcPeriod': return toRoman(n, false) + '.';
      case 'romanUcPeriod': return toRoman(n, true) + '.';
      case 'arabicParenR': return n + ')';
      case 'arabicParenBoth': return '(' + n + ')';
      case 'arabicPlain': return String(n);
      default: return n + '.';
    }
  }

  var NO_START_RE = /^[,.;:!?)}\]，。、；：！？）》】”’…—·％%]/;
  var CJK_RE = /[\u2E80-\u9FFF\uF900-\uFAFF\u3000-\u303F\uFF00-\uFFEF]/;

  function tokenizeRunText(text, styleObj) {
    var tokens = [];
    if (!text) return tokens;
    var s = styleObj.cap === 'all' ? text.toUpperCase() : text;
    // Split into CJK single chars (attaching trailing no-start punctuation), Latin words, and spaces
    var i = 0, len = s.length;
    while (i < len) {
      var ch = s[i];
      if (ch === '\t') {
        tokens.push({ text: '    ', style: styleObj, isSpace: true });
        i++;
      } else if (ch === ' ' || ch === '\u00A0') {
        var sp = ch;
        i++;
        while (i < len && s[i] === ' ') { sp += ' '; i++; }
        tokens.push({ text: sp, style: styleObj, isSpace: true });
      } else if (CJK_RE.test(ch)) {
        var unit = ch;
        i++;
        // Keep trailing Chinese/Latin closing punctuation glued to previous char
        while (i < len && NO_START_RE.test(s[i])) { unit += s[i]; i++; }
        tokens.push({ text: unit, style: styleObj, isSpace: false });
      } else {
        var word = ch;
        i++;
        while (i < len && s[i] !== ' ' && s[i] !== '\t' && s[i] !== '\u00A0' && !CJK_RE.test(s[i])) {
          word += s[i];
          i++;
          if (s[i - 1] === '-' || s[i - 1] === '/') break;
        }
        tokens.push({ text: word, style: styleObj, isSpace: false });
      }
    }
    return tokens;
  }

  function measureRunText(ctx, text, fontCss, letterSpacing) {
    ctx.font = fontCss;
    if (!letterSpacing) return ctx.measureText(text).width;
    var w = 0;
    for (var i = 0; i < text.length; i++) {
      w += ctx.measureText(text[i]).width + (i < text.length - 1 ? letterSpacing : 0);
    }
    return w;
  }

  function drawRunText(ctx, text, x, y, fontCss, letterSpacing) {
    ctx.font = fontCss;
    if (!letterSpacing) {
      ctx.fillText(text, x, y);
      return;
    }
    var cx = x;
    for (var i = 0; i < text.length; i++) {
      ctx.fillText(text[i], cx, y);
      cx += ctx.measureText(text[i]).width + letterSpacing;
    }
  }

  function layoutTxBody(ctx, txBodyEl, boxRect, opts) {
    var bodyPr = opts.bodyPr;
    var fontScale = opts.fontScaleOverride != null ? opts.fontScaleOverride : (bodyPr.fontScale != null ? bodyPr.fontScale : 1);
    var lnSpcReduction = bodyPr.lnSpcReduction || 0;
    var themeCtx = opts.themeCtx;
    var fontScheme = themeCtx && themeCtx.theme ? themeCtx.theme.fontScheme : null;

    var bx = boxRect[0] + bodyPr.lIns;
    var by = boxRect[1] + bodyPr.tIns;
    var bw = Math.max(4, (boxRect[2] - boxRect[0]) - bodyPr.lIns - bodyPr.rIns);
    var bh = Math.max(4, (boxRect[3] - boxRect[1]) - bodyPr.tIns - bodyPr.bIns);

    var pNodes = kids(txBodyEl, 'p');
    if (!pNodes.length) return null;

    var autoCounters = {};
    var laidParas = [];
    var hasAnyVisibleText = false;

    for (var pi = 0; pi < pNodes.length; pi++) {
      var pNode = pNodes[pi];
      var localPPr = parsePPr(kid(pNode, 'pPr')) || {};
      var lvl = localPPr.lvl != null ? localPPr.lvl : 0;

      // 6-level OOXML paragraph style cascade
      var baseCascade = [
        opts.presDefaultStyle && opts.presDefaultStyle.def,
        opts.presDefaultStyle && opts.presDefaultStyle[lvl],
        opts.masterTxStyle && opts.masterTxStyle.def,
        opts.masterTxStyle && opts.masterTxStyle[lvl],
        opts.masterPhLst && opts.masterPhLst.def,
        opts.masterPhLst && opts.masterPhLst[lvl],
        opts.layoutPhLst && opts.layoutPhLst.def,
        opts.layoutPhLst && opts.layoutPhLst[lvl]
      ];
      var localCascade = [
        opts.shapeLst && opts.shapeLst.def,
        opts.shapeLst && opts.shapeLst[lvl],
        localPPr
      ];
      var pCascade = baseCascade.concat(localCascade);
      var effPPr = mergeObjects(pCascade);
      var localOnlyPPr = mergeObjects(localCascade);
      var baseDefRPr = mergeObjects(baseCascade.map(function (x) { return x && x.defRPr; }));
      var localDefRPr = mergeObjects(localCascade.map(function (x) { return x && x.defRPr; }));
      // AutoShapes default to center alignment unless explicitly set on the shape itself
      var algn = opts.isAutoShape
        ? (localOnlyPPr.algn || 'ctr')
        : (effPPr.algn || opts.defaultAlign || 'l');
      var marL = effPPr.marL != null ? effPPr.marL : 0;
      var marR = effPPr.marR != null ? effPPr.marR : 0;
      var indent = effPPr.indent != null ? effPPr.indent : 0;

      // Resolve runs inside paragraph
      var pChildren = elementChildrenRaw(pNode);
      var rawTokens = [];
      var paraHasChars = false;

      var resolveRunStyle = function (localRPr) {
        // OOXML precedence: base defaults < p:style/a:fontRef < shape lstStyle < pPr/defRPr < run rPr
        var styleFontLayer = opts.styleFontRef ? {
          latinFont: opts.styleFontRef.latinFont,
          eaFont: opts.styleFontRef.eaFont,
          _styleColor: opts.styleFontRef.color
        } : null;
        var merged = mergeObjects([
          { fontSize: 18, bold: false, italic: false, underline: false, strike: false },
          baseDefRPr,
          styleFontLayer,
          localDefRPr,
          localRPr
        ]);
        var fs = Math.max(4, (merged.fontSize || 18) * fontScale);
        var isSup = merged.baseline && merged.baseline > 0;
        var isSub = merged.baseline && merged.baseline < 0;
        if (isSup || isSub) fs *= 0.65;
        var weight = merged.bold ? '700' : '400';
        var italic = merged.italic ? 'italic ' : '';
        var stack = buildCssFontStack(merged.latinFont, merged.eaFont, fontScheme);
        var fontCss = italic + weight + ' ' + fs + 'px ' + stack;

        var color = null;
        var gradFill = null;
        // Explicit fill on run/localDefRPr > p:style/fontRef color > baseDefRPr fill > theme dk1
        var localFillEl = (localRPr && localRPr.fillEl) || (localDefRPr && localDefRPr.fillEl);
        var localGradEl = (localRPr && localRPr.gradFillEl) || (localDefRPr && localDefRPr.gradFillEl);
        var localNoFill = (localRPr && localRPr.noFill) || (localDefRPr && localDefRPr.noFill);
        if (localFillEl) color = resolveColorNode(localFillEl, themeCtx, null);
        else if (localGradEl) gradFill = parseFillSpec({ childNodes: [localGradEl] }, themeCtx, null, null);
        else if (!localNoFill && opts.styleFontRef && opts.styleFontRef.color) color = opts.styleFontRef.color;
        else if (!localNoFill && baseDefRPr && baseDefRPr.fillEl) color = resolveColorNode(baseDefRPr.fillEl, themeCtx, null);
        else if (!localNoFill && baseDefRPr && baseDefRPr.gradFillEl) gradFill = parseFillSpec({ childNodes: [baseDefRPr.gradFillEl] }, themeCtx, null, null);
        if (!color && !gradFill && !merged.noFill) {
          var dk = (themeCtx && themeCtx.theme && themeCtx.theme.clrScheme && themeCtx.theme.clrScheme.dk1) || '000000';
          color = hexToRgb(dk) || { r: 0, g: 0, b: 0, a: 1 };
          color.css = rgbaToCss(color);
        }
        var highlight = merged.highlightEl ? resolveColorNode(merged.highlightEl, themeCtx, null) : null;
        var shadow = merged.shadowEl ? parseOuterShadow({ childNodes: [merged.shadowEl] }, themeCtx, null) : null;
        var metrics = getFontMetrics(ctx, fontCss, fs);
        return {
          fontSize: fs,
          fontCss: fontCss,
          color: color,
          gradFill: gradFill,
          noFill: !!merged.noFill,
          highlight: highlight,
          shadow: shadow,
          underline: !!merged.underline,
          strike: !!merged.strike,
          cap: merged.cap || 'none',
          letterSpacing: (merged.letterSpacing || 0) * fontScale,
          baselineShift: isSup ? -fs * 0.45 : isSub ? fs * 0.25 : 0,
          asc: metrics.asc,
          desc: metrics.desc
        };
      };

      for (var ci = 0; ci < pChildren.length; ci++) {
        var cn = pChildren[ci];
        var ct = localName(cn);
        if (ct === 'r') {
          var tEl = kid(cn, 't');
          var txt = tEl ? (tEl.textContent || '') : '';
          if (txt.length) {
            paraHasChars = true;
            hasAnyVisibleText = true;
            var rSt = resolveRunStyle(parseRPr(kid(cn, 'rPr')));
            var toks = tokenizeRunText(txt, rSt);
            for (var ti = 0; ti < toks.length; ti++) rawTokens.push(toks[ti]);
          }
        } else if (ct === 'br') {
          var brSt = resolveRunStyle(parseRPr(kid(cn, 'rPr')));
          rawTokens.push({ br: true, style: brSt });
        } else if (ct === 'fld') {
          var fType = attr(cn, 'type') || '';
          var ftEl = kid(cn, 't');
          var fTxt = ftEl ? (ftEl.textContent || '') : '';
          if (fType === 'slidenum' && opts.slideNumber != null) fTxt = String(opts.slideNumber);
          if (fTxt.length) {
            paraHasChars = true;
            hasAnyVisibleText = true;
            var fSt = resolveRunStyle(parseRPr(kid(cn, 'rPr')));
            var ftoks = tokenizeRunText(fTxt, fSt);
            for (var fi = 0; fi < ftoks.length; fi++) rawTokens.push(ftoks[fi]);
          }
        } else if (ct === 'm' || ct === 'oMathPara' || ct === 'oMath') {
          var mTxt = collectAllText(cn);
          if (mTxt.length) {
            paraHasChars = true;
            hasAnyVisibleText = true;
            var mSt = resolveRunStyle(null);
            var mtoks = tokenizeRunText(mTxt, mSt);
            for (var mi = 0; mi < mtoks.length; mi++) rawTokens.push(mtoks[mi]);
          }
        }
      }

      var endRPr = parseRPr(kid(pNode, 'endParaRPr'));
      var emptyStyle = resolveRunStyle(endRPr);

      // Bullet prefix (only when paragraph has text!)
      var bulletObj = null;
      if (paraHasChars && effPPr.bullet && effPPr.bullet.type !== 'none') {
        var bChar = '';
        if (effPPr.bullet.type === 'char') {
          bChar = effPPr.bullet.char;
        } else if (effPPr.bullet.type === 'autoNum') {
          var cKey = lvl + ':' + effPPr.bullet.scheme;
          if (autoCounters[cKey] === undefined) autoCounters[cKey] = effPPr.bullet.startAt || 1;
          else autoCounters[cKey]++;
          bChar = formatAutoNumber(effPPr.bullet.scheme, autoCounters[cKey]);
        }
        if (bChar) {
          var firstTokSt = rawTokens.length ? rawTokens[0].style : emptyStyle;
          var bFs = effPPr.buSzPts ? (effPPr.buSzPts * fontScale) : (firstTokSt.fontSize * (effPPr.buSzPct || 1));
          var bStack = effPPr.buFont ? buildCssFontStack(effPPr.buFont, effPPr.buFont, fontScheme) : firstTokSt.fontCss.replace(/^[^p]+px\s+/, '');
          var bFontCss = '400 ' + bFs + 'px ' + bStack;
          var bColor = effPPr.buClrEl ? resolveColorNode(effPPr.buClrEl, themeCtx, null) : firstTokSt.color;
          bulletObj = {
            text: bChar,
            fontCss: bFontCss,
            color: bColor,
            width: measureRunText(ctx, bChar + ' ', bFontCss, 0)
          };
        }
      } else if (!paraHasChars || (effPPr.bullet && effPPr.bullet.type === 'none')) {
        // Reset autoNum counter when bulleted sequence breaks? Keep simple per-level.
      }

      // Wrap tokens into visual lines
      var lines = [];
      var wrapEnabled = bodyPr.wrap !== 'none';
      var bulletPosX = Math.max(0, marL + indent);
      // OOXML hanging bullet rule: when bullet is present with negative indent, bullet sits at marL+indent
      // and first-line text advances to the hanging tab stop at marL (or past the bullet width)!
      var firstLineX = (bulletObj && indent < 0)
        ? Math.max(marL, bulletPosX + bulletObj.width)
        : Math.max(0, marL + indent);
      var contLineX = Math.max(0, marL);
      var bulletGap = (bulletObj && indent >= 0) ? bulletObj.width : 0;
      var firstLineMaxW = Math.max(8, bw - firstLineX - marR);
      var contLineMaxW = Math.max(8, bw - contLineX - marR);

      var curLine = [];
      var curW = 0;
      var isFirstLine = true;

      var pushLine = function (isLastOfPara) {
        // Trim trailing whitespace width for accurate right/center alignment
        var effW = curW;
        while (curLine.length && curLine[curLine.length - 1].isSpace) {
          effW -= curLine[curLine.length - 1].w;
          curLine.pop();
        }
        var maxAsc = 0, maxDesc = 0, maxFs = 0;
        for (var li = 0; li < curLine.length; li++) {
          var st = curLine[li].style;
          if (st.asc > maxAsc) maxAsc = st.asc;
          if (st.desc > maxDesc) maxDesc = st.desc;
          if (st.fontSize > maxFs) maxFs = st.fontSize;
        }
        if (maxFs === 0) {
          maxAsc = emptyStyle.asc;
          maxDesc = emptyStyle.desc;
          maxFs = emptyStyle.fontSize;
        }
        var natH = Math.max(maxAsc + maxDesc, maxFs * 1.18);
        var lineH = natH;
        if (effPPr.lnSpc) {
          if (effPPr.lnSpc.type === 'pts') {
            lineH = effPPr.lnSpc.val * fontScale;
          } else {
            var mult = Math.max(0.5, effPPr.lnSpc.val - lnSpcReduction);
            lineH = natH * mult;
          }
        } else if (lnSpcReduction > 0) {
          lineH = natH * Math.max(0.6, 1 - lnSpcReduction);
        }
        lines.push({
          tokens: curLine,
          width: Math.max(0, effW),
          lineH: lineH,
          maxAsc: maxAsc,
          maxDesc: maxDesc,
          maxFs: maxFs,
          isFirst: isFirstLine,
          isLast: !!isLastOfPara,
          leftOff: isFirstLine ? firstLineX : contLineX,
          bullet: isFirstLine ? bulletObj : null,
          bulletX: bulletPosX,
          bulletInlineGap: isFirstLine ? bulletGap : 0
        });
        curLine = [];
        curW = 0;
        isFirstLine = false;
      };

      for (var rti = 0; rti < rawTokens.length; rti++) {
        var tok = rawTokens[rti];
        if (tok.br) {
          pushLine(false);
          continue;
        }
        var maxW = (isFirstLine ? (firstLineMaxW - bulletGap) : contLineMaxW);
        var tw = measureRunText(ctx, tok.text, tok.style.fontCss, tok.style.letterSpacing);

        if (wrapEnabled && curW + tw > maxW && curLine.length > 0) {
          pushLine(false);
          if (tok.isSpace) continue;
          maxW = contLineMaxW;
        }

        // Force-break an unbroken word that alone exceeds maxW
        if (wrapEnabled && tw > maxW && !tok.isSpace && tok.text.length > 1) {
          var sub = '';
          var subW = 0;
          for (var chIdx = 0; chIdx < tok.text.length; chIdx++) {
            var cChar = tok.text[chIdx];
            var cw = measureRunText(ctx, cChar, tok.style.fontCss, 0) + (sub ? tok.style.letterSpacing : 0);
            if (curW + subW + cw > maxW && (sub.length || curLine.length)) {
              if (sub) {
                curLine.push({ text: sub, style: tok.style, isSpace: false, w: subW });
                curW += subW;
              }
              pushLine(false);
              maxW = contLineMaxW;
              sub = cChar;
              subW = measureRunText(ctx, cChar, tok.style.fontCss, 0);
            } else {
              sub += cChar;
              subW += cw;
            }
          }
          if (sub) {
            curLine.push({ text: sub, style: tok.style, isSpace: false, w: subW });
            curW += subW;
          }
          continue;
        }

        curLine.push({ text: tok.text, style: tok.style, isSpace: tok.isSpace, w: tw });
        curW += tw;
      }
      pushLine(true);

      // Paragraph spacing before / after
      var refFs = lines.length ? lines[0].maxFs : emptyStyle.fontSize;
      var refH = lines.length ? lines[0].lineH : refFs * 1.2;
      var spcBefPt = 0;
      if (effPPr.spcBef && (pi > 0 || bodyPr.spcFirstLastPara)) {
        spcBefPt = effPPr.spcBef.type === 'pts' ? effPPr.spcBef.val * fontScale : effPPr.spcBef.val * refH;
      }
      var spcAftPt = 0;
      if (effPPr.spcAft && (pi < pNodes.length - 1 || bodyPr.spcFirstLastPara)) {
        spcAftPt = effPPr.spcAft.type === 'pts' ? effPPr.spcAft.val * fontScale : effPPr.spcAft.val * refH;
      }
      laidParas.push({ algn: algn, marR: marR, lines: lines, spcBef: spcBefPt, spcAft: spcAftPt });
    }

    if (!hasAnyVisibleText) return null;

    var totalH = 0;
    var maxLineW = 0;
    for (var lpi = 0; lpi < laidParas.length; lpi++) {
      var lp = laidParas[lpi];
      totalH += lp.spcBef;
      for (var lli = 0; lli < lp.lines.length; lli++) {
        totalH += lp.lines[lli].lineH;
        var lw = lp.lines[lli].leftOff + lp.lines[lli].bulletInlineGap + lp.lines[lli].width;
        if (lw > maxLineW) maxLineW = lw;
      }
      totalH += lp.spcAft;
    }

    return {
      bx: bx, by: by, bw: bw, bh: bh,
      paras: laidParas,
      totalH: totalH,
      maxLineW: maxLineW
    };
  }

  function renderTxBody(ctx, txBodyEl, boxRect, opts, renderScale) {
    if (!txBodyEl) return;
    var bodyPr = opts.bodyPr;
    var layout = layoutTxBody(ctx, txBodyEl, boxRect, opts);
    if (!layout) return;

    // If normAutofit is enabled WITHOUT an explicit fontScale and content overflows box height, shrink cleanly
    if (bodyPr.autofit === 'norm' && bodyPr.fontScale == null && layout.totalH > layout.bh * 1.03) {
      var lo = 0.5, hi = 1.0, best = layout;
      for (var iter = 0; iter < 6; iter++) {
        var mid = (lo + hi) / 2;
        var testOpts = Object.assign({}, opts, { fontScaleOverride: mid });
        var cand = layoutTxBody(ctx, txBodyEl, boxRect, testOpts);
        if (cand && cand.totalH <= cand.bh * 1.01) {
          best = cand;
          lo = mid;
        } else {
          hi = mid;
        }
      }
      layout = best;
    }

    ctx.save();
    // Vertical text (eaVert / vert / vert270)
    var isVert = bodyPr.vert === 'eaVert' || bodyPr.vert === 'vert' || bodyPr.vert === 'vert270';
    if (isVert) {
      var cxv = (boxRect[0] + boxRect[2]) / 2;
      var cyv = (boxRect[1] + boxRect[3]) / 2;
      ctx.translate(cxv, cyv);
      ctx.rotate((bodyPr.vert === 'vert270' ? -90 : 90) * Math.PI / 180);
      ctx.translate(-cyv, -cxv);
      // Re-layout in swapped box dimensions for vertical text
      var swapped = [boxRect[1], boxRect[0], boxRect[3], boxRect[2]];
      var vLayout = layoutTxBody(ctx, txBodyEl, swapped, opts);
      if (vLayout) layout = vLayout;
    } else if (bodyPr.rot) {
      var cxr = (boxRect[0] + boxRect[2]) / 2;
      var cyr = (boxRect[1] + boxRect[3]) / 2;
      ctx.translate(cxr, cyr);
      ctx.rotate(bodyPr.rot * Math.PI / 180);
      ctx.translate(-cxr, -cyr);
    }

    var startY = layout.by;
    if (bodyPr.anchor === 'ctr') startY = layout.by + (layout.bh - layout.totalH) / 2;
    else if (bodyPr.anchor === 'b') startY = layout.by + layout.bh - layout.totalH;

    var blockShiftX = 0;
    if (bodyPr.anchorCtr) {
      blockShiftX = (layout.bw - layout.maxLineW) / 2;
    }

    var y = startY;
    ctx.textBaseline = 'alphabetic';
    ctx.textAlign = 'left';

    for (var pi = 0; pi < layout.paras.length; pi++) {
      var para = layout.paras[pi];
      y += para.spcBef;
      for (var li = 0; li < para.lines.length; li++) {
        var line = para.lines[li];
        var availW = layout.bw - line.leftOff - para.marR - line.bulletInlineGap;
        var lineX = layout.bx + blockShiftX + line.leftOff + line.bulletInlineGap;
        if (para.algn === 'ctr') {
          lineX = layout.bx + blockShiftX + line.leftOff + line.bulletInlineGap + (availW - line.width) / 2;
        } else if (para.algn === 'r') {
          lineX = layout.bx + blockShiftX + layout.bw - para.marR - line.width;
        }

        // Exact PowerPoint/CSS half-leading baseline inside lineH
        var contentH = line.maxAsc + line.maxDesc;
        var baseline = y + (line.lineH - contentH) / 2 + line.maxAsc;

        // Draw bullet
        if (line.bullet) {
          var bX = layout.bx + blockShiftX + line.bulletX;
          if (para.algn === 'ctr' || para.algn === 'r') bX = lineX - line.bullet.width;
          ctx.font = line.bullet.fontCss;
          ctx.fillStyle = (line.bullet.color && line.bullet.color.css) || '#000000';
          ctx.fillText(line.bullet.text, bX, baseline);
        }

        // Justify spacing for full lines (not last line of paragraph)
        var extraSpacePerGap = 0;
        if (para.algn === 'just' && !line.isLast && line.width < availW && availW - line.width < availW * 0.45) {
          var spaceCount = 0;
          for (var si = 0; si < line.tokens.length; si++) if (line.tokens[si].isSpace) spaceCount++;
          if (spaceCount > 0) extraSpacePerGap = (availW - line.width) / spaceCount;
        }

        var rx = lineX;
        for (var ti = 0; ti < line.tokens.length; ti++) {
          var tok = line.tokens[ti];
          var st = tok.style;
          var ty = baseline + st.baselineShift;

          // Run highlight background
          if (st.highlight) {
            ctx.fillStyle = st.highlight.css;
            ctx.fillRect(rx, ty - st.asc, tok.w, st.asc + st.desc);
          }

          if (!st.noFill) {
            if (st.shadow) applyCanvasShadow(ctx, st.shadow, renderScale);
            if (st.gradFill) {
              ctx.save();
              ctx.translate(rx, ty - st.asc);
              ctx.fillStyle = makeCanvasFill(ctx, st.gradFill, Math.max(tok.w, 1), st.asc + st.desc, 0) || '#000000';
              drawRunText(ctx, tok.text, 0, st.asc, st.fontCss, st.letterSpacing);
              ctx.restore();
            } else {
              ctx.fillStyle = (st.color && st.color.css) || '#000000';
              drawRunText(ctx, tok.text, rx, ty, st.fontCss, st.letterSpacing);
            }
            if (st.shadow) clearCanvasShadow(ctx);

            // Underline & strikethrough
            var decoColor = (st.color && st.color.css) || '#000000';
            if (st.underline) {
              ctx.strokeStyle = decoColor;
              ctx.lineWidth = Math.max(0.75, st.fontSize * 0.065);
              ctx.setLineDash([]);
              ctx.beginPath();
              ctx.moveTo(rx, ty + Math.max(1.2, st.desc * 0.45));
              ctx.lineTo(rx + tok.w, ty + Math.max(1.2, st.desc * 0.45));
              ctx.stroke();
            }
            if (st.strike) {
              ctx.strokeStyle = decoColor;
              ctx.lineWidth = Math.max(0.75, st.fontSize * 0.065);
              ctx.setLineDash([]);
              ctx.beginPath();
              ctx.moveTo(rx, ty - st.asc * 0.34);
              ctx.lineTo(rx + tok.w, ty - st.asc * 0.34);
              ctx.stroke();
            }
          }
          rx += tok.w + (tok.isSpace ? extraSpacePerGap : 0);
        }
        y += line.lineH;
      }
      y += para.spcAft;
    }
    ctx.restore();
  }

  /* =========================================================================
   * 8. Element Renderers: Shape, Connector, Picture, Table, Chart, SmartArt, Group
   * ========================================================================= */

  function renderShapeNode(ctx, spEl, env, isConnector) {
    var ph = getPhInfo(spEl);
    var layoutPh = lookupPlaceholder(env.layoutPhMap, ph);
    var masterPh = lookupPlaceholder(env.masterPhMap, ph);

    var spPr = kid(spEl, 'spPr');
    var styleEl = kid(spEl, 'style') || (layoutPh && layoutPh.styleEl) || (masterPh && masterPh.styleEl);

    // 1. Inherited xfrm: masterPh -> layoutPh -> slide
    var xfrm = mergeXfrm(masterPh && masterPh.xfrm, layoutPh && layoutPh.xfrm);
    xfrm = mergeXfrm(xfrm, spPr ? parseXfrm(kid(spPr, 'xfrm')) : null);
    if (!xfrm || xfrm.x === undefined || xfrm.y === undefined || xfrm.w === undefined || xfrm.h === undefined) return;
    var x = xfrm.x, y = xfrm.y, w = xfrm.w, h = xfrm.h;
    var rot = xfrm.rot || 0;
    var flipH = !!xfrm.flipH, flipV = !!xfrm.flipV;

    // 2. Inherited geometry
    var geomSource = (spPr && (kid(spPr, 'custGeom') || kid(spPr, 'prstGeom'))) ? spPr :
                     (layoutPh && layoutPh.spPr && (kid(layoutPh.spPr, 'custGeom') || kid(layoutPh.spPr, 'prstGeom'))) ? layoutPh.spPr :
                     (masterPh && masterPh.spPr && (kid(masterPh.spPr, 'custGeom') || kid(masterPh.spPr, 'prstGeom'))) ? masterPh.spPr : spPr;
    var custEl = geomSource ? kid(geomSource, 'custGeom') : null;
    var prstEl = geomSource ? kid(geomSource, 'prstGeom') : null;
    var prstName = prstEl ? (attr(prstEl, 'prst') || 'rect') : (isConnector ? 'line' : 'rect');
    var avOv = prstEl ? parseAvOverrides(kid(prstEl, 'avLst')) : null;
    var geom = custEl ? evalCustGeom(custEl, w, h) : evalPresetGeom(prstName, w, h, avOv);

    // 3. Inherited fill
    var fillSpec = parseFillSpec(spPr, env.themeCtx, env.rels, null, env.groupFill);
    if (!fillSpec && layoutPh && layoutPh.spPr) fillSpec = parseFillSpec(layoutPh.spPr, env.themeCtx, env.layoutRels, null);
    if (!fillSpec && masterPh && masterPh.spPr) fillSpec = parseFillSpec(masterPh.spPr, env.themeCtx, env.masterRels, null);
    if (!fillSpec && !isConnector && prstName !== 'line' && prstName !== 'straightConnector1') {
      fillSpec = resolveStyleFill(styleEl, env.themeCtx, env.rels);
    }

    // 4. Inherited line (border)
    var lnEl = spPr ? kid(spPr, 'ln') : null;
    var lineSpec = parseLineSpec(lnEl, env.themeCtx, null);
    if (!lineSpec && layoutPh && layoutPh.spPr) lineSpec = parseLineSpec(kid(layoutPh.spPr, 'ln'), env.themeCtx, null);
    if (!lineSpec && masterPh && masterPh.spPr) lineSpec = parseLineSpec(kid(masterPh.spPr, 'ln'), env.themeCtx, null);
    if (!lineSpec) lineSpec = resolveStyleLine(styleEl, env.themeCtx);

    // 5. Outer shadow
    var shadow = spPr ? parseOuterShadow(kid(spPr, 'effectLst'), env.themeCtx, null) : null;

    // 6. Paint shape geometry (with rotation + flip)
    var hasFill = fillSpec && fillSpec.type !== 'none';
    var hasStroke = lineSpec && lineSpec.type !== 'none';

    if (hasFill || hasStroke) {
      ctx.save();
      ctx.translate(x + w / 2, y + h / 2);
      if (rot) ctx.rotate(rot * Math.PI / 180);
      if (flipH || flipV) ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
      ctx.translate(-w / 2, -h / 2);

      // Fill pass (with shadow)
      if (hasFill) {
        if (shadow) applyCanvasShadow(ctx, shadow, env.renderScale);
        for (var si = 0; si < geom.segs.length; si++) {
          var seg = geom.segs[si];
          if (seg.fillMode === 1) continue; // fill="none"
          var p2d = new Path2D(seg.d);
          if (fillSpec.type === 'image') {
            var img = env.mediaCache[fillSpec.partPath];
            if (img) {
              ctx.save();
              ctx.clip(p2d, 'evenodd');
              drawBlipImage(ctx, img, fillSpec, w, h);
              ctx.restore();
            }
          } else {
            var style = makeCanvasFill(ctx, fillSpec, w, h, seg.fillMode);
            if (style) {
              ctx.fillStyle = style;
              ctx.fill(p2d, 'evenodd');
            }
          }
        }
        if (shadow) clearCanvasShadow(ctx);
      }

      // Stroke pass (and arrows for connectors / open lines)
      if (hasStroke) {
        if (!hasFill && shadow) applyCanvasShadow(ctx, shadow, env.renderScale);
        var strokeStyle = makeCanvasFill(ctx, lineSpec.fill, Math.max(w, 1), Math.max(h, 1), 0) || '#000000';
        var strokeColorCss = (lineSpec.fill && lineSpec.fill.color && lineSpec.fill.color.css) || '#000000';
        ctx.strokeStyle = strokeStyle;
        ctx.lineWidth = lineSpec.width;
        ctx.lineCap = lineSpec.cap || 'butt';
        ctx.lineJoin = lineSpec.join || 'miter';
        applyLineDash(ctx, lineSpec.dash, lineSpec.width);

        for (var ki = 0; ki < geom.segs.length; ki++) {
          var kseg = geom.segs[ki];
          if (kseg.stroke === 0) continue;
          ctx.stroke(new Path2D(kseg.d));
          if (ki === 0 && (lineSpec.headEnd || lineSpec.tailEnd)) {
            if (lineSpec.headEnd && kseg.firstPt && kseg.secondPt) {
              drawArrowHead(ctx, kseg.firstPt, kseg.secondPt, lineSpec.headEnd, lineSpec.width, strokeColorCss);
            }
            if (lineSpec.tailEnd && kseg.lastPt && kseg.prevPt) {
              drawArrowHead(ctx, kseg.lastPt, kseg.prevPt, lineSpec.tailEnd, lineSpec.width, strokeColorCss);
            }
          }
        }
        ctx.setLineDash([]);
        if (!hasFill && shadow) clearCanvasShadow(ctx);
      }
      ctx.restore();
    }

    // 7. Paint text inside shape (rotation applies unless upright, flip does NOT mirror text!)
    var txBody = kid(spEl, 'txBody');
    if (txBody) {
      var nvSpPr = kid(spEl, 'nvSpPr');
      var cNvSpPr = nvSpPr ? kid(nvSpPr, 'cNvSpPr') : null;
      var isTxBox = cNvSpPr && (attr(cNvSpPr, 'txBox') === '1' || attr(cNvSpPr, 'txBox') === 'true');
      var isAutoShape = !isTxBox && !ph;

      var effBodyPr = mergeObjects([
        { lIns: 7.2, rIns: 7.2, tIns: 3.6, bIns: 3.6, wrap: 'square', anchor: isAutoShape ? 'ctr' : 't', spcFirstLastPara: false },
        masterPh && masterPh.bodyPr,
        layoutPh && layoutPh.bodyPr,
        parseBodyPr(kid(txBody, 'bodyPr'))
      ]);

      // Master txStyle group by placeholder type
      var masterTxStyle = null;
      if (env.master && env.master.txStyles) {
        if (ph && (ph.type === 'title' || ph.type === 'ctrTitle')) masterTxStyle = env.master.txStyles.title;
        else if (ph && (ph.type === 'body' || ph.type === 'subTitle' || ph.type === 'obj' || ph.type === '')) masterTxStyle = env.master.txStyles.body;
        else masterTxStyle = env.master.txStyles.other;
      }

      // Compute shape textRect (mirror textRect bounds if shape was flipped so text lands inside flipped geometry!)
      var tr = geom.textRect ? geom.textRect.slice() : [0, 0, w, h];
      if (flipH) { var nl = w - tr[2], nr = w - tr[0]; tr[0] = nl; tr[2] = nr; }
      if (flipV) { var nt = h - tr[3], nb = h - tr[1]; tr[1] = nt; tr[3] = nb; }

      ctx.save();
      ctx.translate(x + w / 2, y + h / 2);
      if (rot && !effBodyPr.upright) ctx.rotate(rot * Math.PI / 180);
      ctx.translate(-w / 2, -h / 2);

      renderTxBody(ctx, txBody, tr, {
        bodyPr: effBodyPr,
        themeCtx: env.themeCtx,
        presDefaultStyle: env.presDefaultStyle,
        masterTxStyle: masterTxStyle,
        masterPhLst: masterPh && masterPh.lstStyle,
        layoutPhLst: layoutPh && layoutPh.lstStyle,
        shapeLst: parseLstStyle(kid(txBody, 'lstStyle')),
        styleFontRef: resolveStyleFontRef(styleEl, env.themeCtx),
        isAutoShape: isAutoShape,
        defaultAlign: isAutoShape ? 'ctr' : 'l',
        slideNumber: env.slideNumber
      }, env.renderScale);

      ctx.restore();
    }
  }

  function renderPictureNode(ctx, picEl, env) {
    var ph = getPhInfo(picEl);
    var layoutPh = lookupPlaceholder(env.layoutPhMap, ph);
    var masterPh = lookupPlaceholder(env.masterPhMap, ph);

    var spPr = kid(picEl, 'spPr');
    var xfrm = mergeXfrm(masterPh && masterPh.xfrm, layoutPh && layoutPh.xfrm);
    xfrm = mergeXfrm(xfrm, spPr ? parseXfrm(kid(spPr, 'xfrm')) : null);
    if (!xfrm || xfrm.x === undefined || xfrm.y === undefined || !xfrm.w || !xfrm.h) return;

    var blipFillEl = kid(picEl, 'blipFill');
    var fillSpec = parseBlipFill(blipFillEl, env.rels);
    if (!fillSpec) return;
    var img = env.mediaCache[fillSpec.partPath];

    var x = xfrm.x, y = xfrm.y, w = xfrm.w, h = xfrm.h;
    var rot = xfrm.rot || 0;
    var flipH = !!xfrm.flipH, flipV = !!xfrm.flipV;

    var custEl = spPr ? kid(spPr, 'custGeom') : null;
    var prstEl = spPr ? kid(spPr, 'prstGeom') : null;
    var prstName = prstEl ? (attr(prstEl, 'prst') || 'rect') : 'rect';
    var isShaped = !!custEl || (prstName && prstName !== 'rect');
    var geom = isShaped ? (custEl ? evalCustGeom(custEl, w, h) : evalPresetGeom(prstName, w, h, parseAvOverrides(kid(prstEl, 'avLst')))) : null;

    var lineSpec = spPr ? parseLineSpec(kid(spPr, 'ln'), env.themeCtx, null) : null;
    var shadow = spPr ? parseOuterShadow(kid(spPr, 'effectLst'), env.themeCtx, null) : null;

    ctx.save();
    ctx.translate(x + w / 2, y + h / 2);
    if (rot) ctx.rotate(rot * Math.PI / 180);
    if (flipH || flipV) ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
    ctx.translate(-w / 2, -h / 2);

    if (img) {
      if (shadow) {
        // Draw shadow via a clipping/box silhouette first so clipped images still cast proper shadows
        applyCanvasShadow(ctx, shadow, env.renderScale);
      }
      if (isShaped && geom && geom.segs.length) {
        ctx.save();
        var clipPath = new Path2D(geom.segs.map(function (s) { return s.d; }).join(' '));
        ctx.clip(clipPath, 'evenodd');
        drawBlipImage(ctx, img, fillSpec, w, h);
        ctx.restore();
      } else {
        drawBlipImage(ctx, img, fillSpec, w, h);
      }
      if (shadow) clearCanvasShadow(ctx);
    }

    if (lineSpec && lineSpec.type !== 'none') {
      ctx.strokeStyle = makeCanvasFill(ctx, lineSpec.fill, w, h, 0) || '#000000';
      ctx.lineWidth = lineSpec.width;
      ctx.lineCap = lineSpec.cap || 'butt';
      ctx.lineJoin = lineSpec.join || 'miter';
      applyLineDash(ctx, lineSpec.dash, lineSpec.width);
      if (isShaped && geom) {
        for (var i = 0; i < geom.segs.length; i++) ctx.stroke(new Path2D(geom.segs[i].d));
      } else {
        ctx.strokeRect(0, 0, w, h);
      }
      ctx.setLineDash([]);
    }
    ctx.restore();
  }

  /* ---------- Tables (a:tbl) ---------- */

  function parseTablePartStyle(partEl, themeCtx) {
    if (!partEl) return null;
    var tcStyle = kid(partEl, 'tcStyle');
    var tcTxStyle = kid(partEl, 'tcTxStyle');
    var out = {};
    if (tcStyle) {
      var fillNode = kid(tcStyle, 'fill');
      if (fillNode) out.fill = parseFillSpec(fillNode, themeCtx, null, null);
      else {
        var fillRef = kid(tcStyle, 'fillRef');
        if (fillRef) out.fill = resolveStyleFill({ childNodes: [fillRef] }, themeCtx, null);
      }
      var tcBdr = kid(tcStyle, 'tcBdr');
      if (tcBdr) {
        out.borders = {};
        [['left', 'l'], ['right', 'r'], ['top', 't'], ['bottom', 'b'], ['insideH', 'ih'], ['insideV', 'iv']].forEach(function (pair) {
          var side = kid(tcBdr, pair[0]);
          if (side) {
            var ln = kid(side, 'ln');
            if (ln) out.borders[pair[1]] = parseLineSpec(ln, themeCtx, null);
            else {
              var lref = kid(side, 'lnRef');
              if (lref) out.borders[pair[1]] = resolveStyleLine({ childNodes: [lref] }, themeCtx);
            }
          }
        });
      }
    }
    if (tcTxStyle) {
      out.textColor = resolveColorNode(tcTxStyle, themeCtx, null);
      var b = attr(tcTxStyle, 'b');
      if (b === 'on') out.bold = true;
      else if (b === 'off') out.bold = false;
      var i = attr(tcTxStyle, 'i');
      if (i === 'on') out.italic = true;
    }
    return out;
  }

  function renderTableNode(ctx, tblEl, xfrm, env) {
    var x = xfrm.x, y = xfrm.y, w = xfrm.w, h = xfrm.h;
    var tblPr = kid(tblEl, 'tblPr');
    var firstRow = tblPr && attr(tblPr, 'firstRow') === '1';
    var lastRow = tblPr && attr(tblPr, 'lastRow') === '1';
    var firstCol = tblPr && attr(tblPr, 'firstCol') === '1';
    var lastCol = tblPr && attr(tblPr, 'lastCol') === '1';
    var bandRow = tblPr && attr(tblPr, 'bandRow') === '1';
    var bandCol = tblPr && attr(tblPr, 'bandCol') === '1';

    var tblStyleIdEl = tblPr ? kid(tblPr, 'tableStyleId') : null;
    var styleId = tblStyleIdEl ? (tblStyleIdEl.textContent || '').trim().toUpperCase() : '';
    var tblStyleXml = (env.tableStyles && styleId && env.tableStyles[styleId]) || null;

    var partStyles = {};
    if (tblStyleXml) {
      ['wholeTbl', 'band1H', 'band2H', 'band1V', 'band2V', 'firstCol', 'lastCol', 'firstRow', 'lastRow'].forEach(function (pk) {
        var pe = kid(tblStyleXml, pk);
        if (pe) partStyles[pk] = parseTablePartStyle(pe, env.themeCtx);
      });
    } else if (firstRow || bandRow) {
      // Clean Office-like fallback when tableStyleId references built-in PowerPoint style GUID not embedded in tableStyles.xml
      var ac1 = (env.themeCtx && env.themeCtx.theme && env.themeCtx.theme.clrScheme && env.themeCtx.theme.clrScheme.accent1) || '4472C4';
      var acRgb = hexToRgb(ac1) || { r: 68, g: 114, b: 196, a: 1 };
      acRgb.css = rgbaToCss(acRgb);
      var tintBg = { r: Math.round(acRgb.r * 0.14 + 255 * 0.86), g: Math.round(acRgb.g * 0.14 + 255 * 0.86), b: Math.round(acRgb.b * 0.14 + 255 * 0.86), a: 1 };
      tintBg.css = rgbaToCss(tintBg);
      var bdrCol = { r: 208, g: 215, b: 226, a: 1, css: '#D0D7E2' };
      var defBdr = { type: 'line', width: 0.75, fill: { type: 'solid', color: bdrCol }, dash: 'solid', cap: 'butt', join: 'miter' };
      partStyles.wholeTbl = {
        fill: { type: 'solid', color: { r: 255, g: 255, b: 255, a: 1, css: '#FFFFFF' } },
        borders: { l: defBdr, r: defBdr, t: defBdr, b: defBdr, ih: defBdr, iv: defBdr }
      };
      if (firstRow) {
        partStyles.firstRow = {
          fill: { type: 'solid', color: acRgb },
          textColor: { r: 255, g: 255, b: 255, a: 1, css: '#FFFFFF' },
          bold: true
        };
      }
      if (bandRow) {
        partStyles.band1H = { fill: { type: 'solid', color: tintBg } };
      }
    }

    var gridEl = kid(tblEl, 'tblGrid');
    var gridCols = gridEl ? kids(gridEl, 'gridCol') : [];
    var colWidths = gridCols.map(function (gc) { return Math.max(1, attrFloat(gc, 'w', 0) / EMU_PER_PT); });
    var sumColW = colWidths.reduce(function (a, b) { return a + b; }, 0);
    if (sumColW > 0 && w > 0 && Math.abs(sumColW - w) > 1) {
      var colScale = w / sumColW;
      colWidths = colWidths.map(function (cw) { return cw * colScale; });
    }
    var nCols = colWidths.length;

    var trs = kids(tblEl, 'tr');
    var nRows = trs.length;
    if (!nRows || !nCols) return;

    var rowHeights = trs.map(function (tr) { return Math.max(8, attrFloat(tr, 'h', 0) / EMU_PER_PT); });
    // PowerPoint treats tr/@h as a minimum height: expand rows if single-row cell text wraps taller
    var tmpColX = [0];
    for (var tci = 0; tci < nCols; tci++) tmpColX.push(tmpColX[tci] + colWidths[tci]);
    for (var mr = 0; mr < nRows; mr++) {
      var mtcs = kids(trs[mr], 'tc');
      for (var mc = 0; mc < Math.min(mtcs.length, nCols); mc++) {
        var mtc = mtcs[mc];
        if (attr(mtc, 'hMerge') === '1' || attr(mtc, 'vMerge') === '1') continue;
        var mRSpan = Math.max(1, Math.min(nRows - mr, attrInt(mtc, 'rowSpan', 1)));
        if (mRSpan > 1) continue;
        var mGSpan = Math.max(1, Math.min(nCols - mc, attrInt(mtc, 'gridSpan', 1)));
        var mtxBody = kid(mtc, 'txBody');
        if (!mtxBody) continue;
        var mtcPr = kid(mtc, 'tcPr');
        var mMarL = mtcPr ? attrInt(mtcPr, 'marL', 91440) / EMU_PER_PT : 7.2;
        var mMarR = mtcPr ? attrInt(mtcPr, 'marR', 91440) / EMU_PER_PT : 7.2;
        var mMarT = mtcPr ? attrInt(mtcPr, 'marT', 45720) / EMU_PER_PT : 3.6;
        var mMarB = mtcPr ? attrInt(mtcPr, 'marB', 45720) / EMU_PER_PT : 3.6;
        var mcw = tmpColX[mc + mGSpan] - tmpColX[mc];
        var mLayout = layoutTxBody(ctx, mtxBody, [0, 0, mcw, 9999], {
          bodyPr: mergeObjects([{ lIns: mMarL, rIns: mMarR, tIns: mMarT, bIns: mMarB, wrap: 'square', spcFirstLastPara: false }, parseBodyPr(kid(mtxBody, 'bodyPr'))]),
          themeCtx: env.themeCtx,
          presDefaultStyle: { def: { defRPr: { fontSize: 12 } } },
          shapeLst: parseLstStyle(kid(mtxBody, 'lstStyle')),
          defaultAlign: 'l',
          slideNumber: env.slideNumber
        });
        if (mLayout && mLayout.totalH + mMarT + mMarB > rowHeights[mr]) {
          rowHeights[mr] = Math.ceil(mLayout.totalH + mMarT + mMarB + 1);
        }
      }
    }
    var sumRowH = rowHeights.reduce(function (a, b) { return a + b; }, 0);
    if (sumRowH > 0 && h > sumRowH + 2) {
      var rScale = h / sumRowH;
      rowHeights = rowHeights.map(function (rh) { return rh * rScale; });
    }

    var colX = [0];
    for (var ci = 0; ci < nCols; ci++) colX.push(colX[ci] + colWidths[ci]);
    var rowY = [0];
    for (var ri = 0; ri < nRows; ri++) rowY.push(rowY[ri] + rowHeights[ri]);

    ctx.save();
    ctx.translate(x, y);

    var deferredBorders = [];
    for (var r = 0; r < nRows; r++) {
      var tcs = kids(trs[r], 'tc');
      for (var c = 0; c < Math.min(tcs.length, nCols); c++) {
        var tc = tcs[c];
        if (attr(tc, 'hMerge') === '1' || attr(tc, 'vMerge') === '1') continue;
        var gSpan = Math.max(1, Math.min(nCols - c, attrInt(tc, 'gridSpan', 1)));
        var rSpan = Math.max(1, Math.min(nRows - r, attrInt(tc, 'rowSpan', 1)));

        var cx = colX[c], cy = rowY[r];
        var cw = colX[c + gSpan] - cx;
        var ch = rowY[r + rSpan] - cy;

        // Compute effective cell style from table style layers
        var layers = [partStyles.wholeTbl];
        if (bandRow && !(firstRow && r === 0) && !(lastRow && r === nRows - 1)) {
          var brIdx = firstRow ? (r - 1) : r;
          layers.push(brIdx % 2 === 0 ? partStyles.band1H : partStyles.band2H);
        }
        if (bandCol && !(firstCol && c === 0) && !(lastCol && c === nCols - 1)) {
          var bcIdx = firstCol ? (c - 1) : c;
          layers.push(bcIdx % 2 === 0 ? partStyles.band1V : partStyles.band2V);
        }
        if (firstCol && c === 0) layers.push(partStyles.firstCol);
        if (lastCol && c + gSpan === nCols) layers.push(partStyles.lastCol);
        if (firstRow && r === 0) layers.push(partStyles.firstRow);
        if (lastRow && r + rSpan === nRows) layers.push(partStyles.lastRow);

        var cellFill = null, cellBold = null, cellItalic = null, cellTextColor = null;
        var cellBorders = { l: null, r: null, t: null, b: null };
        for (var li = 0; li < layers.length; li++) {
          var ly = layers[li];
          if (!ly) continue;
          if (ly.fill) cellFill = ly.fill;
          if (ly.bold !== undefined) cellBold = ly.bold;
          if (ly.italic !== undefined) cellItalic = ly.italic;
          if (ly.textColor) cellTextColor = ly.textColor;
          if (ly.borders) {
            if (ly.borders.t && r === 0) cellBorders.t = ly.borders.t;
            else if (ly.borders.ih && r > 0) cellBorders.t = ly.borders.ih;
            if (ly.borders.b && r + rSpan === nRows) cellBorders.b = ly.borders.b;
            else if (ly.borders.ih && r + rSpan < nRows) cellBorders.b = ly.borders.ih;
            if (ly.borders.l && c === 0) cellBorders.l = ly.borders.l;
            else if (ly.borders.iv && c > 0) cellBorders.l = ly.borders.iv;
            if (ly.borders.r && c + gSpan === nCols) cellBorders.r = ly.borders.r;
            else if (ly.borders.iv && c + gSpan < nCols) cellBorders.r = ly.borders.iv;
          }
        }

        var tcPr = kid(tc, 'tcPr');
        if (tcPr) {
          var localFill = parseFillSpec(tcPr, env.themeCtx, env.rels, null);
          if (localFill) cellFill = localFill;
          [['lnL', 'l'], ['lnR', 'r'], ['lnT', 't'], ['lnB', 'b']].forEach(function (pair) {
            var ln = kid(tcPr, pair[0]);
            if (ln) cellBorders[pair[1]] = parseLineSpec(ln, env.themeCtx, null);
          });
        }

        // Paint cell fill
        if (cellFill && cellFill.type !== 'none') {
          var fStyle = makeCanvasFill(ctx, cellFill, cw, ch, 0);
          if (fStyle) {
            ctx.save();
            ctx.translate(cx, cy);
            ctx.fillStyle = fStyle;
            ctx.fillRect(0, 0, cw, ch);
            ctx.restore();
          }
        }

        // Paint cell text
        var txBody = kid(tc, 'txBody');
        if (txBody) {
          var marL = tcPr ? attrInt(tcPr, 'marL', 91440) / EMU_PER_PT : 7.2;
          var marR = tcPr ? attrInt(tcPr, 'marR', 91440) / EMU_PER_PT : 7.2;
          var marT = tcPr ? attrInt(tcPr, 'marT', 45720) / EMU_PER_PT : 3.6;
          var marB = tcPr ? attrInt(tcPr, 'marB', 45720) / EMU_PER_PT : 3.6;
          var anchor = (tcPr && attr(tcPr, 'anchor')) || 'ctr';
          var localBodyPr = parseBodyPr(kid(txBody, 'bodyPr')) || {};
          var cellBodyPr = mergeObjects([
            { lIns: marL, rIns: marR, tIns: marT, bIns: marB, anchor: anchor, wrap: 'square', spcFirstLastPara: false },
            localBodyPr
          ]);
          var cellDefRPr = { fontSize: 12 };
          if (cellBold) cellDefRPr.bold = true;
          if (cellItalic) cellDefRPr.italic = true;
          var cellDefaultLst = { def: { defRPr: cellDefRPr } };
          ctx.save();
          ctx.beginPath();
          ctx.rect(cx, cy, cw, ch);
          ctx.clip();
          renderTxBody(ctx, txBody, [cx, cy, cx + cw, cy + ch], {
            bodyPr: cellBodyPr,
            themeCtx: env.themeCtx,
            presDefaultStyle: cellDefaultLst,
            styleFontRef: cellTextColor ? { color: cellTextColor, latinFont: '+mn-lt', eaFont: '+mn-ea' } : null,
            shapeLst: parseLstStyle(kid(txBody, 'lstStyle')),
            defaultAlign: 'l',
            slideNumber: env.slideNumber
          }, env.renderScale);
          ctx.restore();
        }

        deferredBorders.push({ cx: cx, cy: cy, cw: cw, ch: ch, b: cellBorders });
      }
    }

    // Draw all borders on top of fills so shared edges stay sharp
    for (var bi = 0; bi < deferredBorders.length; bi++) {
      var item = deferredBorders[bi];
      var drawSide = function (spec, x1, y1, x2, y2) {
        if (!spec || spec.type === 'none') return;
        ctx.strokeStyle = (spec.fill && spec.fill.color && spec.fill.color.css) || '#CBD5E1';
        ctx.lineWidth = spec.width;
        applyLineDash(ctx, spec.dash, spec.width);
        ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); ctx.stroke();
      };
      drawSide(item.b.t, item.cx, item.cy, item.cx + item.cw, item.cy);
      drawSide(item.b.b, item.cx, item.cy + item.ch, item.cx + item.cw, item.cy + item.ch);
      drawSide(item.b.l, item.cx, item.cy, item.cx, item.cy + item.ch);
      drawSide(item.b.r, item.cx + item.cw, item.cy, item.cx + item.cw, item.cy + item.ch);
    }
    ctx.setLineDash([]);
    ctx.restore();
  }

  /* ---------- Charts (c:chart -> Chart.js Offscreen High-DPI) ---------- */

  function readChartPoints(container, isCat) {
    if (!container) return [];
    if (isCat) {
      var ml = pathEl(container, ['multiLvlStrRef', 'multiLvlStrCache', 'lvl']) || pathEl(container, ['multiLvlStrCache', 'lvl']);
      if (ml) return readChartPtList(ml, true);
    }
    var host = kid(container, 'strLit') || kid(container, 'numLit') ||
               pathEl(container, ['strRef', 'strCache']) || pathEl(container, ['numRef', 'numCache']);
    if (!host) return [];
    return readChartPtList(host, isCat);
  }

  function readChartPtList(host, isCat) {
    var pts = kids(host, 'pt');
    var out = [];
    for (var i = 0; i < pts.length; i++) {
      var idx = attrInt(pts[i], 'idx', i);
      var vEl = kid(pts[i], 'v');
      var raw = vEl ? (vEl.textContent || '') : '';
      out[idx] = isCat ? raw : (raw === '' ? null : parseFloat(raw));
    }
    for (var j = 0; j < out.length; j++) {
      if (!(j in out)) out[j] = isCat ? '' : null;
    }
    return out;
  }

  function readChartSeriesName(ser, fallbackIdx) {
    var tx = kid(ser, 'tx');
    if (!tx) return 'Series ' + (fallbackIdx + 1);
    var v = kid(tx, 'v') || pathEl(tx, ['strRef', 'strCache', 'pt', 'v']);
    return (v && v.textContent) ? v.textContent.trim() : ('Series ' + (fallbackIdx + 1));
  }

  function renderChartNode(ctx, chartRoot, xfrm, env) {
    var ChartCtor = (env && env.ChartCtor) || global.Chart;
    if (!chartRoot || !ChartCtor) return;
    var x = xfrm.x, y = xfrm.y, w = xfrm.w, h = xfrm.h;
    if (w < 10 || h < 10) return;

    var chartEl = kid(chartRoot, 'chart');
    var plotArea = chartEl ? kid(chartEl, 'plotArea') : null;
    if (!plotArea) return;

    // Theme chart palette
    var cs = (env.themeCtx && env.themeCtx.theme && env.themeCtx.theme.clrScheme) || {};
    var palette = [
      '#' + (cs.accent1 || '4472C4'), '#' + (cs.accent2 || 'ED7D31'),
      '#' + (cs.accent3 || 'A5A5A5'), '#' + (cs.accent4 || 'FFC000'),
      '#' + (cs.accent5 || '5B9BD5'), '#' + (cs.accent6 || '70AD47')
    ];

    var titleEl = kid(chartEl, 'title');
    var titleText = titleEl ? collectAllText(titleEl).trim() : '';
    var legendEl = kid(chartEl, 'legend');
    var legendPosMap = { t: 'top', b: 'bottom', l: 'left', r: 'right', tr: 'right' };
    var legendPos = legendEl ? (legendPosMap[attr(kid(legendEl, 'legendPos'), 'val')] || 'bottom') : 'bottom';

    var labels = [];
    var datasets = [];
    var primaryType = 'bar';
    var indexAxis = 'x';
    var stacked = false;

    var plotKids = elementChildrenRaw(plotArea);
    var sIdx = 0;
    for (var pi = 0; pi < plotKids.length; pi++) {
      var node = plotKids[pi];
      var tag = localName(node);
      var cType = null;
      if (tag === 'barChart' || tag === 'bar3DChart') {
        cType = 'bar';
        var bdir = attr(kid(node, 'barDir'), 'val');
        if (bdir === 'bar') indexAxis = 'y';
        var grp = attr(kid(node, 'grouping'), 'val');
        if (grp === 'stacked' || grp === 'percentStacked') stacked = true;
      } else if (tag === 'lineChart' || tag === 'line3DChart') {
        cType = 'line';
      } else if (tag === 'areaChart' || tag === 'area3DChart') {
        cType = 'area';
      } else if (tag === 'pieChart' || tag === 'pie3DChart' || tag === 'ofPieChart') {
        cType = 'pie';
      } else if (tag === 'doughnutChart') {
        cType = 'doughnut';
      } else if (tag === 'radarChart') {
        cType = 'radar';
      } else if (tag === 'scatterChart') {
        cType = 'scatter';
      } else {
        continue;
      }
      if (!datasets.length) primaryType = (cType === 'area' ? 'line' : cType);

      var sers = kids(node, 'ser');
      for (var si = 0; si < sers.length; si++) {
        var ser = sers[si];
        var sName = readChartSeriesName(ser, sIdx);
        var spPr = kid(ser, 'spPr');
        var fillSpec = parseFillSpec(spPr, env.themeCtx, null, null);
        var lnSpec = parseLineSpec(spPr ? kid(spPr, 'ln') : null, env.themeCtx, null);
        var baseCol = (fillSpec && fillSpec.color && fillSpec.color.css) ||
                      (lnSpec && lnSpec.fill && lnSpec.fill.color && lnSpec.fill.color.css) ||
                      palette[sIdx % palette.length];

        if (cType === 'scatter') {
          var xs = readChartPoints(kid(ser, 'xVal'), false);
          var ys = readChartPoints(kid(ser, 'yVal'), false);
          var pts = [];
          for (var xi = 0; xi < Math.min(xs.length, ys.length); xi++) {
            if (xs[xi] != null && ys[xi] != null) pts.push({ x: xs[xi], y: ys[xi] });
          }
          datasets.push({ label: sName, data: pts, backgroundColor: baseCol, borderColor: baseCol, pointRadius: 4 });
        } else {
          var cats = readChartPoints(kid(ser, 'cat'), true);
          var vals = readChartPoints(kid(ser, 'val'), false);
          if (cats.length > labels.length) labels = cats;
          var ds = { label: sName, data: vals };
          if (cType === 'pie' || cType === 'doughnut') {
            var dpts = kids(ser, 'dPt');
            var dCols = vals.map(function (_, idx) { return palette[idx % palette.length]; });
            for (var di = 0; di < dpts.length; di++) {
              var dpIdx = attrInt(kid(dpts[di], 'idx'), 'val', -1);
              var dpFill = parseFillSpec(kid(dpts[di], 'spPr'), env.themeCtx, null, null);
              if (dpIdx >= 0 && dpFill && dpFill.color) dCols[dpIdx] = dpFill.color.css;
            }
            ds.backgroundColor = dCols;
            ds.borderColor = '#FFFFFF';
            ds.borderWidth = 1.5;
          } else if (cType === 'line' || cType === 'area' || cType === 'radar') {
            ds.type = cType === 'radar' ? 'radar' : 'line';
            ds.borderColor = baseCol;
            ds.backgroundColor = cType === 'area' || cType === 'radar' ? (baseCol.indexOf('#') === 0 ? baseCol + '40' : baseCol) : baseCol;
            ds.fill = (cType === 'area' || cType === 'radar');
            ds.borderWidth = lnSpec ? Math.max(1.5, lnSpec.width) : 2.5;
            ds.tension = (attr(kid(ser, 'smooth'), 'val') === '1') ? 0.35 : 0;
            ds.pointRadius = 3;
          } else {
            ds.type = 'bar';
            ds.backgroundColor = baseCol;
            ds.borderRadius = 2;
          }
          datasets.push(ds);
        }
        sIdx++;
      }
    }
    if (!datasets.length) return;
    if (!labels.length && primaryType !== 'scatter') {
      var maxLen = datasets[0].data.length;
      for (var li = 0; li < maxLen; li++) labels.push(String(li + 1));
    }

    // Background of chartSpace
    var csFill = parseFillSpec(kid(chartRoot, 'spPr'), env.themeCtx, null, null);
    if (csFill && csFill.type !== 'none') {
      ctx.save();
      ctx.translate(x, y);
      var cfs = makeCanvasFill(ctx, csFill, w, h, 0);
      if (cfs) { ctx.fillStyle = cfs; ctx.fillRect(0, 0, w, h); }
      ctx.restore();
    }

    // Render onto high-DPI offscreen canvas
    var scale = Math.max(1.5, env.renderScale || 2);
    var off = document.createElement('canvas');
    off.width = Math.max(1, Math.round(w * scale));
    off.height = Math.max(1, Math.round(h * scale));
    var octx = off.getContext('2d');
    var fontPx = Math.max(10, Math.round(11 * scale));

    var isCircular = (primaryType === 'pie' || primaryType === 'doughnut' || primaryType === 'radar');
    var chartCfg = {
      type: primaryType,
      data: { labels: labels, datasets: datasets },
      options: {
        animation: false,
        responsive: false,
        devicePixelRatio: 1,
        indexAxis: indexAxis,
        layout: { padding: Math.round(8 * scale) },
        plugins: {
          title: {
            display: !!titleText,
            text: titleText,
            color: '#1E293B',
            font: { size: Math.round(13 * scale), weight: 'bold' }
          },
          legend: {
            display: !!legendEl,
            position: legendPos,
            labels: { color: '#334155', font: { size: fontPx }, boxWidth: Math.round(12 * scale) }
          }
        },
        scales: isCircular ? {} : {
          x: { stacked: stacked, ticks: { color: '#475569', font: { size: fontPx } }, grid: { color: '#E2E8F0' } },
          y: { stacked: stacked, beginAtZero: true, ticks: { color: '#475569', font: { size: fontPx } }, grid: { color: '#E2E8F0' } }
        }
      }
    };
    try {
      var inst = new ChartCtor(octx, chartCfg);
      ctx.drawImage(off, x, y, w, h);
      inst.destroy();
    } catch (_) {}
  }

  /* ---------- GraphicFrame (Table / Chart / SmartArt) & Group Shapes (p:grpSp) ---------- */

  function renderGraphicFrameNode(ctx, gfEl, env) {
    var ph = getPhInfo(gfEl);
    var layoutPh = lookupPlaceholder(env.layoutPhMap, ph);
    var masterPh = lookupPlaceholder(env.masterPhMap, ph);
    var xfrm = mergeXfrm(masterPh && masterPh.xfrm, layoutPh && layoutPh.xfrm);
    xfrm = mergeXfrm(xfrm, parseXfrm(kid(gfEl, 'xfrm')));
    if (!xfrm || xfrm.x === undefined || !xfrm.w || !xfrm.h) return;

    var gData = pathEl(gfEl, ['graphic', 'graphicData']);
    if (!gData) return;

    var tbl = kid(gData, 'tbl');
    if (tbl) {
      renderTableNode(ctx, tbl, xfrm, env);
      return;
    }

    var chartRef = kid(gData, 'chart');
    if (chartRef) {
      var crid = attr(chartRef, 'id');
      var cRoot = crid && env.charts && env.charts[crid];
      if (cRoot) renderChartNode(ctx, cRoot, xfrm, env);
      return;
    }

    // SmartArt drawing cache (ppt/diagrams/drawing*.xml)
    var relIds = kid(gData, 'relIds');
    if (relIds && env.diagramDrawings && env.diagramDrawings.length) {
      var dmRid = attr(relIds, 'dm');
      var drawing = (dmRid && env.diagramByDm && env.diagramByDm[dmRid]) || env.diagramDrawings[0];
      if (drawing && drawing.spTree) {
        ctx.save();
        ctx.translate(xfrm.x, xfrm.y);
        renderSpTreeChildren(ctx, drawing.spTree, Object.assign({}, env, {
          rels: drawing.rels || env.rels
        }));
        ctx.restore();
      }
    }
  }

  function renderGroupNode(ctx, grpEl, env) {
    var grpSpPr = kid(grpEl, 'grpSpPr');
    var xfrm = grpSpPr ? parseXfrm(kid(grpSpPr, 'xfrm')) : null;
    var grpFill = grpSpPr ? parseFillSpec(grpSpPr, env.themeCtx, env.rels, null, env.groupFill) : null;
    var childEnv = (grpFill && grpFill.type !== 'none') ? Object.assign({}, env, { groupFill: grpFill }) : env;
    ctx.save();
    if (xfrm && xfrm.w && xfrm.h) {
      // Exact OOXML affine matrix stack: outer box center rotate + flip, then map child space [chOff..chOff+chExt] -> [0..ext]
      ctx.translate(xfrm.x + xfrm.w / 2, xfrm.y + xfrm.h / 2);
      if (xfrm.rot) ctx.rotate(xfrm.rot * Math.PI / 180);
      if (xfrm.flipH || xfrm.flipV) ctx.scale(xfrm.flipH ? -1 : 1, xfrm.flipV ? -1 : 1);
      ctx.translate(-xfrm.w / 2, -xfrm.h / 2);
      if (xfrm.chW && xfrm.chH) {
        ctx.scale(xfrm.w / xfrm.chW, xfrm.h / xfrm.chH);
        ctx.translate(-(xfrm.chX || 0), -(xfrm.chY || 0));
      }
    }
    renderSpTreeChildren(ctx, grpEl, childEnv);
    ctx.restore();
  }

  function renderSpTreeChildren(ctx, containerEl, env) {
    var nodes = Array.isArray(containerEl) ? containerEl : elementChildrenRaw(containerEl);
    for (var i = 0; i < nodes.length; i++) {
      var node = nodes[i];
      var tag = localName(node);
      if (tag === 'sp') renderShapeNode(ctx, node, env, false);
      else if (tag === 'cxnSp') renderShapeNode(ctx, node, env, true);
      else if (tag === 'pic') renderPictureNode(ctx, node, env);
      else if (tag === 'graphicFrame') renderGraphicFrameNode(ctx, node, env);
      else if (tag === 'grpSp') renderGroupNode(ctx, node, env);
    }
  }

  /* =========================================================================
   * 9. Background & Notes & Media Preloading
   * ========================================================================= */

  function parseSlideBgSpec(root, themeCtx, rels) {
    var bg = pathEl(root, ['cSld', 'bg']);
    if (!bg) return null;
    var bgPr = kid(bg, 'bgPr');
    if (bgPr) {
      var f = parseFillSpec(bgPr, themeCtx, rels, null);
      if (f) return f;
    }
    var bgRef = kid(bg, 'bgRef');
    if (bgRef) {
      var idx = attrInt(bgRef, 'idx', 0);
      var phClr = resolveColorNode(bgRef, themeCtx, null);
      if (idx >= 1001 && themeCtx && themeCtx.theme && themeCtx.theme.fmtScheme.bgFillStyles.length) {
        var stNode = themeCtx.theme.fmtScheme.bgFillStyles[idx - 1001] || themeCtx.theme.fmtScheme.bgFillStyles[0];
        if (stNode) {
          var rf = parseFillSpec({ childNodes: [stNode] }, themeCtx, rels, phClr);
          if (rf) return rf;
        }
      }
      if (phClr) return { type: 'solid', color: phClr };
    }
    return null;
  }

  function paintBackground(ctx, bgSpec, W, H, mediaCache) {
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, W, H);
    if (!bgSpec || bgSpec.type === 'none') return;
    if (bgSpec.type === 'image') {
      var img = mediaCache[bgSpec.partPath];
      if (img) drawBlipImage(ctx, img, bgSpec, W, H);
      return;
    }
    var f = makeCanvasFill(ctx, bgSpec, W, H, 0);
    if (f) {
      ctx.fillStyle = f;
      ctx.fillRect(0, 0, W, H);
    }
  }

  function extractNotesText(notesRoot) {
    if (!notesRoot) return '';
    var spTree = pathEl(notesRoot, ['cSld', 'spTree']);
    if (!spTree) return '';
    var sps = kids(spTree, 'sp');
    var out = [];
    for (var i = 0; i < sps.length; i++) {
      var ph = getPhInfo(sps[i]);
      if (ph && (ph.type === 'sldNum' || ph.type === 'sldImg' || ph.type === 'hdr' || ph.type === 'ftr' || ph.type === 'dt')) {
        continue;
      }
      var txBody = kid(sps[i], 'txBody');
      if (!txBody) continue;
      var ps = kids(txBody, 'p');
      for (var pi = 0; pi < ps.length; pi++) {
        var line = collectAllText(ps[pi]).trim();
        if (line) out.push(line);
      }
    }
    return out.join('\n').trim();
  }

  function extractSlideTextSummary(slideRoot) {
    var titleText = '';
    var bodyLines = [];
    var spTree = pathEl(slideRoot, ['cSld', 'spTree']);
    if (!spTree) return { titleText: '', bodyLines: [] };
    (function walk(container) {
      var ch = elementChildrenRaw(container);
      for (var i = 0; i < ch.length; i++) {
        var n = ch[i];
        var t = localName(n);
        if (t === 'grpSp') { walk(n); continue; }
        if (t !== 'sp') continue;
        var ph = getPhInfo(n);
        var txBody = kid(n, 'txBody');
        if (!txBody) continue;
        var ps = kids(txBody, 'p');
        var texts = [];
        for (var pi = 0; pi < ps.length; pi++) {
          var s = collectAllText(ps[pi]).trim();
          if (s) texts.push(s);
        }
        if (!texts.length) continue;
        if (ph && (ph.type === 'title' || ph.type === 'ctrTitle') && !titleText) {
          titleText = texts.join(' ');
        } else {
          bodyLines.push(texts.join(' '));
        }
      }
    })(spTree);
    return { titleText: titleText, bodyLines: bodyLines };
  }

  function guessImageMime(path) {
    var low = String(path || '').toLowerCase();
    if (/\.png$/.test(low)) return 'image/png';
    if (/\.jpe?g$/.test(low)) return 'image/jpeg';
    if (/\.gif$/.test(low)) return 'image/gif';
    if (/\.webp$/.test(low)) return 'image/webp';
    if (/\.svg$/.test(low)) return 'image/svg+xml';
    if (/\.bmp$/.test(low)) return 'image/bmp';
    return '';
  }

  function loadImageFromZip(zip, zipIndex, partPath, mediaCache) {
    if (!partPath || mediaCache[partPath] !== undefined) return Promise.resolve(mediaCache[partPath] || null);
    var mime = guessImageMime(partPath);
    if (!mime) {
      mediaCache[partPath] = null;
      return Promise.resolve(null);
    }
    var entry = zipEntry(zip, zipIndex, partPath);
    if (!entry) {
      mediaCache[partPath] = null;
      return Promise.resolve(null);
    }
    return entry.async('base64').then(function (b64) {
      return new Promise(function (resolve) {
        var img = new Image();
        img.onload = function () { mediaCache[partPath] = img; resolve(img); };
        img.onerror = function () { mediaCache[partPath] = null; resolve(null); };
        img.src = 'data:' + mime + ';base64,' + b64;
      });
    }).catch(function () {
      mediaCache[partPath] = null;
      return null;
    });
  }

  function preloadRelsImages(zip, zipIndex, rels, mediaCache) {
    if (!rels) return Promise.resolve();
    var tasks = [];
    Object.keys(rels).forEach(function (rid) {
      var r = rels[rid];
      if (!r.external && r.type.indexOf('/image') >= 0 && r.resolved) {
        tasks.push(loadImageFromZip(zip, zipIndex, r.resolved, mediaCache));
      }
    });
    return Promise.all(tasks);
  }

  /* =========================================================================
   * 10. Public Entry Point: PptxCanvas.parseAndRender(fileOrBuf, options)
   * ========================================================================= */

  function ensurePresetShapes(shapesUrl, presetShapesObj) {
    if (presetShapesObj && typeof presetShapesObj === 'object') {
      global.SV_PRESET_SHAPES = presetShapesObj;
      return Promise.resolve(presetShapesObj);
    }
    if (global.SV_PRESET_SHAPES || typeof SV_PRESET_SHAPES !== 'undefined') {
      return Promise.resolve(global.SV_PRESET_SHAPES || SV_PRESET_SHAPES);
    }
    if (!shapesUrl || typeof fetch !== 'function') return Promise.resolve(null);
    if (ensurePresetShapes._promise) return ensurePresetShapes._promise;
    ensurePresetShapes._promise = fetch(shapesUrl).then(function (resp) {
      if (!resp.ok) throw new Error('Shapes load failed: ' + resp.status);
      return resp.json();
    }).then(function (data) {
      global.SV_PRESET_SHAPES = data;
      return data;
    }).catch(function () {
      ensurePresetShapes._promise = null;
      return null;
    });
    return ensurePresetShapes._promise;
  }

  function parseAndRender(fileOrBuf, options) {
    options = options || {};
    var maxWidth = options.maxWidth || 1920;
    var maxSlides = options.maxSlides || 120;
    var onProgress = typeof options.onProgress === 'function' ? options.onProgress : function () {};
    var JSZipLib = options.jszip || global.JSZip;
    var ChartCtor = options.chart || global.Chart || null;

    if (!JSZipLib || typeof JSZipLib.loadAsync !== 'function') {
      return Promise.reject(new Error('JSZip is required to parse PPTX files (pass options.jszip or load JSZip globally).'));
    }

    return Promise.all([
      JSZipLib.loadAsync(fileOrBuf),
      ensurePresetShapes(options.shapesUrl, options.presetShapes)
    ]).then(function (pair) {
      var zip = pair[0];
      var zipIndex = buildZipIndex(zip);
      var mediaCache = {};
      var themeCache = {};
      var masterCache = {};
      var layoutCache = {};

      function loadTheme(themePath) {
        if (!themePath) return Promise.resolve(parseThemeXml(null));
        var k = themePath.toLowerCase();
        if (themeCache[k]) return themeCache[k];
        themeCache[k] = readZipXml(zip, zipIndex, themePath).then(parseThemeXml);
        return themeCache[k];
      }

      function loadMaster(masterPath) {
        if (!masterPath) return Promise.resolve(null);
        var k = masterPath.toLowerCase();
        if (masterCache[k]) return masterCache[k];
        masterCache[k] = Promise.all([
          readZipXml(zip, zipIndex, masterPath),
          readRels(zip, zipIndex, masterPath)
        ]).then(function (res) {
          var root = res[0], rels = res[1];
          if (!root) return null;
          var themePath = '';
          Object.keys(rels).forEach(function (rid) {
            if (rels[rid].type.indexOf('/theme') >= 0) themePath = rels[rid].resolved;
          });
          return Promise.all([
            loadTheme(themePath || 'ppt/theme/theme1.xml'),
            preloadRelsImages(zip, zipIndex, rels, mediaCache)
          ]).then(function (tRes) {
            var theme = tRes[0];
            var clrMap = parseClrMap(kid(root, 'clrMap'), DEFAULT_CLRMAP);
            var txStylesEl = kid(root, 'txStyles');
            var txStyles = {
              title: txStylesEl ? parseLstStyle(kid(txStylesEl, 'titleStyle')) : null,
              body: txStylesEl ? parseLstStyle(kid(txStylesEl, 'bodyStyle')) : null,
              other: txStylesEl ? parseLstStyle(kid(txStylesEl, 'otherStyle')) : null
            };
            var spTree = pathEl(root, ['cSld', 'spTree']);
            var extracted = extractPlaceholdersAndBgShapes(spTree);
            return {
              path: masterPath,
              root: root,
              rels: rels,
              theme: theme,
              clrMap: clrMap,
              txStyles: txStyles,
              phMap: extracted,
              bgShapes: extracted.bgShapes
            };
          });
        });
        return masterCache[k];
      }

      function loadLayout(layoutPath) {
        if (!layoutPath) return Promise.resolve(null);
        var k = layoutPath.toLowerCase();
        if (layoutCache[k]) return layoutCache[k];
        layoutCache[k] = Promise.all([
          readZipXml(zip, zipIndex, layoutPath),
          readRels(zip, zipIndex, layoutPath)
        ]).then(function (res) {
          var root = res[0], rels = res[1];
          if (!root) return null;
          var masterPath = '';
          Object.keys(rels).forEach(function (rid) {
            if (rels[rid].type.indexOf('/slideMaster') >= 0) masterPath = rels[rid].resolved;
          });
          return Promise.all([
            loadMaster(masterPath || 'ppt/slideMasters/slideMaster1.xml'),
            preloadRelsImages(zip, zipIndex, rels, mediaCache)
          ]).then(function (mRes) {
            var master = mRes[0];
            var clrMap = parseClrMapOvr(root, master ? master.clrMap : DEFAULT_CLRMAP);
            var spTree = pathEl(root, ['cSld', 'spTree']);
            var extracted = extractPlaceholdersAndBgShapes(spTree);
            var showMasterSp = attr(root, 'showMasterSp') !== '0';
            return {
              path: layoutPath,
              root: root,
              rels: rels,
              master: master,
              clrMap: clrMap,
              showMasterSp: showMasterSp,
              phMap: extracted,
              bgShapes: extracted.bgShapes
            };
          });
        });
        return layoutCache[k];
      }

      return Promise.all([
        readZipXml(zip, zipIndex, 'ppt/presentation.xml'),
        readRels(zip, zipIndex, 'ppt/presentation.xml'),
        readZipXml(zip, zipIndex, 'ppt/tableStyles.xml')
      ]).then(function (presRes) {
        var presRoot = presRes[0];
        var presRels = presRes[1];
        var tableStyles = parseTableStylesXml(presRes[2]);
        if (!presRoot) throw new Error('Invalid PPTX file: missing ppt/presentation.xml');

        var sldSz = kid(presRoot, 'sldSz');
        var slideW = sldSz ? (attrFloat(sldSz, 'cx', 12192000) / EMU_PER_PT) : 960;
        var slideH = sldSz ? (attrFloat(sldSz, 'cy', 6858000) / EMU_PER_PT) : 540;
        if (!(slideW > 10) || !(slideH > 10)) { slideW = 960; slideH = 540; }

        // Target high-DPI canvas dimensions (e.g. 1920x1080 for 16:9, 1440x1080 for 4:3)
        var targetH = Math.round(maxWidth * 9 / 16);
        var renderScale = Math.min(maxWidth / slideW, targetH / slideH);
        renderScale = Math.max(1.5, Math.min(3.0, renderScale));
        var canvasW = Math.round(slideW * renderScale);
        var canvasH = Math.round(slideH * renderScale);

        var presDefaultStyle = parseLstStyle(kid(presRoot, 'defaultTextStyle'));

        // Ordered slide paths
        var slidePaths = [];
        var sldIdLst = kid(presRoot, 'sldIdLst');
        if (sldIdLst) {
          var sldIds = kids(sldIdLst, 'sldId');
          for (var i = 0; i < sldIds.length; i++) {
            var rid = attr(sldIds[i], 'id');
            if (rid && presRels[rid] && presRels[rid].resolved) {
              slidePaths.push(presRels[rid].resolved);
            }
          }
        }
        // Fallback: discover slides by filename order if sldIdLst is missing
        if (!slidePaths.length) {
          Object.keys(zip.files).forEach(function (k) {
            if (/^ppt\/slides\/slide\d+\.xml$/i.test(k)) slidePaths.push(k);
          });
          slidePaths.sort(function (a, b) {
            return parseInt(a.match(/(\d+)\.xml$/i)[1], 10) - parseInt(b.match(/(\d+)\.xml$/i)[1], 10);
          });
        }

        var total = Math.min(slidePaths.length, maxSlides);
        var results = [];
        var notesFound = 0;
        var chain = Promise.resolve();

        for (var idx = 0; idx < total; idx++) {
          (function (sIdx) {
            chain = chain.then(function () {
              var spath = slidePaths[sIdx];
              onProgress(sIdx, total, 'Rendering PPTX slide ' + (sIdx + 1) + ' of ' + total + '...');
              return Promise.all([
                readZipXml(zip, zipIndex, spath),
                readRels(zip, zipIndex, spath)
              ]).then(function (sRes) {
                var slideRoot = sRes[0];
                var slideRels = sRes[1];
                if (!slideRoot) return;

                var layoutPath = '', notesPath = '';
                var chartEntries = [];
                var diagramDrawPaths = [];
                var diagramDataEntries = [];
                Object.keys(slideRels).forEach(function (rid) {
                  var r = slideRels[rid];
                  if (r.type.indexOf('/slideLayout') >= 0) layoutPath = r.resolved;
                  else if (r.type.indexOf('/notesSlide') >= 0) notesPath = r.resolved;
                  else if (r.type.indexOf('/chart') >= 0 && !r.external) chartEntries.push({ rid: rid, path: r.resolved });
                  else if (r.type.indexOf('/diagramDrawing') >= 0 && !r.external) diagramDrawPaths.push(r.resolved);
                  else if (r.type.indexOf('/diagramData') >= 0 && !r.external) diagramDataEntries.push({ rid: rid, path: r.resolved });
                });

                var loadCharts = Promise.all(chartEntries.map(function (ce) {
                  return readZipXml(zip, zipIndex, ce.path).then(function (xml) { return { rid: ce.rid, xml: xml }; });
                }));

                var loadDiagrams = Promise.all(diagramDrawPaths.map(function (dp) {
                  return Promise.all([readZipXml(zip, zipIndex, dp), readRels(zip, zipIndex, dp)]).then(function (dr) {
                    return preloadRelsImages(zip, zipIndex, dr[1], mediaCache).then(function () {
                      return { path: dp, spTree: dr[0] ? kid(dr[0], 'spTree') : null, rels: dr[1] };
                    });
                  });
                }));

                return Promise.all([
                  loadLayout(layoutPath),
                  notesPath ? readZipXml(zip, zipIndex, notesPath) : Promise.resolve(null),
                  preloadRelsImages(zip, zipIndex, slideRels, mediaCache),
                  loadCharts,
                  loadDiagrams
                ]).then(function (allRes) {
                  var layout = allRes[0];
                  var notesRoot = allRes[1];
                  var chartList = allRes[3];
                  var diagramDrawings = allRes[4];
                  var master = layout ? layout.master : null;

                  var chartsMap = {};
                  for (var ci = 0; ci < chartList.length; ci++) {
                    if (chartList[ci].xml) chartsMap[chartList[ci].rid] = chartList[ci].xml;
                  }

                  var theme = (master && master.theme) || parseThemeXml(null);
                  var clrMap = parseClrMapOvr(slideRoot, layout ? layout.clrMap : (master ? master.clrMap : DEFAULT_CLRMAP));
                  var themeCtx = { theme: theme, clrMap: clrMap };

                  var showMasterSp = attr(slideRoot, 'showMasterSp') !== '0';

                  // Resolve 3-tier background cascade: slide -> layout -> master
                  var bgSpec = parseSlideBgSpec(slideRoot, themeCtx, slideRels) ||
                               (layout && parseSlideBgSpec(layout.root, { theme: theme, clrMap: layout.clrMap }, layout.rels)) ||
                               (master && parseSlideBgSpec(master.root, { theme: theme, clrMap: master.clrMap }, master.rels));

                  var canvas = document.createElement('canvas');
                  canvas.width = canvasW;
                  canvas.height = canvasH;
                  var ctx = canvas.getContext('2d');
                  ctx.save();
                  ctx.scale(renderScale, renderScale);

                  // 1. Background
                  paintBackground(ctx, bgSpec, slideW, slideH, mediaCache);

                  var baseEnv = {
                    themeCtx: themeCtx,
                    presDefaultStyle: presDefaultStyle,
                    tableStyles: tableStyles,
                    mediaCache: mediaCache,
                    master: master,
                    masterPhMap: master ? master.phMap : null,
                    layoutPhMap: layout ? layout.phMap : null,
                    masterRels: master ? master.rels : null,
                    layoutRels: layout ? layout.rels : null,
                    renderScale: renderScale,
                    slideNumber: sIdx + 1,
                    charts: chartsMap,
                    diagramDrawings: diagramDrawings,
                    ChartCtor: ChartCtor
                  };

                  // 2. Master decorative shapes (non-placeholders)
                  if (showMasterSp && master && (!layout || layout.showMasterSp) && master.bgShapes.length) {
                    renderSpTreeChildren(ctx, master.bgShapes, Object.assign({}, baseEnv, {
                      rels: master.rels,
                      themeCtx: { theme: theme, clrMap: master.clrMap },
                      masterPhMap: null,
                      layoutPhMap: null
                    }));
                  }

                  // 3. Layout decorative shapes (non-placeholders)
                  if (showMasterSp && layout && layout.bgShapes.length) {
                    renderSpTreeChildren(ctx, layout.bgShapes, Object.assign({}, baseEnv, {
                      rels: layout.rels,
                      themeCtx: { theme: theme, clrMap: layout.clrMap },
                      layoutPhMap: null
                    }));
                  }

                  // 4. Slide shapes, pictures, tables, charts, connectors, SmartArt, groups
                  var slideSpTree = pathEl(slideRoot, ['cSld', 'spTree']);
                  if (slideSpTree) {
                    renderSpTreeChildren(ctx, slideSpTree, Object.assign({}, baseEnv, {
                      rels: slideRels
                    }));
                  }

                  ctx.restore();

                  var notesText = extractNotesText(notesRoot);
                  if (notesText) notesFound++;
                  var summary = extractSlideTextSummary(slideRoot);

                  results.push({
                    canvas: canvas,
                    notes: notesText,
                    titleText: summary.titleText,
                    bodyLines: summary.bodyLines,
                    slideNumber: sIdx + 1
                  });
                });
              });
            });
          })(idx);
        }

        return chain.then(function () {
          return {
            slideWidthPt: slideW,
            slideHeightPt: slideH,
            canvasWidth: canvasW,
            canvasHeight: canvasH,
            slides: results,
            notesFound: notesFound
          };
        });
      });
    });
  }

  var api = {
    version: '1.0.0',
    parseAndRender: parseAndRender
  };

  global.PptxCanvas = api;
  global.SVPptxEngine = api;

  if (typeof module === 'object' && module && typeof module.exports === 'object') {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
