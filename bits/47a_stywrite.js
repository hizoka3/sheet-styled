/* sheet-styled: cell style writer (XLSX/XLSM only).
 *
 * Everything that turns `cell.s` and `ws["!freeze"]` into XML lives in this file so that
 * merging a new upstream SheetJS release stays small. Upstream files only call into it
 * at points marked with `// sheet-styled:` (47_styxml, 66_wscommon, 67_wsxml).
 *
 * State lives on the per-write `opts.cellXfs` array (`cellXfs.ss`), which upstream
 * recreates on every write, so nothing leaks between workbooks.
 *
 * Reserved indices (ECMA-376 / Excel expectations): fonts[0] default font, fills[0] none,
 * fills[1] gray125, borders[0] empty, cellXfs[0] default xf. Extra records start after. */

var SS_BORDER_STYLES = { thin:1, medium:1, thick:1, dashed:1, dotted:1, "double":1, hair:1, mediumDashed:1, dashDot:1, mediumDashDot:1, dashDotDot:1, mediumDashDotDot:1, slantDashDot:1 };
var SS_PATTERNS = { solid:1, mediumGray:1, darkGray:1, lightGray:1, darkHorizontal:1, darkVertical:1, darkDown:1, darkUp:1, darkGrid:1, darkTrellis:1, lightHorizontal:1, lightVertical:1, lightDown:1, lightUp:1, lightGrid:1, lightTrellis:1, gray125:1, gray0625:1 };
var SS_HALIGN = { general:1, left:1, center:1, right:1, fill:1, justify:1, centerContinuous:1, distributed:1 };
var SS_VALIGN = { top:1, center:1, bottom:1, justify:1, distributed:1 };
var SS_UNDERLINE = { "double":1, singleAccounting:1, doubleAccounting:1 };
/* CT_Border child order */
var SS_BORDER_SIDES = ["left", "right", "top", "bottom"];

/* does this cell carry a style object in the sheet-styled shape?
   (cells read with cellStyles:true carry the raw fill record in .s; that shape is ignored) */
function sheet_styled_has(cell)/*:boolean*/ {
	var s = cell.s;
	if(s == null || typeof s !== "object") return false;
	return s.font != null || s.fill != null || s.border != null || s.alignment != null || s.numFmt != null;
}

/* "RRGGBB", "#RRGGBB", "AARRGGBB", "#AARRGGBB" -> "AARRGGBB"; anything else -> "" */
function sheet_styled_argb(color)/*:string*/ {
	if(color == null) return "";
	var rgb = typeof color === "string" ? color : color.rgb;
	if(typeof rgb !== "string") return "";
	rgb = rgb.replace(/^#/, "").toUpperCase();
	if(/^[0-9A-F]{6}$/.test(rgb)) return "FF" + rgb;
	if(/^[0-9A-F]{8}$/.test(rgb)) return rgb;
	return "";
}

/* 18.8.22 font CT_Font -- children in the order Excel writes them:
   b i strike u sz color name family scheme */
function sheet_styled_font_xml(font)/*:string*/ {
	if(font == null || typeof font !== "object") return "";
	var o = "", set = false;
	if(font.bold) { o += "<b/>"; set = true; }
	if(font.italic) { o += "<i/>"; set = true; }
	if(font.strike) { o += "<strike/>"; set = true; }
	if(font.underline) { o += SS_UNDERLINE[font.underline] ? '<u val="' + font.underline + '"/>' : "<u/>"; set = true; }
	var sz = +font.sz;
	if(sz > 0 && sz <= 409) set = true; else sz = 12;
	o += '<sz val="' + sz + '"/>';
	var argb = sheet_styled_argb(font.color);
	if(argb) { o += '<color rgb="' + argb + '"/>'; set = true; }
	else o += '<color theme="1"/>';
	if(typeof font.name === "string" && font.name) {
		/* no scheme: a scheme would make Excel replace the name with the theme font */
		o += '<name val="' + escapexml(font.name.slice(0, 31)) + '"/>'; set = true;
	} else o += '<name val="Calibri"/><family val="2"/><scheme val="minor"/>';
	return set ? "<font>" + o + "</font>" : "";
}

/* 18.8.20 fill CT_Fill / 18.8.32 patternFill: fgColor then bgColor */
function sheet_styled_fill_xml(fill)/*:string*/ {
	if(fill == null || typeof fill !== "object") return "";
	var fg = sheet_styled_argb(fill.fgColor), bg = sheet_styled_argb(fill.bgColor);
	var pt = fill.patternType;
	if(pt == null) pt = fg ? "solid" : "";
	if(!SS_PATTERNS[pt]) return "";
	if(pt == "solid" && !fg) return "";
	var o = '<fill><patternFill patternType="' + pt + '">';
	if(fg) o += '<fgColor rgb="' + fg + '"/>';
	if(bg) o += '<bgColor rgb="' + bg + '"/>';
	else if(pt == "solid") o += '<bgColor indexed="64"/>';
	return o + "</patternFill></fill>";
}

/* 18.8.4 border CT_Border: left right top bottom diagonal */
function sheet_styled_border_xml(border)/*:string*/ {
	if(border == null || typeof border !== "object") return "";
	var o = "", set = false;
	for(var i = 0; i < SS_BORDER_SIDES.length; ++i) {
		var side = SS_BORDER_SIDES[i], b = border[side];
		if(b != null && typeof b === "object" && SS_BORDER_STYLES[b.style]) {
			var argb = sheet_styled_argb(b.color);
			o += "<" + side + ' style="' + b.style + '">' + (argb ? '<color rgb="' + argb + '"/>' : '<color auto="1"/>') + "</" + side + ">";
			set = true;
		} else o += "<" + side + "/>";
	}
	return set ? "<border>" + o + "<diagonal/></border>" : "";
}

/* 18.8.1 alignment CT_CellAlignment */
function sheet_styled_alignment_xml(al)/*:string*/ {
	if(al == null || typeof al !== "object") return "";
	var p = ({}/*:any*/), set = false;
	if(SS_HALIGN[al.horizontal]) { p.horizontal = al.horizontal; set = true; }
	if(SS_VALIGN[al.vertical]) { p.vertical = al.vertical; set = true; }
	if(al.textRotation != null && (al.textRotation == 255 || (al.textRotation >= 0 && al.textRotation <= 180))) { p.textRotation = Math.floor(al.textRotation); set = true; }
	if(al.wrapText) { p.wrapText = "1"; set = true; }
	if(al.indent > 0 && al.indent <= 250) { p.indent = Math.floor(al.indent); set = true; }
	return set ? writextag("alignment", null, p) : "";
}

/* deduplicate a serialized record; returns its index in the styleSheet collection */
function sheet_styled_intern(list/*:Array<string>*/, map, xml/*:string*/, base/*:number*/)/*:number*/ {
	if(!xml) return 0;
	var idx = map[xml];
	if(idx == null) { idx = map[xml] = base + list.length; list.push(xml); }
	return idx;
}

/* returns the cellXfs index for a styled cell (creating records on demand) */
function sheet_styled_xf(cellXfs/*:Array<any>*/, cell/*:Cell*/, opts)/*:number*/ {
	var s = cell.s;
	var ss = cellXfs.ss || (cellXfs.ss = { fonts: [], fontMap: {}, fills: [], fillMap: {}, borders: [], borderMap: {}, xfMap: {} });
	/* number format: cell.z wins over s.numFmt */
	var z = cell.z;
	if(z == null) {
		if(typeof s.numFmt === "string") z = s.numFmt;
		else if(typeof s.numFmt === "number" && table_fmt[s.numFmt] != null) z = table_fmt[s.numFmt];
	}
	var fontId = sheet_styled_intern(ss.fonts, ss.fontMap, sheet_styled_font_xml(s.font), 1);
	var fillId = sheet_styled_intern(ss.fills, ss.fillMap, sheet_styled_fill_xml(s.fill), 2);
	var borderId = sheet_styled_intern(ss.borders, ss.borderMap, sheet_styled_border_xml(s.border), 1);
	var alignment = sheet_styled_alignment_xml(s.alignment);
	/* nothing usable in .s: behave exactly like an unstyled cell */
	if(!fontId && !fillId && !borderId && !alignment) return get_cell_style(cellXfs, {z:z}, opts);
	var numFmtId = get_cell_style(cellXfs, {z:z}, opts, true);
	var key = numFmtId + "|" + fontId + "|" + fillId + "|" + borderId + "|" + alignment;
	var idx = ss.xfMap[key];
	if(idx != null) return idx;
	var xf = ({ numFmtId:numFmtId, fontId:fontId, fillId:fillId, borderId:borderId, xfId:0 }/*:any*/);
	if(numFmtId) xf.applyNumberFormat = 1;
	if(fontId) xf.applyFont = 1;
	if(fillId) xf.applyFill = 1;
	if(borderId) xf.applyBorder = 1;
	if(alignment) xf.applyAlignment = 1;
	/* marker: keeps get_cell_style from reusing this xf for unstyled cells; holds the child XML */
	xf.ss = { alignment: alignment };
	idx = ss.xfMap[key] = cellXfs.length;
	cellXfs[idx] = xf;
	return idx;
}

/* 18.8.45 xf CT_Xf with optional <alignment> child */
function sheet_styled_write_xf(xf)/*:string*/ {
	var p = ({}/*:any*/);
	for(var k in xf) if(Object.prototype.hasOwnProperty.call(xf, k) && k != "ss") p[k] = xf[k];
	return writextag("xf", xf.ss.alignment || null, p);
}

/* called by write_sty_xml right after upstream pushes the default <fonts>, <fills> and
   <borders> (the last three entries of `o`): appends the collected records, fixes counts */
function sheet_styled_patch_sty(o/*:Array<string>*/, opts)/*:void*/ {
	var ss = opts && opts.cellXfs && opts.cellXfs.ss;
	if(!ss) return;
	var parts = [["fonts", ss.fonts, 1], ["fills", ss.fills, 2], ["borders", ss.borders, 1]];
	for(var i = 0; i < 3; ++i) {
		var tag = parts[i][0], extra = parts[i][1], base = parts[i][2], j = o.length - 3 + i;
		if(!extra.length) continue;
		var open = "<" + tag + ' count="' + base + '">', close = "</" + tag + ">";
		if(o[j].slice(0, open.length) != open || o[j].slice(-close.length) != close) throw new Error("sheet-styled: unexpected default <" + tag + "> in write_sty_xml");
		o[j] = "<" + tag + ' count="' + (base + extra.length) + '">' + o[j].slice(open.length, -close.length) + extra.join("") + close;
	}
}

/* 18.3.1.66 pane + 18.3.1.78 selection for ws["!freeze"] = { xSplit, ySplit } */
function sheet_styled_pane(ws)/*:string*/ {
	var fr = ws && ws["!freeze"];
	if(fr == null || typeof fr !== "object") return "";
	var x = Math.floor(+fr.xSplit || 0), y = Math.floor(+fr.ySplit || 0);
	if(!(x > 0 && x < 16384)) x = 0;
	if(!(y > 0 && y < 1048576)) y = 0;
	if(!x && !y) return "";
	var tl = encode_cell({c:x, r:y});
	var active = x && y ? "bottomRight" : y ? "bottomLeft" : "topRight";
	var p = ({}/*:any*/);
	if(x) p.xSplit = x;
	if(y) p.ySplit = y;
	p.topLeftCell = tl; p.activePane = active; p.state = "frozen";
	var o = writextag("pane", null, p);
	if(x && y) o += '<selection pane="topRight"/><selection pane="bottomLeft"/>';
	return o + writextag("selection", null, { pane:active, activeCell:tl, sqref:tl });
}
