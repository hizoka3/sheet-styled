/* sheet-styled: tests for cell styles (cell.s), frozen panes (ws["!freeze"]) and their
 * coexistence with comments / number formats. Loaded from the end of test.js.
 * Fixtures are generated here; nothing depends on test_files. */
/* eslint-env mocha, node */
var assert = require('assert'), fs = require('fs'), path = require('path');
var X = require('./');

/* --- helpers --- */
function zip_parts(buf) {
	var z = X.CFB.read(buf, {type:"buffer"}), out = {};
	z.FullPaths.forEach(function(p, i) { if(z.FileIndex[i].content && p.slice(-1) != "/") out[p.replace(/^Root Entry\//, "")] = Buffer.from(z.FileIndex[i].content).toString("utf8"); });
	return out;
}
function write(wb, opts) { var o = {type:"buffer", bookType:"xlsx", compression:false}; for(var k in (opts||{})) o[k] = opts[k]; return X.write(wb, o); }
function book(ws) { var wb = X.utils.book_new(); X.utils.book_append_sheet(wb, ws, "S"); return wb; }
function count(str, re) { return (str.match(re)||[]).length; }
function inner(xml, tag) { var m = xml.match(new RegExp("<" + tag + "[ >][\\s\\S]*?</" + tag + ">")); return m ? m[0] : ""; }
/* names of the direct children of the first <tag> element (no namespaces in what we write) */
function children(xml, tag) {
	var start = xml.search(new RegExp("<" + tag + "[ >]"));
	if(start == -1) return null;
	var out = [], depth = 0, re = /<(\/?)([A-Za-z][\w:]*)[^>]*?(\/?)>/g, m;
	re.lastIndex = start;
	while((m = re.exec(xml))) {
		if(m[1]) { if(--depth == 0) break; }
		else { if(depth == 1) out.push(m[2]); if(!m[3]) ++depth; else if(depth == 0) break; }
	}
	return out;
}
/* every child must be known and children must appear in schema order */
function assert_order(xml, tag, order) {
	var kids = children(xml, tag);
	assert.ok(kids, "missing <" + tag + ">");
	var last = -1;
	kids.forEach(function(k) {
		var i = order.indexOf(k);
		assert.ok(i > -1, "<" + k + "> is not a known child of <" + tag + ">");
		assert.ok(i >= last, "<" + k + "> out of order inside <" + tag + ">: " + kids.join(","));
		last = i;
	});
	return kids;
}
function each_element(xml, tag, fn) { var re = new RegExp("<" + tag + "[ >][\\s\\S]*?</" + tag + ">", "g"), m; while((m = re.exec(xml))) fn(m[0]); }

/* ECMA-376 Part 1 sequences */
var ORDER = {
	styleSheet: ["numFmts","fonts","fills","borders","cellStyleXfs","cellXfs","cellStyles","dxfs","tableStyles","colors","extLst"],
	worksheet: ["sheetPr","dimension","sheetViews","sheetFormatPr","cols","sheetData","sheetCalcPr","sheetProtection","protectedRanges","scenarios","autoFilter","sortState","dataConsolidate","customSheetViews","mergeCells","phoneticPr","conditionalFormatting","dataValidations","hyperlinks","printOptions","pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks","customProperties","cellWatches","ignoredErrors","smartTags","drawing","legacyDrawing","legacyDrawingHF","picture","oleObjects","controls","webPublishItems","tableParts","extLst"],
	sheetView: ["pane","selection","pivotSelection","extLst"],
	font: ["b","i","strike","condense","extend","outline","shadow","u","vertAlign","sz","color","name","family","charset","scheme"],
	border: ["start","end","left","right","top","bottom","diagonal","vertical","horizontal"],
	patternFill: ["fgColor","bgColor"],
	xf: ["alignment","protection","extLst"]
};
function assert_ooxml_order(parts) {
	var sty = parts["xl/styles.xml"];
	assert_order(sty, "styleSheet", ORDER.styleSheet);
	each_element(inner(sty, "fonts"), "font", function(f) { assert_order(f, "font", ORDER.font); });
	each_element(inner(sty, "borders"), "border", function(b) { assert_order(b, "border", ORDER.border); });
	each_element(inner(sty, "fills"), "patternFill", function(f) { assert_order(f, "patternFill", ORDER.patternFill); });
	each_element(inner(sty, "cellXfs"), "xf", function(x) { assert_order(x, "xf", ORDER.xf); });
	/* reserved records */
	assert.equal(inner(sty, "fonts").indexOf('<fonts count="' + count(inner(sty, "fonts"), /<font>/g) + '"><font><sz val="12"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'), 0);
	assert.equal(inner(sty, "fills").indexOf('<fills count="' + count(inner(sty, "fills"), /<fill>/g) + '"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'), 0);
	assert.equal(inner(sty, "borders").indexOf('<borders count="' + count(inner(sty, "borders"), /<border>/g) + '"><border><left/><right/><top/><bottom/><diagonal/></border>'), 0);
	var xfs = inner(sty, "cellXfs");
	assert.equal(xfs.indexOf('<cellXfs count="' + count(xfs, /<xf /g) + '"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'), 0);
	/* every xf must point at existing records; every cell at an existing xf */
	var nfont = count(inner(sty, "fonts"), /<font>/g), nfill = count(inner(sty, "fills"), /<fill>/g), nborder = count(inner(sty, "borders"), /<border>/g), nxf = count(xfs, /<xf /g);
	(xfs.match(/<xf [^>]*>/g)||[]).forEach(function(x) {
		assert.ok(+x.match(/fontId="(\d+)"/)[1] < nfont, x);
		assert.ok(+x.match(/fillId="(\d+)"/)[1] < nfill, x);
		assert.ok(+x.match(/borderId="(\d+)"/)[1] < nborder, x);
	});
	Object.keys(parts).forEach(function(p) {
		if(!/^xl\/worksheets\/sheet\d+\.xml$/.test(p)) return;
		assert_order(parts[p], "worksheet", ORDER.worksheet);
		assert_order(parts[p], "sheetView", ORDER.sheetView);
		(parts[p].match(/<c [^>]*>/g)||[]).forEach(function(c) { var m = c.match(/ s="(\d+)"/); if(m) assert.ok(+m[1] < nxf, c); });
	});
}

var GREEN = {fill:{fgColor:{rgb:"C6EFCE"}}, font:{bold:true, color:{rgb:"006100"}}};

describe('sheet-styled: cell styles', function() {
	it('writes fill/font and reads the fill back where CE exposes it (cellStyles)', function() {
		var ws = X.utils.aoa_to_sheet([["verde", 5, "plain"]]);
		ws.A1.s = GREEN;
		ws.B1.s = {fill:{patternType:"solid", fgColor:{rgb:"FFEB9C"}}};
		var buf = write(book(ws)), parts = zip_parts(buf), sty = parts["xl/styles.xml"];
		assert_ooxml_order(parts);
		assert.ok(sty.indexOf('<font><b/><sz val="12"/><color rgb="FF006100"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>') > -1);
		assert.ok(sty.indexOf('<fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/><bgColor indexed="64"/></patternFill></fill>') > -1);
		assert.ok(sty.indexOf('<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>') > -1);
		var wb = X.read(buf, {cellStyles:true}), rs = wb.Sheets.S;
		assert.equal(rs.A1.v, "verde"); assert.equal(rs.B1.v, 5); assert.equal(rs.C1.v, "plain");
		assert.equal(rs.A1.s.patternType, "solid"); assert.equal(rs.A1.s.fgColor.rgb, "C6EFCE");
		assert.equal(rs.B1.s.fgColor.rgb, "FFEB9C");
		assert.ok(!rs.C1.s || !rs.C1.s.fgColor);
		/* CE parses fonts into the workbook style tables */
		assert.equal(wb.Styles.Fonts.length, 2);
		assert.equal(wb.Styles.Fonts[1].bold, 1);
		assert.equal(wb.Styles.Fonts[1].color.rgb, "006100");
		assert.equal(wb.Styles.CellXf[1].fontId, 1); assert.equal(wb.Styles.CellXf[1].fillId, 2);
	});

	it('deduplicates: 100 cells with the same style add exactly one xf', function() {
		var aoa = []; for(var r = 0; r < 100; ++r) aoa.push(["x" + r]);
		var ws = X.utils.aoa_to_sheet(aoa);
		/* a fresh (deep-equal) object per cell: dedupe is by value, not by reference */
		for(var i = 1; i <= 100; ++i) ws["A" + i].s = JSON.parse(JSON.stringify(GREEN));
		var parts = zip_parts(write(book(ws))), sty = parts["xl/styles.xml"];
		assert_ooxml_order(parts);
		assert.ok(sty.indexOf('<cellXfs count="2">') > -1);
		assert.ok(sty.indexOf('<fonts count="2">') > -1);
		assert.ok(sty.indexOf('<fills count="3">') > -1);
		assert.ok(sty.indexOf('<borders count="1">') > -1);
		assert.equal(count(parts["xl/worksheets/sheet1.xml"], / s="1"/g), 100);
	});

	it('shares fonts/fills across different xfs', function() {
		var ws = X.utils.aoa_to_sheet([[1, 2, 3]]);
		ws.A1.s = {font:{bold:true}, fill:{fgColor:{rgb:"FF0000"}}};
		ws.B1.s = {font:{bold:true}};
		ws.C1.s = {fill:{fgColor:{rgb:"FF0000"}}, alignment:{horizontal:"center"}};
		var sty = zip_parts(write(book(ws)))["xl/styles.xml"];
		assert.ok(sty.indexOf('<fonts count="2">') > -1);
		assert.ok(sty.indexOf('<fills count="3">') > -1);
		assert.ok(sty.indexOf('<cellXfs count="4">') > -1);
	});

	it('accepts rgb with #, lowercase and 8-digit ARGB; ignores garbage', function() {
		var ws = X.utils.aoa_to_sheet([[1, 2, 3, 4, 5]]);
		ws.A1.s = {fill:{fgColor:{rgb:"#c6efce"}}};
		ws.B1.s = {fill:{fgColor:{rgb:"C6EFCE"}}};
		ws.C1.s = {fill:{fgColor:{rgb:"FFC6EFCE"}}};
		ws.D1.s = {fill:{fgColor:{rgb:"#80c6efce"}}};
		ws.E1.s = {fill:{fgColor:{rgb:"verde"}}, font:{color:{rgb:"12345"}}};
		var parts = zip_parts(write(book(ws))), sty = parts["xl/styles.xml"], sh = parts["xl/worksheets/sheet1.xml"];
		assert_ooxml_order(parts);
		/* A1, B1 and C1 are the same colour: one fill, one xf */
		assert.ok(sty.indexOf('<fills count="4">') > -1);
		assert.ok(sty.indexOf('<fgColor rgb="FFC6EFCE"/>') > -1);
		assert.ok(sty.indexOf('<fgColor rgb="80C6EFCE"/>') > -1);
		assert.ok(sh.indexOf('<c r="A1" s="1"><v>1</v></c><c r="B1" s="1"><v>2</v></c><c r="C1" s="1"><v>3</v></c><c r="D1" s="2"><v>4</v></c><c r="E1"><v>5</v></c>') > -1);
	});

	it('combines cell.z, s.numFmt and styles; unstyled cells never reuse a styled xf', function() {
		var ws = X.utils.aoa_to_sheet([[0.5, 0.25, 1234.5, 0.75, new Date(Date.UTC(2026, 0, 2)), new Date(Date.UTC(2026, 0, 3))]]);
		ws.A1.z = "0%"; ws.A1.s = {font:{bold:true}};      /* styled + z, written before the plain one */
		ws.B1.z = "0%";                                    /* plain cell with the same format */
		ws.C1.s = {font:{bold:true}, numFmt:"#,##0.00"};   /* numFmt via the style object */
		ws.D1.z = "0.0%"; ws.D1.s = {numFmt:"0.00"};       /* cell.z wins; nothing else in s -> plain xf */
		ws.E1.s = {fill:{fgColor:{rgb:"FFFF00"}}};         /* styled date keeps its date format */
		var buf = write(book(ws)), parts = zip_parts(buf), sty = parts["xl/styles.xml"];
		assert_ooxml_order(parts);
		assert.ok(sty.indexOf('<xf numFmtId="9" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>') > -1);
		assert.ok(sty.indexOf('<xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>') > -1);
		assert.ok(sty.indexOf('<xf numFmtId="4" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>') > -1);
		assert.ok(sty.indexOf('<xf numFmtId="14" fontId="0" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>') > -1);
		var rs = X.read(buf, {cellStyles:true, cellNF:true}).Sheets.S;
		assert.equal(rs.A1.w, "50%"); assert.equal(rs.B1.w, "25%");
		assert.equal(rs.C1.w, "1,234.50"); assert.equal(rs.D1.w, "75.0%");
		assert.equal(rs.E1.z, "m/d/yy"); assert.equal(rs.E1.s.fgColor.rgb, "FFFF00");
		assert.equal(rs.F1.z, "m/d/yy"); assert.ok(!rs.F1.s.fgColor);
		assert.ok(!rs.B1.s.fgColor);
	});

	it('writes borders and alignment', function() {
		var ws = X.utils.aoa_to_sheet([["a", "b"]]);
		ws.A1.s = {border:{top:{style:"thin"}, bottom:{style:"double", color:{rgb:"FF0000"}}, left:{style:"nope"}}, alignment:{horizontal:"center", vertical:"top", wrapText:true, indent:2}};
		ws.B1.s = {alignment:{horizontal:"sideways"}, border:{}}; /* nothing valid -> unstyled */
		var buf = write(book(ws)), parts = zip_parts(buf), sty = parts["xl/styles.xml"];
		assert_ooxml_order(parts);
		assert.ok(sty.indexOf('<border><left/><right/><top style="thin"><color auto="1"/></top><bottom style="double"><color rgb="FFFF0000"/></bottom><diagonal/></border>') > -1);
		assert.ok(sty.indexOf('<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" indent="2"/></xf>') > -1);
		assert.ok(sty.indexOf('<cellXfs count="2">') > -1);
		var wb = X.read(buf, {cellStyles:true});
		assert.equal(wb.Styles.CellXf[1].alignment.horizontal, "center");
		assert.equal(wb.Styles.CellXf[1].alignment.wrapText, true);
		assert.equal(wb.Styles.Borders.length, 2);
	});

	it('writes empty cells that only carry a style', function() {
		var ws = {"!ref":"A1:B1", A1:{t:"z", s:{fill:{fgColor:{rgb:"D9D9D9"}}}}, B1:{t:"z"}};
		var buf = write(book(ws)), sh = zip_parts(buf)["xl/worksheets/sheet1.xml"];
		assert.ok(sh.indexOf('<c r="A1" s="1"></c>') > -1);
		assert.equal(sh.indexOf('r="B1"'), -1);
		assert.equal(X.read(buf, {cellStyles:true}).Sheets.S.A1.s.fgColor.rgb, "D9D9D9");
	});

	it('does not leak style state between writes', function() {
		var ws = X.utils.aoa_to_sheet([["a"]]); ws.A1.s = GREEN;
		var wb = book(ws), opts = {type:"buffer", bookType:"xlsx", compression:false};
		var a = X.write(wb, opts), b = X.write(wb, opts);
		assert.ok(Buffer.from(a).equals(Buffer.from(b)));
		var plain = zip_parts(write(book(X.utils.aoa_to_sheet([["a"]]))))["xl/styles.xml"];
		assert.ok(plain.indexOf('<fonts count="1">') > -1 && plain.indexOf('<fills count="2">') > -1 && plain.indexOf('<cellXfs count="1">') > -1);
	});

	it('ignores the raw fill record that CE puts in .s when reading', function() {
		var ws = X.utils.aoa_to_sheet([["a"]]); ws.A1.s = GREEN;
		var rt = X.read(write(book(ws)), {cellStyles:true});
		var sty = zip_parts(write(rt))["xl/styles.xml"];
		assert.ok(sty.indexOf('<fills count="2">') > -1);
	});

	it('other formats ignore cell.s and !freeze silently', function() {
		var ws = X.utils.aoa_to_sheet([["a", 1]]); ws.A1.s = GREEN; ws.B1.s = {numFmt:"0.00"}; ws["!freeze"] = {ySplit:1};
		var plain = X.utils.aoa_to_sheet([["a", 1]]);
		["xlsb", "ods", "xls", "biff5", "xlml", "csv", "html"].forEach(function(bt) {
			var o1 = {type:"buffer", bookType:bt, compression:false}, o2 = {type:"buffer", bookType:bt, compression:false};
			assert.ok(Buffer.from(X.write(book(ws), o1)).equals(Buffer.from(X.write(book(plain), o2))), bt);
		});
		var xlsm = zip_parts(write(book(ws), {bookType:"xlsm"}));
		assert.ok(xlsm["xl/styles.xml"].indexOf('<fills count="3">') > -1);
		assert.ok(xlsm["xl/worksheets/sheet1.xml"].indexOf("<pane ") > -1);
	});
});

describe('sheet-styled: frozen panes', function() {
	function sv(fr) { var ws = X.utils.aoa_to_sheet([[1,2],[3,4]]); if(fr !== undefined) ws["!freeze"] = fr; var parts = zip_parts(write(book(ws))); assert_ooxml_order(parts); return inner(parts["xl/worksheets/sheet1.xml"], "sheetViews"); }
	it('header row', function() {
		assert.equal(sv({ySplit:1}), '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>');
	});
	it('first columns', function() {
		assert.equal(sv({xSplit:2}), '<sheetViews><sheetView workbookViewId="0"><pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"/><selection pane="topRight" activeCell="C1" sqref="C1"/></sheetView></sheetViews>');
	});
	it('rows and columns', function() {
		assert.equal(sv({xSplit:1, ySplit:3}), '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="3" topLeftCell="B4" activePane="bottomRight" state="frozen"/><selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="B4" sqref="B4"/></sheetView></sheetViews>');
	});
	it('nothing for empty / invalid values', function() {
		var none = '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
		[undefined, null, {}, {xSplit:0, ySplit:0}, {ySplit:-1}, {ySplit:"x"}, true].forEach(function(fr) { assert.equal(sv(fr), none); });
	});
});

describe('sheet-styled: styles + number formats + comments + freeze together', function() {
	it('keeps every feature and a valid part order', function() {
		var ws = X.utils.aoa_to_sheet([["Alumno", "Cuota"], ["Alumno 01 Demo", 2000], ["Total", {t:"n", v:2000, f:"SUM(B2:B2)"}]]);
		ws.A1.s = ws.B1.s = {font:{bold:true, color:{rgb:"FFFFFF"}}, fill:{fgColor:{rgb:"1F4E79"}}, alignment:{horizontal:"center"}};
		ws.B2.s = {fill:{fgColor:{rgb:"FFEB9C"}}}; ws.B2.z = '"$"#,##0';
		ws.B2.c = [{a:"Tesorero", t:"Pagó $2000 de $5000, le falta $3000"}]; ws.B2.c.hidden = true;
		ws.A2.c = [{a:"Tesorero", t:"visible"}];
		ws.B3.s = {font:{bold:true}}; ws.B3.z = '"$"#,##0';
		ws["!freeze"] = {xSplit:1, ySplit:1};
		ws["!cols"] = [{wch:20}, {wch:12}];
		ws["!merges"] = [{s:{r:5,c:0}, e:{r:5,c:1}}];
		var buf = write(book(ws), {bookSST:true}), parts = zip_parts(buf), sh = parts["xl/worksheets/sheet1.xml"];
		assert_ooxml_order(parts);
		assert.deepEqual(children(sh, "worksheet"), ["dimension","sheetViews","cols","sheetData","mergeCells","ignoredErrors","legacyDrawing"]);
		assert.ok(parts["xl/comments1.xml"].indexOf("le falta $3000") > -1);
		var vml = parts["xl/drawings/vmlDrawing1.vml"];
		assert.equal(count(vml, /visibility:hidden/g), 1);
		assert.equal(count(vml, /<x:Visible\/>/g), 1);
		var rs = X.read(buf, {cellStyles:true, cellFormula:true}).Sheets.S;
		assert.equal(rs.B2.c[0].t, "Pagó $2000 de $5000, le falta $3000"); assert.equal(rs.B2.c[0].a, "Tesorero");
		assert.equal(rs.B2.c.hidden, true); assert.ok(!rs.A2.c.hidden);
		assert.equal(rs.B2.w, "$2,000"); assert.equal(rs.B2.s.fgColor.rgb, "FFEB9C");
		assert.equal(rs.A1.s.fgColor.rgb, "1F4E79");
		assert.equal(rs.B3.f, "SUM(B2:B2)"); assert.equal(rs.B3.w, "$2,000");
	});
});

describe('sheet-styled: golden files', function() {
	var G = require('./golden/make_golden.js'), fresh = null;
	/* the number format table is process-global and other suites load formats into it,
	   so the reference build runs in a clean process */
	function rebuilt(i) {
		if(!fresh) fresh = JSON.parse(require('child_process').execFileSync(process.execPath, ["-e",
			'var G = require("./golden/make_golden.js"); process.stdout.write(JSON.stringify(G.GOLDEN.map(function(g, i) { return G.build(i).toString("base64"); })));'
		], {cwd:__dirname, maxBuffer:1<<26}).toString());
		return Buffer.from(fresh[i], "base64");
	}
	G.GOLDEN.forEach(function(g, i) {
		it(g[0] + ' is in sync, well ordered and reopens', function() {
			var disk = fs.readFileSync(path.join(__dirname, 'golden', g[0]));
			var pd = zip_parts(disk), pm = zip_parts(rebuilt(i));
			assert.deepEqual(Object.keys(pd), Object.keys(pm));
			Object.keys(pd).forEach(function(p) { assert.ok(pd[p] === pm[p], g[0] + " " + p + " differs from golden/make_golden.js (run `node golden/make_golden.js`)"); });
			assert_ooxml_order(pd);
			var wb = X.read(disk, {cellStyles:true, cellFormula:true});
			assert.equal(wb.SheetNames.length, 1);
		});
	});
	it('payment grid: colours, comments, freeze and formulas', function() {
		var disk = fs.readFileSync(path.join(__dirname, 'golden', '03-cuadro-de-pagos.xlsx'));
		var ws = X.read(disk, {cellStyles:true, cellFormula:true}).Sheets["Cuadro de pagos"], seen = {}, amber = 0, comments = 0;
		for(var r = 2; r <= 13; ++r) "BCDEFG".split("").forEach(function(c) {
			var cell = ws[c + r], rgb = cell.s.fgColor.rgb; seen[rgb] = 1;
			if(rgb == "FFEB9C") { ++amber; assert.ok(/^Pagó \$\d+ de \$\d+, le falta \$\d+$/.test(cell.c[0].t)); }
			if(cell.c) ++comments;
		});
		assert.deepEqual(Object.keys(seen).sort(), ["C6EFCE", "D9D9D9", "FFC7CE", "FFEB9C"]);
		assert.ok(amber > 0); assert.equal(amber, comments);
		assert.equal(ws.B14.f, "SUM(B2:B13)"); assert.equal(ws.H14.f, "SUM(H2:H13)"); assert.equal(ws.H2.f, "SUM(B2:G2)");
		var sum = 0; for(var i = 2; i <= 13; ++i) sum += ws["B" + i].t == "n" ? ws["B" + i].v : 0;
		assert.equal(ws.B14.v, sum);
		assert.ok(zip_parts(disk)["xl/worksheets/sheet1.xml"].indexOf('<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>') > -1);
	});
	it('unstyled golden has only the reserved style records', function() {
		var sty = zip_parts(fs.readFileSync(path.join(__dirname, 'golden', '04-sin-estilos.xlsx')))["xl/styles.xml"];
		assert.ok(sty.indexOf('<fonts count="1">') > -1 && sty.indexOf('<fills count="2">') > -1 && sty.indexOf('<borders count="1">') > -1);
		assert.equal(sty.indexOf("<alignment"), -1);
	});
});
