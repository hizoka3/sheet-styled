/* sheet-styled golden files: synthetic workbooks to open in real Excel and Google Sheets.
 * Regenerate with `node golden/make_golden.js`. test_styles.js checks the files on disk
 * still match what this script builds. All data here is invented. */
var path = require("path"), fs = require("fs");
var XLSX = require("../");

var FIXED_DATE = new Date(Date.UTC(2026, 11, 11));
function book(sheets) {
	var wb = XLSX.utils.book_new();
	sheets.forEach(function(s) { XLSX.utils.book_append_sheet(wb, s[1], s[0]); });
	wb.Props = { Title: "sheet-styled golden", Author: "sheet-styled", CreatedDate: FIXED_DATE, ModifiedDate: FIXED_DATE };
	return wb;
}
function put(ws, addr, v, s, extra) {
	var cell = v == null ? { t: "z" } : typeof v === "number" ? { t: "n", v: v } : { t: "s", v: v };
	if(s) cell.s = s;
	if(extra) for(var k in extra) cell[k] = extra[k];
	ws[addr] = cell;
	return cell;
}

/* 1: fills and fonts */
function fills_and_fonts() {
	var ws = {}, r = 1;
	put(ws, "A1", "Qué debe verse", { font: { bold: true } }); put(ws, "B1", "Muestra", { font: { bold: true } });
	var rows = [
		["Fondo verde claro, letra verde oscura", { fill: { fgColor: { rgb: "C6EFCE" } }, font: { color: { rgb: "006100" } } }],
		["Fondo ámbar, letra café", { fill: { fgColor: { rgb: "FFEB9C" } }, font: { color: { rgb: "9C5700" } } }],
		["Fondo rojo claro, letra rojo oscuro", { fill: { fgColor: { rgb: "FFC7CE" } }, font: { color: { rgb: "9C0006" } } }],
		["Fondo gris", { fill: { fgColor: { rgb: "D9D9D9" } } }],
		["Fondo azul fuerte, letra blanca en negrita (rgb con #)", { fill: { fgColor: { rgb: "#1F4E79" } }, font: { bold: true, color: { rgb: "#FFFFFF" } } }],
		["Fondo amarillo puro (rgb de 8 dígitos FFFFFF00)", { fill: { patternType: "solid", fgColor: { rgb: "FFFFFF00" } } }],
		["Sin fondo, negrita", { font: { bold: true } }],
		["Sin fondo, cursiva", { font: { italic: true } }],
		["Sin fondo, subrayado", { font: { underline: true } }],
		["Sin fondo, tachado", { font: { strike: true } }],
		["Negrita + cursiva + subrayado, letra roja", { font: { bold: true, italic: true, underline: true, color: { rgb: "FF0000" } } }],
		["Letra grande (18 pt)", { font: { sz: 18 } }],
		["Letra chica (8 pt)", { font: { sz: 8 } }],
		["Fuente Courier New (monoespaciada)", { font: { name: "Courier New" } }],
		["Fuente Times New Roman 14 pt azul", { font: { name: "Times New Roman", sz: 14, color: { rgb: "0000FF" } } }],
		["Celda normal, sin ningún estilo", null]
	];
	rows.forEach(function(row) { ++r; put(ws, "A" + r, row[0]); put(ws, "B" + r, "Texto Abc 123", row[1]); });
	++r; put(ws, "A" + r, "Celda VACÍA con fondo verde (a la derecha)"); put(ws, "B" + r, null, { fill: { fgColor: { rgb: "C6EFCE" } } });
	++r; put(ws, "A" + r, "Número 1234,5 con formato #,##0.00 y fondo ámbar"); put(ws, "B" + r, 1234.5, { fill: { fgColor: { rgb: "FFEB9C" } }, numFmt: "#,##0.00" });
	++r; put(ws, "A" + r, "Número 0,25 como 25% en negrita (cell.z + estilo)"); put(ws, "B" + r, 0.25, { font: { bold: true } }, { z: "0%" });
	ws["!ref"] = "A1:B" + r;
	ws["!cols"] = [{ wch: 52 }, { wch: 22 }];
	return book([["Fondos y fuentes", ws]]);
}

/* 2: borders and alignment */
function borders_and_alignment() {
	var ws = {}, r = 1;
	put(ws, "A1", "Qué debe verse", { font: { bold: true } }); put(ws, "C1", "Muestra", { font: { bold: true } });
	function all(style, rgb) { var b = { style: style }; if(rgb) b.color = { rgb: rgb }; return { top: b, bottom: b, left: b, right: b }; }
	var rows = [
		["Borde fino negro en los cuatro lados", { border: all("thin") }],
		["Borde medio en los cuatro lados", { border: all("medium") }],
		["Borde grueso en los cuatro lados", { border: all("thick") }],
		["Borde de guiones (dashed)", { border: all("dashed") }],
		["Borde punteado (dotted)", { border: all("dotted") }],
		["Borde doble", { border: all("double") }],
		["Borde muy fino (hair)", { border: all("hair") }],
		["Borde fino ROJO en los cuatro lados", { border: all("thin", "FF0000") }],
		["Solo borde inferior grueso azul", { border: { bottom: { style: "thick", color: { rgb: "0000FF" } } } }],
		["Solo izquierda (medio) y derecha (doble)", { border: { left: { style: "medium" }, right: { style: "double" } } }],
		["Texto alineado a la IZQUIERDA", { alignment: { horizontal: "left" }, border: all("thin") }],
		["Texto CENTRADO", { alignment: { horizontal: "center" }, border: all("thin") }],
		["Texto alineado a la DERECHA", { alignment: { horizontal: "right" }, border: all("thin") }],
		["Sangría de 2 niveles a la izquierda", { alignment: { horizontal: "left", indent: 2 }, border: all("thin") }]
	];
	/* blank row between samples so adjacent borders do not touch */
	rows.forEach(function(row) { r += 2; put(ws, "A" + r, row[0]); put(ws, "C" + r, "Muestra", row[1]); });
	var tall = [
		["Fila alta: texto ARRIBA", { alignment: { vertical: "top" }, border: all("thin") }, "Muestra"],
		["Fila alta: texto al MEDIO (vertical) y centrado", { alignment: { vertical: "center", horizontal: "center" }, border: all("thin") }, "Muestra"],
		["Fila alta: texto ABAJO", { alignment: { vertical: "bottom" }, border: all("thin") }, "Muestra"],
		["Fila alta: texto largo que SE AJUSTA en varias líneas", { alignment: { wrapText: true, vertical: "top" }, border: all("thin") }, "Este texto es largo y debe partirse en varias líneas dentro de la celda"]
	];
	var hrows = [];
	tall.forEach(function(row) { r += 2; put(ws, "A" + r, row[0]); put(ws, "C" + r, row[2], row[1]); hrows[r - 1] = { hpt: 48 }; });
	ws["!rows"] = hrows;
	ws["!ref"] = "A1:C" + r;
	ws["!cols"] = [{ wch: 50 }, { wch: 3 }, { wch: 26 }];
	return book([["Bordes y alineación", ws]]);
}

/* 3: synthetic payment grid: students x activities, frozen header + first column */
function payment_grid() {
	var GREEN = { fill: { fgColor: { rgb: "C6EFCE" } }, font: { color: { rgb: "006100" } } };
	var AMBER = { fill: { fgColor: { rgb: "FFEB9C" } }, font: { color: { rgb: "9C5700" } } };
	var RED = { fill: { fgColor: { rgb: "FFC7CE" } }, font: { color: { rgb: "9C0006" } } };
	var GRAY = { fill: { fgColor: { rgb: "D9D9D9" } }, font: { color: { rgb: "7F7F7F" } }, alignment: { horizontal: "center" } };
	var thin = { style: "thin", color: { rgb: "808080" } };
	var HEAD = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { fgColor: { rgb: "1F4E79" } }, alignment: { horizontal: "center", vertical: "center", wrapText: true }, border: { bottom: thin } };
	var NAME = { font: { bold: true } };
	var TOTAL = { font: { bold: true }, border: { top: { style: "double", color: { rgb: "000000" } } } };
	var MONEY = '"$"#,##0';
	var acts = [["Cuota marzo", 5000], ["Cuota abril", 5000], ["Paseo de curso", 12000], ["Día del profesor", 3000], ["Rifa", 8000], ["Polerón", 25000]];
	var ws = {}, cols = "BCDEFG";
	put(ws, "A1", "Alumno (inventado)", HEAD);
	acts.forEach(function(a, i) { put(ws, cols.charAt(i) + "1", a[0] + "\n$" + a[1], HEAD); });
	put(ws, "H1", "Pagado", HEAD);
	var N = 12, sums = [0, 0, 0, 0, 0, 0];
	for(var r = 0; r < N; ++r) {
		var row = r + 2, rowsum = 0;
		put(ws, "A" + row, "Alumno " + (r < 9 ? "0" : "") + (r + 1) + " Demo", NAME);
		for(var c = 0; c < acts.length; ++c) {
			var due = acts[c][1], k = (r * 7 + c * 5) % 10, addr = cols.charAt(c) + row;
			if(k < 5) { put(ws, addr, due, GREEN, { z: MONEY }); rowsum += due; sums[c] += due; }
			else if(k < 7) {
				var paid = Math.round(due * (k == 5 ? 0.4 : 0.7));
				var cell = put(ws, addr, paid, AMBER, { z: MONEY });
				cell.c = [{ a: "sheet-styled", t: "Pagó $" + paid + " de $" + due + ", le falta $" + (due - paid) }];
				cell.c.hidden = true;
				rowsum += paid; sums[c] += paid;
			}
			else if(k < 9) put(ws, addr, 0, RED, { z: MONEY });
			else put(ws, addr, "No aplica", GRAY);
		}
		put(ws, "H" + row, rowsum, NAME, { z: MONEY, f: "SUM(B" + row + ":G" + row + ")" });
	}
	var trow = N + 2, grand = 0;
	put(ws, "A" + trow, "TOTAL", TOTAL);
	for(var j = 0; j < acts.length; ++j) { grand += sums[j]; put(ws, cols.charAt(j) + trow, sums[j], TOTAL, { z: MONEY, f: "SUM(" + cols.charAt(j) + "2:" + cols.charAt(j) + (trow - 1) + ")" }); }
	put(ws, "H" + trow, grand, TOTAL, { z: MONEY, f: "SUM(H2:H" + (trow - 1) + ")" });
	var leg = trow + 2;
	put(ws, "A" + leg, "Qué debe verse:", { font: { bold: true } });
	["Verde = pagado completo. Ámbar = pago parcial, con un comentario (triángulo rojo en la esquina) que dice cuánto falta.",
	 "Rojo = no ha pagado ($0). Gris = no aplica. Encabezado azul con letra blanca en dos líneas.",
	 "Al bajar o ir a la derecha, la fila 1 y la columna A quedan FIJAS.",
	 "La fila TOTAL y la columna Pagado son fórmulas SUM en negrita: cambia un monto y deben recalcularse."
	].forEach(function(t, i) { put(ws, "A" + (leg + 1 + i), t); });
	/* filler rows so there is something to scroll */
	for(var f = 0; f < 40; ++f) put(ws, "A" + (leg + 6 + f), "Fila de relleno " + (f + 1) + " (para probar que el encabezado queda fijo al bajar)");
	ws["!ref"] = "A1:H" + (leg + 45);
	ws["!cols"] = [{ wch: 22 }, { wch: 13 }, { wch: 13 }, { wch: 15 }, { wch: 16 }, { wch: 11 }, { wch: 11 }, { wch: 12 }];
	ws["!rows"] = [{ hpt: 34 }];
	ws["!freeze"] = { xSplit: 1, ySplit: 1 };
	return book([["Cuadro de pagos", ws]]);
}

/* 4: no styles at all (must be byte-identical to what sheet-styled 1.0.0 / SheetJS CE 0.20.3 writes) */
function no_styles() {
	/* dates are serial numbers (5-mar-2026, 17-apr-2026): a Date cell is written in the
	   local time zone, so the file would differ between machines */
	var ws = XLSX.utils.aoa_to_sheet([
		["Libro SIN estilos: debe verse como un Excel común", null, null, null],
		["Nombre", "Monto", "Fecha", "Porcentaje"],
		["Alumno 01 Demo", 15000, 46086, 0.5],
		["Alumno 02 Demo", 7500.5, 46129, 0.125],
		["Total", { t: "n", v: 22500.5, f: "SUM(B3:B4)" }, null, null]
	]);
	ws["B3"].z = "#,##0"; ws["B4"].z = "#,##0.00"; ws["B5"].z = "#,##0.00";
	ws["C3"].z = ws["C4"].z = "dd/mm/yyyy";
	ws["D3"].z = ws["D4"].z = "0.0%";
	ws["A3"].c = [{ a: "sheet-styled", t: "Comentario en un libro sin estilos" }];
	ws["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 3 } }];
	ws["!cols"] = [{ wch: 24 }, { wch: 12 }, { wch: 12 }, { wch: 12 }];
	return book([["Sin estilos", ws]]);
}

/* the unstyled book is built first: the number format table is process-global, so building it
   after the others would leak their custom formats into its styles.xml */
var GOLDEN = [
	["04-sin-estilos.xlsx", no_styles],
	["01-fondos-y-fuentes.xlsx", fills_and_fonts],
	["02-bordes-y-alineacion.xlsx", borders_and_alignment],
	["03-cuadro-de-pagos.xlsx", payment_grid]
];
var WOPTS = { type: "buffer", bookType: "xlsx", compression: true };
exports.GOLDEN = GOLDEN;
exports.WOPTS = WOPTS;
exports.build = function(i) { return XLSX.write(GOLDEN[i][1](), WOPTS); };

if(require.main === module) GOLDEN.forEach(function(g, i) {
	fs.writeFileSync(path.join(__dirname, g[0]), exports.build(i));
	console.log("wrote golden/" + g[0]);
});
