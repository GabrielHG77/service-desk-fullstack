// Testes da consolidação (ui/core.js), sem tela: node e2e/core.test.js
"use strict";
const assert = require("assert");
const path = require("path");
const CBA = require(path.join(__dirname, "..", "ui", "core.js"));

const s = CBA.defaultSettings();
let failed = 0, passed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log("ok   " + name); }
  catch (err) { failed++; console.log("FAIL " + name + "\n     " + String(err.message).split("\n").join("\n     ")); }
}
const show = (res, cols) => res.rows.map((r) => cols.map((c) => CBA.displayValue(r, c, ",")).join(" | "));

// Uma aba Data como a do SAP, em linhas de [Sales Doc., Item, Material, Internal char no., Characteristic Value, Val from].
function sap(rows, head = ["Sales Doc.", "Item", "Material", "Internal char no.", "Characteristic Value", "Val from"]) {
  return CBA.tableFromAoa([head, ...rows]);
}

test("exportação sem Created On, SOrg. e Order Quantity: os valores vêm das características", () => {
  const t = sap([
    [700, 10, "MCP2", "CC_VBAK_ERDAT", null, "2,0260814000000000E+07"],
    [700, 10, "MCP2", "CC_VBAK_VKORG", "BR10", null],
    [700, 10, "MCP2", "CC_VBAP_KWMENG", null, 34],
    [700, 10, "MCP2", "AT_MCP2_MOD_LEN_M", null, 1000],
    [700, 20, "MCP2", "RD_VBAP_KWMENG", null, 11],
    [700, 20, "MCP2", "AT_MCP2_PIT_M", null, 1.5],
    [800, 10, "MCP2", "CC_VBAK_AUDAT", "20260810", null],
    [800, 10, "MCP2", "RD_MOD_REF_VBAK_VKORG", "BR10", null],
    [800, 10, "MCP2", "RD_MOD_NREF_VBAP_KWMENG", null, 2],
    [800, 20, "MCP2", "AT_MCP2_PIT_M", null, 1.1],
    [900, 10, "MCP2", "CC_VBAP_ERDAT", "20260901", null],
    [900, 20, "MCP2", "RD_MOD_REF_VBAP_ERDAT", "20260828", null],
    [900, 20, "MCP2", "CC_VBAP_KWMENG", null, 3],
    [950, 10, "MCP2", "AT_MCP2_PIT_M", null, 2]
  ]);
  const p = CBA.processSheet(t, "EXPORT.xlsx", false, s);
  const res = CBA.combine([p], s);
  assert.deepStrictEqual(show(res, ["Sales Doc.", "Item", "Created On", "SOrg.", "Order Quantity"]), [
    "700 | 10 | 14/08/2026 | BR10 | 34",
    "700 | 20 | 14/08/2026 | BR10 | 11",
    "800 | 10 | 10/08/2026 | BR10 | 2",
    "800 | 20 | 10/08/2026 | BR10 | ",
    "900 | 10 | 28/08/2026 | BR10 | ",
    "900 | 20 | 28/08/2026 | BR10 | 3",
    "950 | 10 |  | BR10 | "
  ]);
  const info = p.msgs.find((m) => m.text.startsWith("O arquivo não tem as colunas Created On, SOrg., Order Quantity"));
  assert.ok(info, JSON.stringify(p.msgs));
  assert.ok(info.text.endsWith("1 sem Created On, 3 sem Order Quantity."), info.text);
});

test("todas as colunas lidas entram, na ordem dos Ajustes, menos as desmarcadas (Sales Doc. e Item sempre)", () => {
  assert.deepStrictEqual(CBA.cleanColumns(["Item", " Item ", "", "AT_X"]), ["Item", "AT_X"]);
  const head = ["Sales Doc.", "Item", "Order Quantity", "Internal char no.", "Val from"];
  const p = CBA.processSheet(CBA.tableFromAoa([head, [1, 10, 2, "AT_MCP2_MOD_LEN_M", 780], [1, 10, 2, "AT_OUTRA", 5]]), "a.xlsx", false, s);
  const res = CBA.combine([p], { ...s, columns: ["Sales Doc.", "Item", "AT_OUTRA"], hidden: ["SOrg.", "Material"] }, "sap");
  assert.deepStrictEqual(res.cols, ["Sales Doc.", "Item", "AT_OUTRA", "Created On", "Arquivo Origem", "Order Quantity", "AT_MCP2_MOD_LEN_M"]);
  assert.deepStrictEqual(CBA.combine([p], { ...s, columns: [], hidden: ["Item", "at_outra"] }, "sap").cols,
    ["Sales Doc.", "Item", "Created On", "Arquivo Origem", "SOrg.", "Material", "Order Quantity", "AT_MCP2_MOD_LEN_M"]);
  assert.deepStrictEqual(res.present, ["Sales Doc.", "Item", "Created On", "Arquivo Origem", "SOrg.", "Material", "Order Quantity", "AT_MCP2_MOD_LEN_M", "AT_OUTRA"]);
});

test("o mesmo item em dois arquivos do SAP fica numa linha só, sem perder valor", () => {
  const head = ["Sales Doc.", "Item", "Created On", "SOrg.", "Material", "Order Quantity", "Internal char no.", "Characteristic Value", "Val from"];
  const jun = CBA.processSheet(CBA.tableFromAoa([head, [5, 10, 46200, "BR10", "M", 1, "AT_MCP2_PIT_M", null, 60]]), "jun.xlsx", false, s);
  const jul = CBA.processSheet(CBA.tableFromAoa([head,
    [5, 10, 46230, "BR10", "M", 1, "AT_MCP2_PIT_M", null, 72],
    [5, 10, 46230, "BR10", "M", 1, "AT_MCP2_BLT_TYP", "PolyV", null]]), "jul.xlsx", false, s);
  const res = CBA.combine([jun, jul], s);
  assert.deepStrictEqual(show(res, ["Sales Doc.", "Item", "Created On", "Arquivo Origem", "AT_MCP2_PIT_M", "AT_MCP2_BLT_TYP"]),
    ["5 | 10 | 27/06/2026 | jun.xlsx | 60 | PolyV"]);
  assert.ok(res.notes[0].startsWith("1 linha era de um item que já veio"), res.notes[0]);
});

// Uma lista BoQ como o programa manda a aba (grid.go): linha 1 em diante.
function boq(top, items) {
  const rows = [
    [null, null, null, null, null, "Updated", 46261],
    ["Offer-Number /\nOpportunity ID", null, "Opportunity ID Revision", null, "Ordernumber:", top.order ?? null, "Customer:", null, null, null, "Incoterm: ↓", "Order Date:", top.date ?? null],
    ["Layout-Drawing-Number:", null, null, null, null, null, null, null, null, null, null, "Delivery Date:", null, null, "SU Order No: \nführende SAP-Nr.:", top.su ?? null],
    [],
    ["Layout Position Number", "SAP POS Number", "SAP Material \nNumber", "Qty of Modules", "Module Length (ML)", "Pitch (P)", "Between Frames (BF)",
      "Belt Type", "Function Angle", "Motor Power (Main Drive)", "Motor Voltage (Main Drive)", "Gear Ratio (Main Drive)", "Motor Power (Motor Type 2)",
      "Control Card\nAbbreviation", "Electrical Interfaces", "Sensor Supplier", "Pitch (P) of the Master Conveyor"],
    [null, null, null, null, " [mm]", " [mm]", " [mm]", null, " [°]", " [kW]", "[V]", null, "[kW]"],
    ...items
  ];
  return { sheet: "BoQ", date1904: false, rows };
}
const conveyor = (pos, mat, qty, len) => ["CC-" + pos, pos, mat, qty, len, 60, 420, "PolyV", 15.2, 0.035, 24, 42, null, "MC", "AI", "Sick", 999];

const LIST_COLS = ["Layout Position Number", "SAP POS Number", "SAP Material Number", "Qty of Modules", "Module Length (ML)", "Pitch (P)",
  "Between Frames (BF)", "Belt Type", "Function Angle", "Motor Power (Main Drive)", "Motor Voltage (Main Drive)", "Gear Ratio (Main Drive)",
  "Motor Power (Motor Type 2)", "Control Card Abbreviation", "Electrical Interfaces", "Sensor Supplier", "Pitch (P) of the Master Conveyor"];

test("lista BoQ: todas as colunas com o nome da lista, sem virar código do SAP", () => {
  const p = CBA.processBoq(boq({ date: "7/2/2026", su: "0004711" }, [conveyor(10, "AT-RM8310-E2", 2, 780), [], [null, null, "nota"], ["SUP", 20, 1111807, 12]]),
    "Obra_Sales_BoQ_List_R15_REV03.xlsm", s);
  const res = CBA.combine([p], s, "boq");
  assert.deepStrictEqual(res.cols, ["Sales Doc.", "Item", "Created On", "Arquivo Origem", ...LIST_COLS]);
  assert.deepStrictEqual(show(res, ["Sales Doc.", "Item", "Created On", "SAP Material Number", "Qty of Modules", "Motor Power (Main Drive)", "Control Card Abbreviation"]), [
    "4711 | 10 | 07/02/2026 | AT-RM8310-E2 | 2 | 0,035 | MC",
    "4711 | 20 | 07/02/2026 | 1111807 | 12 |  | "
  ]);
  assert.deepStrictEqual(p.msgs, []);
  assert.ok(!res.cols.some((c) => /^(AT|CC)_/.test(c) || c === "Length"), res.cols.join());
});

test("lista BoQ: os nomes das colunas são a primeira linha com SAP POS Number, em qualquer linha", () => {
  const moved = boq({ date: 46240 }, [conveyor(10, "X", 1, 780)]);
  moved.rows.splice(4, 0, [], []); // os nomes descem para a linha 7
  const q = CBA.processBoq(moved, "Obra_Sales_BoQ_List_R15_REV01.xlsm", s);
  assert.deepStrictEqual(q.chars, LIST_COLS);
  assert.deepStrictEqual(q.msgs.map((m) => m.level), ["info"], "só a nota do Sales Doc. em branco");
  assert.strictEqual(q.rows.length, 1);
});

test("lista BoQ sem Order Date nem número do pedido: Created On da Updated, com aviso, e a chave pela lista", () => {
  const p = CBA.processBoq(boq({}, [conveyor(10, "X", 1, 780)]), "261112_172018C.Santos_Sales_BoQ_List_R15_REV03.xlsm", s);
  assert.strictEqual(CBA.serialToText(p.rows[0]["Created On"]), "27/08/2026");
  assert.strictEqual(p.rows[0]["Sales Doc."], null);
  assert.deepStrictEqual(p.msgs.map((m) => m.level), ["warn", "info"]);
  assert.strictEqual(CBA.rowKey(p.rows[0]), "boq:261112_172018c.santos_sales_boq_list|10");
  assert.throws(() => CBA.processBoq({ sheet: "BoQ", rows: [["outra coisa"]] }, "x.xlsm", s), /não tem a coluna "SAP POS Number" nas primeiras linhas/);
});

test("duas revisões da mesma lista: vale a mais nova, e a mais velha só completa", () => {
  const rev1 = CBA.processBoq(boq({ date: 46240 }, [conveyor(10, "X", 1, 780), conveyor(20, "Y", 1, 660)]), "Obra_Sales_BoQ_List_R15_REV01.xlsm", s);
  const rev2 = CBA.processBoq(boq({ date: 46240 }, [conveyor(10, "X", 1, 900)]), "Obra_Sales_BoQ_List_R16_REV02.xlsm", s);
  const res = CBA.combine([rev2, rev1], s);
  assert.deepStrictEqual(show(res, ["Item", "Arquivo Origem", "Module Length (ML)"]), [
    "10 | Obra_Sales_BoQ_List_R16_REV02.xlsm | 900",
    "20 | Obra_Sales_BoQ_List_R15_REV01.xlsm | 660"
  ]);
  assert.strictEqual(res.notes.length, 1);
  assert.ok(res.notes[0].startsWith("A lista Obra_Sales_BoQ_List_R16_REV02.xlsm está em 2 revisões"), res.notes[0]);
});

test("cada aba com a sua lista de colunas: nas listas BoQ qualquer coluna da lista, e o SAP não muda com elas", () => {
  const grid = boq({ date: 46240 }, [conveyor(10, "X", 1, 780)]);
  grid.rows[4] = [...grid.rows[4], "System Type", "Conveyor Speed (v)", "NA", "NA", "Item"];
  grid.rows[6] = [...grid.rows[6], "R24V", 0.45, "a", "b", "i"];
  const p = CBA.processBoq(grid, "Obra_Sales_BoQ_List_R15_REV01.xlsm", s);
  assert.ok(p.chars.includes("NA") && p.chars.includes("NA (2)") && p.chars.includes("Item (lista)"), p.chars.join());
  const set = { ...s, columns: ["Sales Doc.", "Item", "AT_MCP2_PIT_M"], hidden: ["AT_OUTRA"],
    boqColumns: ["Item", "System Type", "Module Length (ML)"], boqHidden: ["Pitch (P)"] };
  const res = CBA.combine([p], set, "boq");
  assert.deepStrictEqual(res.cols.slice(0, 4), ["Item", "System Type", "Module Length (ML)", "Sales Doc."]);
  assert.ok(!res.cols.includes("Pitch (P)") && res.cols.includes("Conveyor Speed (v)") && res.cols.includes("Pitch (P) of the Master Conveyor"), res.cols.join());
  assert.deepStrictEqual(show(res, ["Item", "System Type", "Module Length (ML)", "Conveyor Speed (v)", "NA", "NA (2)", "Item (lista)"]), ["10 | R24V | 780 | 0,45 | a | b | i"]);
  const head = ["Sales Doc.", "Item", "Internal char no.", "Val from"];
  const sapPart = CBA.processSheet(CBA.tableFromAoa([head, [1, 10, "AT_MCP2_PIT_M", 60], [1, 10, "AT_OUTRA", 1]]), "a.xlsx", false, set);
  const sapCols = CBA.combine([sapPart], set, "sap").cols;
  assert.ok(sapCols.includes("AT_MCP2_PIT_M") && !sapCols.includes("AT_OUTRA") && !sapCols.includes("System Type") && !sapCols.includes("Pitch (P)"), sapCols.join());
});

test("lista BoQ: posição repetida vira uma linha, com Qty of Modules e Module Length (ML) somadas; Order Date de outra aba", () => {
  const grid = boq({ order: "21382726" }, [conveyor(120, "AT-RM8811-E3", 13, 484), conveyor(120, "AT-RM8811-E3", 0, null), conveyor(130, "X", 1, 500), conveyor(130, "X", 2, 500)]);
  grid.reason = "agrupada";
  grid.sheet = "BoQ_Grouped_02072026 145339";
  grid.tops = [{ sheet: "BoQ", rows: [[], [null, "Order Date:", 46205]] }];
  const p = CBA.processBoq(grid, "Maxcam_Sales_BoQ_List_R15_REV03.xlsm", s);
  assert.deepStrictEqual(p.rows.map((r) => [r["Sales Doc."], r.Item, r.c.get("Qty of Modules"), r.c.get("Module Length (ML)"), r.c.get("Pitch (P)"), CBA.serialToText(r["Created On"])]),
    [[21382726, 120, 13, 484, 60, "02/07/2026"], [21382726, 130, 3, 1000, 60, "02/07/2026"]]);
  const texts = p.msgs.map((m) => m.text).join(" / ");
  assert.ok(texts.includes('Lida a aba "BoQ_Grouped_02072026 145339": a BoQ_Grouped.') && texts.includes('A Order Date (02/07/2026) veio da aba "BoQ".') &&
    texts.includes("2 linhas repetem um SAP POS Number"), texts);
});

test("a chave de um item é a mesma do planilha.go (boq_test.go, TestChaveDaListaBoQ)", () => {
  const rev3 = "261112_172018C.Santos_Sales_BoQ_List_R15_REV03.xlsm";
  const key = (doc, item, origin) => CBA.rowKey({ "Sales Doc.": doc, Item: item, "Arquivo Origem": origin });
  assert.strictEqual(key(null, 10, rev3), "boq:261112_172018c.santos_sales_boq_list|10");
  assert.strictEqual(key("", "010", "Y:\\Listas\\261112_172018C.Santos_Sales_BoQ_List_R16 Rev04.xlsm"), "boq:261112_172018c.santos_sales_boq_list|10");
  assert.strictEqual(key("0005940235", 10, rev3), "5940235|10");
  assert.strictEqual(key(null, 10, ""), "|10");
  assert.strictEqual(key(null, null, rev3), "");
  assert.strictEqual(CBA.boqRev("x_REV04.xlsm"), 4);
  assert.strictEqual(CBA.boqRev("x_R15.xlsm"), 0);
});

// ---------- o painel do Power BI (ui/dash.js) ----------
const DASH = require(path.join(__dirname, "..", "ui", "dash.js"));
const vis = (id) => DASH.VISUALS.find((v) => v.id === id);
const dashTable = {
  cols: ["Order Quantity", "AT_MCP2_PIT_M", "AT_MCP2_FKT_ANG", "CC_VBAP_KWMENG", "AT_MCP2_MOD_LEN_M", "AT_MCP2_CTR_CRD_TYP", "AT_MCP2_RD_VOT"],
  rows: [[2, "60", "15,2", 2, "780", "MC2", 24], [3, "90", 45, 3, "1.110", "XX", "24"], [1, "120", null, 1, null, "NA", null], [4, null, "2,5", 4, "500", "DC", 12], [null, "60", 30, null, "780", "MC2", 24]]
};

test("painel: tipos da consulta do Power BI (Int64 arredonda para o par), filtros e soma de Order Quantity", () => {
  assert.deepStrictEqual(DASH.aggregate(dashTable, vis("pitch")).map((d) => [d.cat, d.value]), [["90", 3], ["60", 2]]);
  assert.deepStrictEqual(DASH.aggregate(dashTable, vis("curve")).map((d) => [d.cat, d.value]), [[2, 4], [45, 3], [15, 2]]);
  assert.deepStrictEqual(DASH.aggregate(dashTable, vis("drum-moto")).map((d) => [d.cat, d.value]), [[null, 4]]);
  assert.deepStrictEqual(DASH.aggregate(dashTable, vis("cards")).map((d) => [d.cat, d.value]), [["DC", 4], ["MC2", 2], ["NA", 1]]);
  assert.deepStrictEqual(DASH.aggregate(dashTable, vis("voltage")).map((d) => [d.cat, d.value]), [[24, 5]]);
});

test("painel: Total Length é a coluna lenght do Power BI (MOD_LEN × KWMENG ÷ 1000) e compare acha o que muda", () => {
  const [len] = DASH.aggregate(dashTable, vis("length"));
  assert.strictEqual(Math.round(len.value * 100) / 100, 6.89);
  const after = { cols: dashTable.cols, rows: [...dashTable.rows, [5, "60", 30, 5, "1000", "MC2", 24]] };
  const changed = DASH.compare(dashTable, after).filter((c) => c.changes.length).map((c) => c.id);
  assert.deepStrictEqual(changed, ["pitch", "cards", "curve", "voltage", "length"]);
  assert.deepStrictEqual(DASH.totals(after), { rows: 6, qty: 15, length: len.value + 5 });
  assert.strictEqual(DASH.VISUALS.length, 14);
  assert.strictEqual(DASH.VISUALS.reduce((s, v) => s + v.span * (v.rows || 1), 0), 60 * 4, "a grade fecha 4 linhas de 60 colunas");
  assert.strictEqual(DASH.theme(1, 0.6), "#999999");
  assert.strictEqual(DASH.theme(0, -0.5), "#808080");
});

test("painel: outra coluna e outro tipo no visual, como no painel Visualizações do Power BI", () => {
  const t = {
    cols: ["Order Quantity", "AT_MCP2_PIT_M", "Created On", "Arquivo Origem", "SOrg.", "CC_VBAP_MATNR"],
    rows: [[2, "60", 46200, "jun.xlsx", "BR10", "A"], [3, "90", "05/07/2026", "jul.xlsx", "BR10", "B"], [1, null, 46201, "jun.xlsx", "BR20", "C"],
      [4, "120", null, "jul.xlsx", "BR10", "A"]]
  };
  const pitch = vis("pitch");
  // a coluna do próprio visual, com o filtro do .pbix (sem 120 e sem em branco)
  assert.deepStrictEqual(DASH.aggregate(t, pitch).map((d) => [d.cat, d.value]), [["90", 3], ["60", 2]]);
  // outra coluna: sem o filtro do visual; (Em branco) só quando pedido
  assert.deepStrictEqual(DASH.aggregate(t, pitch, { col: "SOrg." }).map((d) => [d.cat, d.value]), [["BR10", 9], ["BR20", 1]]);
  assert.deepStrictEqual(DASH.aggregate(t, pitch, { col: "AT_MCP2_PIT_M" }).map((d) => d.cat), ["90", "60"], "a própria coluna volta ao filtro do .pbix");
  assert.deepStrictEqual(DASH.aggregate(t, vis("bf"), { col: "AT_MCP2_PIT_M", blank: true }).map((d) => [d.cat, d.value]), [["120", 4], ["90", 3], ["60", 2], [null, 1]]);
  // Created On por mês, em ordem de data (número do Excel ou texto dd/mm/aaaa)
  assert.deepStrictEqual(DASH.aggregate(t, pitch, { col: "Created On" }).map((d) => [d.cat, d.value]), [["jun/2026", 3], ["jul/2026", 3]]);
  // muitos valores: os 15 maiores e Outros
  const many = { cols: ["Order Quantity", "Material"], rows: Array.from({ length: 20 }, (_, i) => [20 - i, "M" + i]) };
  const agg = DASH.aggregate(many, pitch, { col: "Material" });
  assert.strictEqual(agg.length, 16);
  assert.deepStrictEqual([agg[15].cat, agg[15].value], ["Outros (5)", 15]);
  // tipo e título
  const v = DASH.visual(t, pitch, { col: "SOrg.", type: "bars" }, 300, 150);
  assert.strictEqual(v.title, "SOrg.");
  assert.strictEqual(v.type, "bars");
  assert.ok(v.changed && v.svg.includes(">BR10<") && v.svg.includes('viewBox="0 0 300.0 150.0"'), v.svg);
  assert.ok(!DASH.visual(t, pitch).changed);
  assert.strictEqual(DASH.effective(vis("length"), { col: "SOrg.", type: "pie" }).type, "bar", "Total Length é uma medida: não muda");
  assert.strictEqual(DASH.filterText(pitch), "AT_MCP2_PIT_M não é 120 nem (Em branco)");
  assert.strictEqual(DASH.filterText(vis("cards")), "AT_MCP2_CTR_CRD_TYP é DC, MC2 ou NA");
  for (const [type] of DASH.TYPES) assert.ok(DASH.visual(t, vis("cards"), { col: "Arquivo Origem", type }).svg.includes("jul.xlsx"), type);
});

test("painel: o Total Length soma a coluna escolhida (÷ 1000 se pedir); nas listas BoQ, de começo, a Module Length (ML) ÷ 1000", () => {
  const t = { cols: ["Arquivo Origem", "Order Quantity", "AT_MCP2_MOD_LEN_M", "CC_VBAP_KWMENG", "Outra"],
    rows: [["BR10 01.01.2026-31.01.2026.xlsx", 2, "1000", 2, 7.5], ["BR10 02.xlsx", 1, "780", 1, "0,5"]] };
  const length = (table, pick) => Math.round(DASH.totals(table, { length: pick }).length * 1000) / 1000;
  const sapT = DASH.ofKind(t, "sap");
  assert.strictEqual(length(sapT), 2.78, "SAP: MOD_LEN × KWMENG ÷ 1000");
  assert.strictEqual(length(sapT, { col: "Outra" }), 8, "a coluna escolhida, somada");
  assert.strictEqual(length(sapT, { col: "Outra", div1000: true }), 0.008);
  const b = DASH.ofKind({ cols: ["Arquivo Origem", "Qty of Modules", "Module Length (ML) [mm]", "Pitch (P)", "SAP Material Number", "Motor Voltage (Main Drive)", "Sensor Supplier"],
    rows: [["Obra_Sales_BoQ_List_R15_REV03.xlsm", 2, 16000, "60", "AT-RM8310-E2", 24, "Sick"], ["Obra_Sales_BoQ_List_R15_REV03.xlsm", 3, 308, "90", "X", 400, "P+F"]] }, "boq");
  assert.strictEqual(length(b), 16.308, "BoQ: Module Length (ML) ÷ 1000");
  assert.strictEqual(length(b, { col: "Qty of Modules", div1000: false }), 5);
  assert.deepStrictEqual(DASH.kpis(b), { modules: 2, voltage: 2, sensors: 5, length: 16.308 });
  // os visuais da BoQ são os do .pbix novo (tabela Consolidado): Pitch (P) como Int64, somando Qty of Modules
  const bvis = (id) => DASH.VISUALS_BOQ.find((v) => v.id === id);
  assert.deepStrictEqual(DASH.aggregate(b, bvis("pitch")).map((d) => [d.cat, d.value]), [[90, 3], [60, 2]]);
  assert.strictEqual(DASH.effective(bvis("pitch"), null, b).col, "Pitch (P)");
  assert.ok(!DASH.effective(bvis("pitch"), null, b).changed);
  assert.deepStrictEqual(DASH.fieldsOf(b).map((f) => f[0]), b.cols);
  assert.ok(b.cols.includes("Len"), "a coluna calculada Len do .pbix");
  assert.strictEqual(DASH.visual(b, bvis("pitch")).title, "Pitch");
  assert.deepStrictEqual(DASH.aggregate(b, bvis("pitch"), { col: "Sensor Supplier" }).map((d) => d.cat), ["P+F", "Sick"]);
});

test("painel das listas BoQ: os 13 visuais do .pbix novo, com VOL, Len, os filtros e os tipos da tabela Consolidado", () => {
  const bvis = (id) => DASH.VISUALS_BOQ.find((v) => v.id === id);
  const cols = ["Arquivo Origem", "Qty of Modules", "Between Frames (BF)", "Control Card", "Type of Drivestation", "Function Angle",
    "Motor Power (Main Drive)", "Gear Ratio (Main Drive)", "Motor Voltage (Main Drive)", "SAP Material Number", "Electrical Interfaces",
    "Sensor Supplier", "Belt Type", "Module Length (ML)"];
  const f = "X_Sales_BoQ_List_R15.xlsm";
  const t = DASH.ofKind({ cols, rows: [
    [f, 2, 420, "MultiControl2", "CD_GM", 30, 0.035, 18, 24, "AT-RM8310-E2", "AI", "Sick", "Smooth", 1000],
    [f, 3, 620, "None", "CD_GM", 15.2, 0.05, 42, "400", "AT-RM8340-E1", "BI", "P+F", "PolyV", 500],
    [f, 1, null, "DriveControl", "OUTRO", null, null, 13, 230, "1111807", "NA", "Other", "Longitudinal groove", null]
  ] }, "boq");
  assert.strictEqual(DASH.VISUALS_BOQ.length, 13);
  assert.strictEqual(DASH.VISUALS_BOQ.reduce((s, v) => s + v.span * (v.rows || 1), 0), 60 * 4, "a grade fecha 4 linhas de 60 colunas");
  const agg = (id) => DASH.aggregate(t, bvis(id)).map((d) => [d.cat, d.value]);
  assert.deepStrictEqual(agg("bf"), [[620, 3], [420, 2]], "sem (Em branco)");
  assert.deepStrictEqual(agg("cards"), [["DriveControl", 1], ["MultiControl2", 2]].sort((a, b) => b[1] - a[1]), "sem None");
  assert.deepStrictEqual(agg("drive"), [["CD_GM", 5]]);
  assert.deepStrictEqual(agg("curve"), [[15.2, 3], [30, 2]], "Function Angle é número (15,2 fica 15,2)");
  assert.deepStrictEqual(agg("gear-ratio"), [[42, 3], [18, 2]], "só com Motor Power (Main Drive) preenchido");
  assert.deepStrictEqual(agg("power-rd"), [[50, 3], [35, 2]], "VOL = Motor Power × 1000");
  assert.deepStrictEqual(agg("voltage"), [["400", 3], ["24", 2]], "24 e 400, em texto");
  assert.deepStrictEqual(agg("materiais"), [["AT-RM8340-E1", 3], ["AT-RM8310-E2", 2]]);
  assert.deepStrictEqual(agg("interface"), [["BI", 3], ["AI", 2]]);
  assert.deepStrictEqual(agg("sensor"), [["P+F", 3], ["Sick", 2]]);
  assert.deepStrictEqual(agg("correia"), [["Smooth", 2], ["Longitudinal groove", 1]]);
  assert.strictEqual(DASH.totals(t).length, 1.5, "Length = soma de Module Length (ML) ÷ 1000");
  assert.deepStrictEqual(DASH.kpis(t), { modules: 5, voltage: 2, sensors: 5, length: 1.5 });
  assert.ok(DASH.visual(t, bvis("power-rd")).svg.includes("#FFDD00"), "35 em amarelo");
});

test("painel: sem Order Quantity na planilha, soma a outra quantidade ou conta as linhas; Eixo com as colunas dos Ajustes", () => {
  const t = DASH.ofKind({ cols: ["Arquivo Origem", "AT_MCP2_PIT_M", "Obs"], rows: [["a.xlsx", "60", "x"], ["a.xlsx", "60", null], ["b.xlsx", "90", "y"]] }, "sap");
  assert.strictEqual(DASH.qtyColOf(t), null);
  assert.deepStrictEqual(DASH.aggregate(t, vis("pitch")).map((d) => [d.cat, d.value]), [["60", 2], ["90", 1]], "cada linha conta 1");
  const k = DASH.ofKind({ cols: ["CC_VBAP_KWMENG", "AT_MCP2_PIT_M"], rows: [[3, "60"], [2, "90"]] }, "sap");
  assert.strictEqual(DASH.qtyColOf(k), "CC_VBAP_KWMENG");
  assert.deepStrictEqual(DASH.aggregate(k, vis("pitch")).map((d) => [d.cat, d.value]), [["60", 3], ["90", 2]]);
  // as colunas dos Ajustes (marcadas e adicionadas) vêm primeiro no Eixo, mesmo as que a planilha ainda não tem
  t.fieldCols = ["Obs", "Coluna nova", "AT_MCP2_PIT_M"];
  assert.deepStrictEqual(DASH.fieldsOf(t).map((f) => f[0]), ["Obs", "Coluna nova", "AT_MCP2_PIT_M", "Arquivo Origem"]);
  assert.strictEqual(DASH.fieldsOf(t)[2][1], "Pitch");
  assert.strictEqual(DASH.effective(vis("pitch"), { col: "Obs" }, t).col, "Obs");
  assert.deepStrictEqual(DASH.aggregate(t, vis("pitch"), { col: "Obs" }).map((d) => [d.cat, d.value]), [["x", 1], ["y", 1]]);
});

test("painel: só os arquivos marcados na aba, e só amarelo, preto e cinza", () => {
  const t = { cols: ["Arquivo Origem", "Order Quantity", "AT_MCP2_PIT_M"],
    rows: [["a.xlsx", 1, "60"], ["b.xlsx", 2, "90"], ["A.XLSX", 3, "72"], ["c.xlsx", 4, "45"]] };
  assert.deepStrictEqual(DASH.ofFiles(t, ["a.xlsx", "b.xlsx"]).rows.map((r) => r[1]), [1, 2, 3]);
  assert.strictEqual(DASH.ofFiles(t, null), t);
  const svg = DASH.VISUALS.map((v) => DASH.visual(t, v, { col: "AT_MCP2_PIT_M", blank: true }).svg).join("");
  const colors = new Set((svg.match(/fill="#[0-9A-Fa-f]{6}"/g) || []).map((f) => f.slice(6, 13).toUpperCase()));
  for (const c of colors) assert.ok(c === "#FFDD00" || c === "#FFFFFF" || /^#([0-9A-F]{2})\1\1$/.test(c), "cor fora do amarelo/cinza: " + c);
});

test("painel: filtros de período, arquivo e SOrg., e o intervalo de datas", () => {
  const t = { cols: ["Order Quantity", "Created On", "Arquivo Origem", "SOrg."],
    rows: [[2, 46200, "jun.xlsx", "BR10"], [3, "05/07/2026", "jul.xlsx", "BR10"], [1, 46201, "jun.xlsx", "BR20"]] };
  assert.deepStrictEqual(DASH.valuesOf(t, "Created On"), ["2026-06", "2026-07"]);
  assert.deepStrictEqual(DASH.valuesOf(t, "SOrg."), ["BR10", "BR20"]);
  assert.strictEqual(DASH.filterTable(t, { month: "2026-06" }).rows.length, 2);
  assert.strictEqual(DASH.filterTable(t, { month: "2026-06", sorg: "BR10" }).rows.length, 1);
  assert.strictEqual(DASH.filterTable(t, { file: "jul.xlsx" }).rows.length, 1);
  assert.deepStrictEqual(DASH.dateRange(t), ["27/06/2026", "05/07/2026"]);
  assert.strictEqual(DASH.monthLabel("2026-07"), "jul/2026");
});

console.log(`\n${passed} ok, ${failed} com falha`);
process.exit(failed ? 1 : 0);
