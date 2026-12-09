// O painel do Power BI "KPI GHG - 2026" (DASHBOARD - TECHNICAL FIGURES MCP 2026), refeito para o Conferir sem gravar
// e para o Painel. Tirado do próprio .pbix: cada visual com o mesmo campo, filtro, cor e rótulo; e os tipos que a
// consulta do Power BI dá a cada coluna da tabela List1 (o passo "Tipo Alterado").
// Os filtros e as segmentações que apontam para tabelas que não existem mais no modelo (CBA, Sales Orders) não
// filtram nada no Power BI e ficam de fora; as segmentações ficam escondidas atrás dos gráficos, então não entram.
// Como no painel Visualizações do Power BI, cada visual pode mostrar outra coluna da List1 e outro tipo de gráfico
// (pick: { col, type, blank }).
// Sem tela: aggregate, compare, filterTable e visual rodam no Node (testes); visual devolve SVG.
(function (root) {
"use strict";

const YELLOW = "#FFDD00";
// theme(id, pct) do Power BI: 0 branco, 1 preto, 2 em diante as cores do tema CY26SU05; pct > 0 clareia, < 0 escurece.
const THEME = ["#FFFFFF", "#000000", "#118DFF", "#12239E", "#E66C37", "#6B007B", "#E044A7", "#744EC2", "#D9B300", "#D64550"];
function theme(id, pct = 0) {
  const hex = THEME[id];
  const c = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const out = c.map((v) => Math.round(pct >= 0 ? v + (255 - v) * pct : v * (1 + pct)));
  return "#" + out.map((v) => v.toString(16).padStart(2, "0")).join("").toUpperCase();
}
const BLACK = theme(1);

// Os tipos do "Tipo Alterado" da consulta: Int64 vira número inteiro; o resto fica texto no modelo ("type any" também).
const INT_COLS = new Set(["Sales Doc.", "Item", "Order Quantity", "AT_MCP2_RD_POW_M", "AT_MCP2_FKT_ANG", "AT_MCP2_GEA_01_RAT",
  "AT_MCP2_BTF_LEN_M", "AT_MCP2_RD_VOT", "CC_VBAP_KWMENG"]);

const N = (v) => ({ n: v });   // valor de filtro/cor numérico (420L no .pbix)
const S = (v) => ({ s: v });   // texto ('90')
const NULL = { null: true };
const MATERIALS = ["AT-BC4727-01", "AT-BM8350-E1", "AT-BM8411-E1", "AT-BM8465", "AT-E1-BC-BLT-01", "AT-RM8110-E1", "AT-RM8111-E1",
  "AT-RM8310-E2", "AT-RM8320-E2", "AT-RM8330-E2", "AT-RM8330-E3", "AT-RM8340-E1", "AT-RM8711-E3", "AT-RM8731-E3", "AT-RM8731-E4",
  "AT-RM8811-E3", "AT-RM8830-E1", "AT-RM8841-E2"];

// Os visuais, na ordem da página. w × h é o tamanho no .pbix (com a faixa do título); span e rows, o lugar na grade de
// 60 colunas da tela, proporcional à largura na página.
const VISUALS = [
  { id: "bf", type: "pie", title: "BF", col: "AT_MCP2_BTF_LEN_M", w: 300, h: 178, span: 14, pct: 0, exclude: [NULL],
    colors: [[N(420), YELLOW], [N(620), theme(1)], [N(1020), theme(1, .2)], [N(540), theme(1, .4)], [N(720), theme(1, .6)], [N(840), theme(0, -.5)], [N(1220), theme(0, -.1)]] },
  { id: "pitch", type: "donut", title: "Pitch", col: "AT_MCP2_PIT_M", w: 315, h: 178, span: 14, pct: 1, exclude: [S("120"), NULL],
    colors: [[S("90"), YELLOW], [S("60"), theme(1)]] },
  { id: "cards", type: "pie", title: "Control Cards", col: "AT_MCP2_CTR_CRD_TYP", w: 297, h: 178, span: 12, pct: 1, include: [S("DC"), S("MC2"), S("NA")],
    colors: [[S("MC2"), YELLOW], [S("NA"), theme(1)], [S("DC"), theme(0, -.5)]] },
  { id: "gear-moto", type: "pie", title: "Power Gear Moto", col: "AT_MCP2_MOT_POW_M", w: 293, h: 177, span: 12, pct: 1, include: [S("1,1"), S("2,2")],
    colors: [[S("1,1"), YELLOW], [S("2,2"), theme(1)]] },
  { id: "drum-moto", type: "pie", title: "Power Drum Moto", col: "AT_MCP2_PIT_M", w: 186, h: 177, span: 8, pct: 1, include: [NULL],
    colors: [[NULL, theme(0)]], labels: false },
  { id: "curve", type: "donut", title: "Curve Angle", col: "AT_MCP2_FKT_ANG", w: 408, h: 183, span: 18, pct: 1, exclude: [NULL],
    colors: [[N(30), YELLOW], [N(60), theme(1)], [N(90), theme(1, .2)], [N(15), theme(1, .4)], [N(45), theme(0, -.1)]] },
  { id: "gear-ratio", type: "donut", title: "Gear Ratio RD", col: "AT_MCP2_GEA_01_RAT", w: 417, h: 183, span: 18, pct: 1, exclude: [NULL],
    colors: [[N(18), YELLOW], [N(13), theme(1)], [N(21), theme(1, .2)], [N(49), theme(1, .4)], [N(78), theme(0, -.5)], [N(42), theme(1, .6)], [N(30), theme(0, -.1)]] },
  { id: "power-rd", type: "donut", title: "Power RD", col: "AT_MCP2_RD_POW_M", w: 265, h: 183, span: 12, pct: 1, include: [N(35), N(50)],
    colors: [[N(35), YELLOW], [N(50), theme(1)]] },
  { id: "voltage", type: "pie", title: "Voltage RD", col: "AT_MCP2_RD_VOT", w: 255, h: 183, span: 12, pct: 0, include: [N(24)],
    colors: [[N(24), YELLOW]] },
  { id: "materiais", type: "column", title: "Module Quantity", col: "CC_VBAP_MATNR", w: 743, h: 269, span: 34, rows: 2, include: MATERIALS.map(S),
    filterNote: "CC_VBAP_MATNR é um dos 18 materiais AT" },
  { id: "interface", type: "treemap", title: "Interface", col: "AT_MCP2_RD_INT_TYP", w: 257, h: 137, span: 13, include: [S("AI"), S("BI"), S("NA")],
    colors: [[S("AI"), YELLOW], [S("NA"), theme(1)], [S("BI"), theme(1, .6)]] },
  { id: "sensor", type: "funnel", title: "Sensor Type", col: "AT_MCP2_SEN_SPLR_01", w: 289, h: 131, span: 13, include: [S("SICK"), S("P+F")] },
  { id: "correia", type: "column", title: "Module Quantity", col: "AT_MCP2_BLT_TYP", w: 258, h: 132, span: 13, include: [S("SMOOTH"), S("LONGITUDINAL GROOVE")] },
  { id: "length", type: "bar", title: "Total Length (meters)", measure: "lenght", w: 288, h: 132, span: 13 }
];

// O painel das listas BoQ: a página do KPI_GHG - 2026.pbix novo, toda feita sobre a tabela Consolidado (a planilha das
// listas BoQ que o app grava). Cada visual soma Qty of Modules, com o campo, o filtro e a cor amarela do .pbix; Power RD
// é a coluna calculada VOL (Motor Power (Main Drive) × 1000) e o Total Length a medida Length (Module Length (ML) ÷ 1000).
// Os filtros que apontam para tabelas que não existem no modelo (Sales Orders, CBA) não filtram nada e ficam de fora.
const MATERIALS_BOQ = ["AT-BM8350-E1", "AT-BM8411-E1", "AT-BM8465", "AT-RM8110-E1", "AT-RM8111-E1", "AT-RM8310-E2", "AT-RM8320-E2",
  "AT-RM8330-E2", "AT-RM8330-E3", "AT-RM8340-E1", "AT-RM8711-E3", "AT-RM8731-E3", "AT-RM8731-E4", "AT-RM8811-E3", "AT-RM8830-E1",
  "AT-RM8841-E2", "AT-BC4727"];
const VISUALS_BOQ = [
  { id: "bf", type: "pie", title: "BF", col: "Between Frames (BF)", w: 300, h: 178, span: 14, pct: 0, exclude: [NULL], colors: [[N(420), YELLOW]] },
  { id: "pitch", type: "donut", title: "Pitch", col: "Pitch (P)", w: 315, h: 178, span: 14, pct: 1, exclude: [NULL], colors: [[N(90), YELLOW]] },
  { id: "cards", type: "pie", title: "Control Cards", col: "Control Card", w: 336, h: 179, span: 15, pct: 1, exclude: [NULL, S("None")],
    colors: [[S("MultiControl2"), YELLOW], [S("MultiControl"), YELLOW], [S("MC2"), YELLOW]] },
  { id: "drive", type: "pie", title: "Power Gear/Drum Moto", col: "Type of Drivestation", w: 376, h: 178, span: 17, pct: 1, include: [S("CD_GM")],
    colors: [[S("CD_GM"), YELLOW]] },
  { id: "curve", type: "donut", title: "Curve Angle", col: "Function Angle", w: 408, h: 183, span: 18, pct: 1, exclude: [NULL], colors: [[N(30), YELLOW]] },
  { id: "gear-ratio", type: "donut", title: "Gear Ratio RD", col: "Gear Ratio (Main Drive)", w: 417, h: 183, span: 18, pct: 1,
    requires: ["Motor Power (Main Drive)"], filterNote: "Motor Power (Main Drive) não é (Em branco)", colors: [[N(5.95), YELLOW], [N(18), YELLOW]] },
  { id: "power-rd", type: "donut", title: "Power RD", col: "VOL", w: 265, h: 183, span: 12, pct: 1, exclude: [NULL], colors: [[N(35), YELLOW]] },
  { id: "voltage", type: "pie", title: "Voltage RD", col: "Motor Voltage (Main Drive)", w: 255, h: 183, span: 12, pct: 0, include: [S("24"), S("400")],
    colors: [[S("24"), YELLOW]] },
  { id: "materiais", type: "column", title: "Module Quantity", col: "SAP Material Number", w: 743, h: 269, span: 34, rows: 2, include: MATERIALS_BOQ.map(S),
    filterNote: "SAP Material Number é um dos 17 materiais AT" },
  { id: "interface", type: "treemap", title: "Interface", col: "Electrical Interfaces", w: 257, h: 137, span: 13, include: [S("AI"), S("BI")], colors: [[S("AI"), YELLOW]] },
  { id: "sensor", type: "funnel", title: "Sensor Type", col: "Sensor Supplier", w: 289, h: 131, span: 13, include: [S("P+F"), S("Sick")] },
  { id: "correia", type: "column", title: "Module Quantity", col: "Belt Type", w: 258, h: 132, span: 13, include: [S("Smooth"), S("Longitudinal groove")] },
  { id: "length", type: "bar", title: "Total Length (meters)", measure: "lenght", w: 288, h: 132, span: 13 }
];
// Os tipos da consulta Consolidado do .pbix ("Tipo Alterado"): Int64 arredonda; type number fica número; o resto, texto.
const BOQ_INT = ["Sales Doc.", "Item", "Between Frames (BF)", "Pitch (P)", "Qty of Modules", "Module Length (ML)"];
const BOQ_NUM = ["Function Angle", "Motor Power (Main Drive)", "Gear Ratio (Main Drive)", "VOL", "Len"];
// Os visuais de cada aba do app: o SAP (List1) ou as listas BoQ (Consolidado).
const visualsOf = (kind) => (kind === "boq" ? VISUALS_BOQ : VISUALS);

// As colunas da List1 que um visual pode mostrar (o "Eixo" do painel Visualizações) e os tipos de gráfico.
const FIELDS = [
  ["CC_VBAP_MATNR", "Material (SAP)"], ["Material", "Material"], ["SOrg.", "SOrg."], ["Created On", "Created On (mês)"],
  ["Arquivo Origem", "Arquivo Origem"], ["AT_MCP2_BTF_LEN_M", "BF"], ["AT_MCP2_PIT_M", "Pitch"], ["AT_MCP2_CTR_CRD_TYP", "Control Cards"],
  ["AT_MCP2_MOT_POW_M", "Power Gear Moto"], ["AT_MCP2_FKT_ANG", "Curve Angle"], ["AT_MCP2_GEA_01_RAT", "Gear Ratio RD"],
  ["AT_MCP2_RD_POW_M", "Power RD"], ["AT_MCP2_RD_VOT", "Voltage RD"], ["AT_MCP2_RD_INT_TYP", "Interface"],
  ["AT_MCP2_SEN_SPLR_01", "Sensor Type"], ["AT_MCP2_BLT_TYP", "Belt Type"], ["CC_VBAP_KWMENG", "Quantidade (KWMENG)"],
  ["AT_MCP2_MOD_LEN_M", "Module Length"]
];
const FIELD_LABEL = Object.fromEntries(FIELDS);

// Nas listas BoQ cada visual mostra, de começo, a coluna da lista equivalente à do SAP, com o nome da lista e sem o
// filtro do .pbix (feito para os valores do SAP). A pessoa pode escolher qualquer outra coluna da lista.
const BOQ_EQUIV = {
  CC_VBAP_MATNR: "SAP Material Number", Material: "SAP Material Number", AT_MCP2_CTR_CRD_TYP: "Control Card Abbreviation",
  AT_MCP2_PIT_M: "Pitch (P)", AT_MCP2_RD_POW_M: "Motor Power (Main Drive)", AT_MCP2_MOT_POW_M: "Motor Power (Motor Type 2)",
  AT_MCP2_FKT_ANG: "Function Angle", AT_MCP2_GEA_01_RAT: "Gear Ratio (Main Drive)", AT_MCP2_BTF_LEN_M: "Between Frames (BF)",
  AT_MCP2_RD_VOT: "Motor Voltage (Main Drive)", AT_MCP2_RD_INT_TYP: "Electrical Interfaces", AT_MCP2_SEN_SPLR_01: "Sensor Supplier",
  AT_MCP2_BLT_TYP: "Belt Type", CC_VBAP_KWMENG: "Qty of Modules", AT_MCP2_MOD_LEN_M: "Module Length (ML)", "Order Quantity": "Qty of Modules"
};
const loose = (v) => String(v ?? "").replace(/\[[^\]]*\]|:/g, " ").replace(/\s+/g, " ").trim().toLowerCase();
// A coluna da tabela com esse nome (sem diferença de maiúsculas; "Pitch" acha "Pitch (P)").
function findCol(cols, name) {
  if (!name || !cols) return null;
  const n = loose(name);
  return cols.find((c) => loose(c) === n) || cols.find((c) => loose(c).startsWith(n + " ") || loose(c).startsWith(n + "(")) || null;
}
const isBoq = (t) => !!t && t.kind === "boq";
// As colunas que um visual pode mostrar: no SAP as da List1 e depois as outras da planilha; nas listas BoQ, todas as
// colunas da planilha das listas, com o nome que têm.
// table.fieldCols, quando a tela manda, são as colunas da aba nos Ajustes (as marcadas e as adicionadas, na ordem de
// lá): vêm primeiro, e depois as outras da planilha.
function fieldsOf(table) {
  const cols = (table && table.cols) || [];
  const first = (table && table.fieldCols) || [];
  const all = [...first, ...cols.filter((c) => !first.includes(c))];
  if (isBoq(table)) return all.map((c) => [c, c]);
  if (!first.length) return FIELDS.concat(cols.filter((c) => !FIELD_LABEL[c] && c !== "Sales Doc." && c !== "Item").map((c) => [c, c]));
  return all.map((c) => [c, FIELD_LABEL[c] || c]);
}
// A coluna que os visuais somam: Order Quantity no SAP, Qty of Modules nas listas BoQ; sem ela na planilha, a outra
// quantidade que houver (CC_VBAP_KWMENG...) e, sem nenhuma, cada linha conta 1.
function qtyColOf(table) {
  const cols = (table && table.cols) || [];
  const order = isBoq(table) ? ["Qty of Modules", "Order Quantity", "CC_VBAP_KWMENG"] : ["Order Quantity", "CC_VBAP_KWMENG", "Qty of Modules"];
  for (const n of order) { const c = findCol(cols, n); if (c) return c; }
  return null;
}
// O Total Length: a soma da coluna escolhida (÷ 1000 se pedir) ou, sem escolha, a conta de cada aba: no SAP
// AT_MCP2_MOD_LEN_M × CC_VBAP_KWMENG ÷ 1000; nas listas BoQ a Module Length (ML) ÷ 1000 (a lista dá em mm).
function lengthOf(table, pick) {
  const p = pick || {};
  const cols = (table && table.cols) || [];
  const col = p.col && cols.includes(p.col) ? p.col : isBoq(table) ? findCol(cols, "Module Length (ML)") : null;
  return { col, div: col ? (typeof p.div1000 === "boolean" ? p.div1000 : isBoq(table)) : true, formula: !col };
}
const TYPES = [["pie", "Pizza"], ["donut", "Rosca"], ["column", "Colunas"], ["bars", "Barras"], ["treemap", "Treemap"], ["funnel", "Funil"]];
const TOP = 15; // outra coluna com muitos valores: os 15 maiores e "Outros"

// ---------- dados ----------

// Número escrito como no Brasil ("1.110", "15,2"), como o Power BI em português lê o texto.
function ptNum(v) {
  if (typeof v === "number") return Number.isFinite(v) ? v : null;
  if (v == null) return null;
  let s = String(v).trim().replace(/\s/g, "");
  if (!s) return null;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, "");
  s = s.replace(",", ".");
  return /^-?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(s) ? Number(s) : null;
}
// Int64.From arredonda para o par mais próximo (2,5 -> 2; 15,2 -> 15).
function toInt(v) {
  const n = ptNum(v);
  if (n == null) return null;
  const f = Math.floor(n), d = n - f;
  return d > 0.5 || (d === 0.5 && f % 2 !== 0) ? f + 1 : f;
}
const ptText = (n) => String(Number(n.toPrecision(15))).replace(".", ",");

// O valor de uma célula como o modelo do Power BI o guarda: inteiro, texto ou null.
function modelValue(col, v, kind) {
  if (v == null || v === "") return null;
  if (kind === "boq") {
    const c = loose(col);
    if (BOQ_INT.some((x) => loose(x) === c)) return toInt(v);
    if (BOQ_NUM.some((x) => loose(x) === c)) { const n = ptNum(v); return n == null ? String(v) : Number(n.toPrecision(15)); }
    return typeof v === "number" ? ptText(v) : String(v).trim();
  }
  if (INT_COLS.has(col)) return toInt(v);
  return typeof v === "number" ? ptText(v) : String(v);
}

// Created On: data do Excel (número) ou texto dd/mm/aaaa, dd.mm.aaaa, aaaa-mm-dd. Devolve o dia (aaaa-mm-dd) ou null.
function dayOf(v) {
  if (typeof v === "number" && v > 0 && v < 2958466) {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}-${String(d.getUTCDate()).padStart(2, "0")}`;
  }
  const s = String(v ?? "").trim();
  let m = /^(\d{1,2})[./-](\d{1,2})[./-](\d{4})/.exec(s);
  if (m) return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  return m ? `${m[1]}-${m[2]}-${m[3]}` : null;
}
const monthOf = (v) => { const d = dayOf(v); return d ? d.slice(0, 7) : null; };
const MONTHS = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"];
const monthLabel = (k) => MONTHS[+k.slice(5, 7) - 1] + "/" + k.slice(0, 4);
const dayLabel = (k) => `${k.slice(8, 10)}/${k.slice(5, 7)}/${k.slice(0, 4)}`;

const keyOf = (v) => (v == null ? "∅" : typeof v === "number" ? "n:" + v : "s:" + v);
const litKey = (l) => (l.null ? "∅" : "n" in l ? "n:" + l.n : "s:" + l.s);
const litText = (l) => (l.null ? "(Em branco)" : "n" in l ? String(l.n) : l.s);
const catText = (v) => (v == null ? "(Em branco)" : String(v));

// O que o visual mostra com a escolha da pessoa: a coluna dele (com o filtro do .pbix) ou outra (sem filtro, e sem
// o "(Em branco)" a não ser que peça), e o tipo de gráfico.
function effective(vis, pick, table) {
  const p = pick || {};
  const boq = isBoq(table);
  const fields = table ? fieldsOf(table) : FIELDS;
  const known = (c) => fields.some((f) => f[0] === c);
  const real = (c) => (table && boq ? findCol(table.cols, c) || c : c);
  const base = real(vis.col);
  const col = !vis.measure && p.col && known(p.col) ? p.col : base;
  const own = col === base;
  const isBase = own;
  const type = !vis.measure && TYPES.some((t) => t[0] === p.type) ? p.type : vis.type;
  const owner = own ? vis : visualsOf(boq ? "boq" : "sap").find((v) => v.col && real(v.col) === col && v.colors && v.labels !== false);
  return {
    col, own, type, blank: !own && !!p.blank,
    title: isBase || vis.measure ? vis.title : FIELD_LABEL[col] || col,
    colors: owner ? owner.colors : null,
    pct: own && vis.pct != null ? vis.pct : 1,
    labels: own ? vis.labels !== false : true,
    changed: !vis.measure && (!isBase || type !== vis.type)
  };
}

// O filtro do visual no .pbix, em palavras.
function filterText(vis) {
  if (vis.measure) return "";
  if (vis.filterNote) return vis.filterNote;
  const list = (ls, last) => { const t = ls.map(litText); return t.length > 1 ? t.slice(0, -1).join(", ") + ` ${last} ` + t[t.length - 1] : t[0]; };
  if (vis.include) return `${vis.col} é ${list(vis.include, "ou")}`;
  if (vis.exclude) return `${vis.col} não é ${list(vis.exclude, "nem")}`;
  return "Sem filtro";
}

// Soma de Order Quantity (nas listas BoQ, de Qty of Modules) por categoria do visual, com os filtros dele, da maior
// para a menor (como no .pbix). O visual de Length soma a coluna de lengthOf.
function aggregate(table, vis, pick) {
  const at = new Map(table.cols.map((c, i) => [c, i]));
  const get = (r, c) => (c != null && at.has(c) ? r[at.get(c)] : null);
  if (vis.measure === "lenght") {
    const L = lengthOf(table, pick);
    let sum = null;
    for (const r of table.rows) {
      if (L.col) {
        const n = ptNum(get(r, L.col));
        if (n != null) sum = (sum || 0) + n;
        continue;
      }
      const len = ptNum(modelValue("AT_MCP2_MOD_LEN_M", get(r, "AT_MCP2_MOD_LEN_M")));
      const q = modelValue("CC_VBAP_KWMENG", get(r, "CC_VBAP_KWMENG"));
      if (len == null || q == null) continue;
      sum = (sum || 0) + (len * q) / 1000;
    }
    if (sum != null && L.col && L.div) sum = Number((sum / 1000).toPrecision(15));
    return sum == null ? [] : [{ key: "total", cat: null, value: sum }];
  }
  const e = effective(vis, pick, table);
  const qcol = qtyColOf(table), kind = table.kind;
  const month = e.col === "Created On";
  // Outras colunas que o .pbix exige preenchidas (Gear Ratio RD: Motor Power (Main Drive) não é em branco).
  const need = e.own && vis.requires ? vis.requires.map((c) => (isBoq(table) ? findCol(table.cols, c) || c : c)) : [];
  const inc = e.own && vis.include && new Set(vis.include.map(litKey));
  const exc = e.own && vis.exclude && new Set(vis.exclude.map(litKey));
  const sums = new Map();
  for (const r of table.rows) {
    let cat;
    if (month) { const m = monthOf(get(r, e.col)); cat = m && monthLabel(m); }
    else cat = modelValue(e.col, get(r, e.col), kind);
    const k = month && cat ? "m:" + monthOf(get(r, e.col)) : keyOf(cat);
    if ((inc && !inc.has(k)) || (exc && exc.has(k)) || (!e.own && !e.blank && cat == null)) continue;
    if (need.some((c) => modelValue(c, get(r, c), kind) == null)) continue;
    const q = qcol ? modelValue(kind === "boq" ? qcol : "Order Quantity", get(r, qcol), kind) : 1;
    if (q == null) continue; // Sum ignora o vazio, e uma categoria só com vazios não aparece
    const prev = sums.get(k);
    if (prev) prev.value += q; else sums.set(k, { key: k, cat, value: q });
  }
  let out = [...sums.values()].filter((d) => d.value !== 0);
  if (month) return out.sort((a, b) => (a.key === "∅" ? 1 : b.key === "∅" ? -1 : a.key.localeCompare(b.key)));
  out.sort((a, b) => b.value - a.value || String(a.cat).localeCompare(String(b.cat)));
  if (!e.own && out.length > TOP + 1) {
    const rest = out.slice(TOP);
    out = out.slice(0, TOP).concat({ key: "outros", cat: `Outros (${rest.length})`, value: rest.reduce((s, d) => s + d.value, 0) });
  }
  return out;
}

// Linhas, soma de Order Quantity (Qty of Modules nas listas) e o Length do painel, da tabela inteira.
function totals(table, picks = {}) {
  const qi = table.cols.indexOf(qtyColOf(table));
  let qty = 0;
  const qn = table.kind === "boq" ? table.cols[qi] : "Order Quantity";
  for (const r of table.rows) qty += (qi >= 0 && modelValue(qn, r[qi], table.kind)) || 0;
  const len = aggregate(table, visualsOf(table.kind).find((v) => v.measure === "lenght"), picks.length);
  return { rows: table.rows.length, qty, length: len.length ? len[0].value : 0 };
}

const sumOf = (table, id) => aggregate(table, visualsOf(table.kind).find((v) => v.id === id)).reduce((s, d) => s + d.value, 0);
// Os números de cima do Painel: módulos dos 18 materiais AT, Voltage RD 24 V, sensores (P+F e SICK) e o Length. Nas
// listas BoQ, pelas colunas da lista: SAP Material Number, Motor Voltage (Main Drive) e Sensor Supplier.
function kpis(table, picks = {}) {
  const length = totals(table, picks).length;
  if (!isBoq(table)) return { modules: sumOf(table, "materiais"), voltage: sumOf(table, "voltage"), sensors: sumOf(table, "sensor"), length };
  // Listas BoQ: os mesmos visuais do .pbix (Module Quantity dos 17 materiais, Voltage RD só o 24, Sensor Type).
  const v24 = aggregate(table, VISUALS_BOQ.find((v) => v.id === "voltage")).find((d) => d.key === "s:24");
  return { modules: sumOf(table, "materiais"), voltage: v24 ? v24.value : 0, sensors: sumOf(table, "sensor"), length };
}

// O que muda em cada visual de antes para depois (com a coluna que cada um mostra): categorias com outro valor, as
// que aparecem e as que somem.
function compare(before, after, picks = {}) {
  const out = [];
  for (const vis of visualsOf(after.kind || before.kind)) {
    const pick = picks[vis.id];
    const b = new Map(aggregate(before, vis, pick).map((d) => [d.key, d]));
    const a = new Map(aggregate(after, vis, pick).map((d) => [d.key, d]));
    const keys = [...new Set([...a.keys(), ...b.keys()])];
    const changes = [];
    for (const k of keys) {
      const x = b.get(k), y = a.get(k);
      const vb = x ? x.value : 0, va = y ? y.value : 0;
      if (Math.abs(va - vb) > 1e-9) changes.push({ cat: (y || x).cat, before: vb, after: va });
    }
    changes.sort((p, q) => Math.abs(q.after - q.before) - Math.abs(p.after - p.before));
    const total = (m) => [...m.values()].reduce((s, d) => s + d.value, 0);
    out.push({ id: vis.id, title: effective(vis, pick, after).title, measure: vis.measure, before: total(b), after: total(a), changes });
  }
  return out;
}

// Só as linhas dos arquivos lidos na aba (os marcados na barra lateral): names, os nomes dos arquivos; null = todos.
function ofFiles(table, names) {
  if (!names) return table;
  const i = table.cols.indexOf("Arquivo Origem");
  const set = new Set([...names].map((n) => String(n).toLowerCase()));
  return { ...table, rows: table.rows.filter((r) => i >= 0 && set.has(String(r[i] ?? "").toLowerCase())) };
}

// Só as linhas de uma aba do app: as das listas BoQ (Arquivo Origem de uma Sales BoQ List) ou as do SAP (as outras).
// Numa planilha com as duas juntas, os gráficos de cada aba não se misturam.
function ofKind(table, kind, all) {
  const i = table.cols.indexOf("Arquivo Origem");
  const boq = (r) => i >= 0 && /boq/i.test(String(r[i] ?? ""));
  // all: as linhas já são todas da aba (a tabela do app); senão, pelo nome do arquivo (uma planilha com as duas juntas).
  const out = { ...table, kind, rows: all ? table.rows : table.rows.filter((r) => (kind === "boq" ? boq(r) : !boq(r))) };
  if (kind !== "boq") return out;
  // As colunas calculadas da tabela Consolidado no .pbix: VOL = Motor Power (Main Drive) × 1000; Len = Module Length (ML) ÷ 1000.
  const extra = [["VOL", "Motor Power (Main Drive)", (n) => n * 1000], ["Len", "Module Length (ML)", (n) => n / 1000]]
    .map(([name, from, fn]) => [name, out.cols.indexOf(findCol(out.cols, from) || ""), fn]).filter(([name, at]) => at >= 0 && !out.cols.includes(name));
  if (!extra.length) return out;
  out.cols = [...out.cols, ...extra.map((x) => x[0])];
  out.rows = out.rows.map((r) => [...r, ...extra.map(([, at, fn]) => { const n = ptNum(r[at]); return n == null ? null : Number(fn(n).toPrecision(15)); })]);
  return out;
}

// Os valores de uma coluna (para os filtros do Painel), e as linhas que passam nos filtros escolhidos:
// f = { month: "aaaa-mm" | "", file: "", sorg: "" }.
function valuesOf(table, col) {
  const i = table.cols.indexOf(col);
  const seen = new Map();
  for (const r of table.rows) {
    const v = i < 0 ? null : col === "Created On" ? monthOf(r[i]) : r[i] == null || r[i] === "" ? null : String(r[i]);
    if (v != null) seen.set(v, (seen.get(v) || 0) + 1);
  }
  return [...seen.keys()].sort((a, b) => a.localeCompare(b, "pt-BR", { numeric: true }));
}
function filterTable(table, f = {}) {
  const at = (c) => table.cols.indexOf(c);
  const iC = at("Created On"), iF = at("Arquivo Origem"), iS = at("SOrg.");
  const rows = table.rows.filter((r) =>
    (!f.month || (iC >= 0 && monthOf(r[iC]) === f.month)) &&
    (!f.file || (iF >= 0 && String(r[iF] ?? "") === f.file)) &&
    (!f.sorg || (iS >= 0 && String(r[iS] ?? "") === f.sorg)));
  return { ...table, rows };
}
// O primeiro e o último dia de Created On da tabela ("12/01/2026", "31/07/2026"), ou null.
function dateRange(table) {
  const i = table.cols.indexOf("Created On");
  let lo = null, hi = null;
  if (i >= 0) for (const r of table.rows) {
    const d = dayOf(r[i]);
    if (!d) continue;
    if (!lo || d < lo) lo = d;
    if (!hi || d > hi) hi = d;
  }
  return lo ? [dayLabel(lo), dayLabel(hi)] : null;
}

// ---------- desenho ----------

// Sem arredondar: os valores como são, até 3 casas (o Length das listas é em metros, 16,308).
const fmtInt = (n) => Number(n).toLocaleString("pt-BR", { maximumFractionDigits: 3 });
const fmtPct = (p, digits) => (p * 100).toLocaleString("pt-BR", { minimumFractionDigits: digits, maximumFractionDigits: digits }) + "%";
const escX = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const LABEL = "font-family:'Segoe UI',sans-serif;font-size:10.67px"; // 8 pt, a fonte dos rótulos do tema
// Largura aproximada de um texto em Segoe UI, em px.
const textWidth = (s, px) => [...String(s)].reduce((w, ch) => w + (/[il.,:;|!' ]/.test(ch) ? 0.3 : /[mwMW%]/.test(ch) ? 0.85 : /[A-Z0-9]/.test(ch) ? 0.62 : 0.52), 0) * px;
function clip(s, px, max) {
  if (textWidth(s, px) <= max) return s;
  let t = String(s);
  while (t.length > 1 && textWidth(t + "…", px) > max) t = t.slice(0, -1);
  return t + "…";
}
const TITLE_H = 22;

// Só o amarelo do relatório e tons de preto e cinza: uma categoria sem cor no .pbix fica com o primeiro desses que o
// gráfico ainda não usa.
// Tons que dá para diferenciar: o amarelo, quatro cinzas bem afastados e, depois deles, texturas em preto e cinza
// (listras, pontos, xadrez). Cada categoria que não é amarela recebe o próximo da lista, da maior para a menor.
const SHADES = [YELLOW, "#000000", "#5A5A5A", "#A6A6A6", "#DCDCDC", "url(#PAT1)", "url(#PAT2)", "url(#PAT3)", "url(#PAT4)", "url(#PAT5)", "url(#PAT6)"];
const RAMP = SHADES.slice(1);
const DARK = new Set(["#000000", "#5A5A5A"]);
// As texturas, com um id por gráfico (PAT vira p<n>- em visual()).
const PATTERNS = [
  ["PAT1", "#FFFFFF", '<path d="M-1,1 l2,-2 M0,6 l6,-6 M5,7 l2,-2" stroke="#000" stroke-width="1.4"/>'],
  ["PAT2", "#A6A6A6", '<path d="M-1,5 l2,2 M0,0 l6,6 M5,-1 l2,2" stroke="#000" stroke-width="1.2"/>'],
  ["PAT3", "#FFFFFF", '<circle cx="3" cy="3" r="1.4" fill="#000"/>'],
  ["PAT4", "#DCDCDC", '<path d="M0,3 h6" stroke="#000" stroke-width="1.3"/>'],
  ["PAT5", "#FFFFFF", '<path d="M3,0 v6 M0,3 h6" stroke="#5A5A5A" stroke-width="1.1"/>'],
  ["PAT6", "#5A5A5A", '<circle cx="3" cy="3" r="1.4" fill="#FFF"/>']
];
let patternSeq = 0;
function colorFor(spec, d) {
  for (const [lit, color] of spec.colors || []) if (litKey(lit) === d.key) return color;
  return YELLOW;
}
function colorsFor(spec, data) {
  // O amarelo fica onde o .pbix põe (a categoria principal); as outras, na ordem do gráfico, recebem os tons bem
  // afastados e depois as texturas, em vez dos cinzas parecidos do tema (#333, #666, #808080, #999).
  const own = data.map((d) => { for (const [lit, color] of spec.colors || []) if (litKey(lit) === d.key) return color; return null; });
  const yellow = own.indexOf(YELLOW) >= 0 ? own.indexOf(YELLOW) : own.some((c) => c) ? -1 : 0;
  let k = 0;
  return own.map((c, i) => {
    if (i === yellow) return YELLOW;
    if (c === "#FFFFFF" && data.length === 1) return c; // a pizza branca do Power Drum Moto
    return RAMP[k++ % RAMP.length];
  });
}

// Pizza e rosca: começam às 12 horas, no sentido do relógio, com o rótulo de fora "categoria valor (percentual)".
function pie(spec, data, w, h) {
  const total = data.reduce((s, d) => s + d.value, 0);
  if (!total) return "";
  const labels = spec.labels;
  const texts = data.map((d) => `${catText(d.cat)} ${fmtInt(d.value)} (${fmtPct(d.value / total, spec.pct)})`);
  const cx = w / 2, cy = h / 2;
  // Como o Power BI: o círculo encolhe até o rótulo mais largo de cada lado caber ao lado dele.
  let r = labels ? h / 2 - 12 : h / 2 - 8;
  if (labels) {
    // O rótulo começa a max(0,6 r, (r + 8) |sen|) + 10 do centro; o de uma fatia em cima ou embaixo pede menos espaço.
    let a = 0;
    data.forEach((d, i) => {
      const mid = a + (d.value / total) * Math.PI;
      a += (d.value / total) * Math.PI * 2;
      const room = w / 2 - 16 - 1.08 * textWidth(texts[i], 10.67); // folga: a fonte do Windows é mais estreita que a estimativa, a de outros não
      const sin = Math.abs(Math.sin(mid));
      r = Math.min(r, room / 0.6, sin > 1e-6 ? room / sin - 8 : Infinity);
    });
  }
  // Muitas fatias, ou rótulos que só caberiam com o círculo bem pequeno: em vez dos rótulos amontoados em volta, o
  // círculo à esquerda e uma legenda organizada à direita (cor, categoria, valor e percentual).
  const full = h / 2 - 12;
  if (labels && (data.length > 4 || r < full * 0.6)) return pieLegend(spec, data, w, h, total);
  r = Math.max(22, r);
  const inner = spec.type === "donut" ? r * 0.5 : 0;
  let a0 = 0;
  let paths = "";
  const marks = [];
  const fills = colorsFor(spec, data);
  data.forEach((d, i) => {
    const sweep = (d.value / total) * Math.PI * 2;
    const a1 = a0 + sweep;
    const color = fills[i];
    const tip = escX(texts[i]);
    if (sweep >= Math.PI * 2 - 1e-9) {
      paths += `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${color}" stroke="${color === "#FFFFFF" ? "#E6E6E6" : "#fff"}" stroke-width="1"><title>${tip}</title></circle>`;
      if (inner) paths += `<circle cx="${cx}" cy="${cy}" r="${inner}" fill="#fff"/>`;
    } else {
      const p = (a, rad) => [cx + rad * Math.sin(a), cy - rad * Math.cos(a)];
      const [x0, y0] = p(a0, r), [x1, y1] = p(a1, r);
      const big = sweep > Math.PI ? 1 : 0;
      let dpath = `M${x0.toFixed(2)},${y0.toFixed(2)}A${r},${r} 0 ${big} 1 ${x1.toFixed(2)},${y1.toFixed(2)}`;
      if (inner) {
        const [x2, y2] = p(a1, inner), [x3, y3] = p(a0, inner);
        dpath += `L${x2.toFixed(2)},${y2.toFixed(2)}A${inner},${inner} 0 ${big} 0 ${x3.toFixed(2)},${y3.toFixed(2)}Z`;
      } else dpath += `L${cx},${cy}Z`;
      paths += `<path d="${dpath}" fill="${color}" stroke="#fff" stroke-width="1.6"><title>${tip}</title></path>`;
    }
    const mid = a0 + sweep / 2;
    marks.push({ mid, text: texts[i], right: Math.sin(mid) >= 0 });
    a0 = a1;
  });
  let lbl = "";
  if (labels) {
    // Cada lado em ordem de altura, afastando os rótulos que encostariam um no outro.
    for (const side of [true, false]) {
      const list = marks.filter((m) => m.right === side).map((m) => ({ ...m, y: cy - (r + 8) * Math.cos(m.mid) }))
        .sort((p, q) => p.y - q.y);
      for (let i = 1; i < list.length; i++) list[i].y = Math.max(list[i].y, list[i - 1].y + 12);
      const over = list.length ? list[list.length - 1].y - (h - 6) : 0;
      if (over > 0) for (const m of list) m.y -= over;
      for (let i = list.length - 2; i >= 0; i--) list[i].y = Math.min(list[i].y, list[i + 1].y - 12);
      for (const m of list) {
        const ex = cx + r * Math.sin(m.mid), ey = cy - r * Math.cos(m.mid);
        const bx = cx + (r + 8) * Math.sin(m.mid);
        const tx = side ? Math.max(bx, cx + r * 0.6) + 10 : Math.min(bx, cx - r * 0.6) - 10;
        const room = side ? w - tx - 2 : tx - 2;
        lbl += `<polyline points="${ex.toFixed(1)},${ey.toFixed(1)} ${bx.toFixed(1)},${m.y.toFixed(1)} ${(side ? tx - 3 : tx + 3).toFixed(1)},${m.y.toFixed(1)}" fill="none" stroke="#a0a0a0" stroke-width=".8"/>`;
        lbl += `<text x="${tx.toFixed(1)}" y="${(m.y + 3.5).toFixed(1)}" text-anchor="${side ? "start" : "end"}" fill="${BLACK}" style="${LABEL}">${escX(clip(m.text, 10.67, room))}</text>`;
      }
    }
  }
  return paths + lbl;
}

// As fatias de uma pizza ou rosca (começando às 12 horas, no sentido do relógio).
function slices(data, fills, tips, cx, cy, r, inner) {
  const total = data.reduce((s, d) => s + d.value, 0);
  let a0 = 0, out = "";
  const p = (a, rad) => [cx + rad * Math.sin(a), cy - rad * Math.cos(a)];
  data.forEach((d, i) => {
    const sweep = (d.value / total) * Math.PI * 2, a1 = a0 + sweep, color = fills[i], tip = escX(tips[i]);
    if (sweep >= Math.PI * 2 - 1e-9) {
      out += `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${color}" stroke="${color === "#FFFFFF" ? "#E6E6E6" : "#fff"}" stroke-width="1"><title>${tip}</title></circle>`;
      if (inner) out += `<circle cx="${cx}" cy="${cy}" r="${inner}" fill="#fff"/>`;
    } else {
      const [x0, y0] = p(a0, r), [x1, y1] = p(a1, r), big = sweep > Math.PI ? 1 : 0;
      let dpath = `M${x0.toFixed(2)},${y0.toFixed(2)}A${r},${r} 0 ${big} 1 ${x1.toFixed(2)},${y1.toFixed(2)}`;
      if (inner) {
        const [x2, y2] = p(a1, inner), [x3, y3] = p(a0, inner);
        dpath += `L${x2.toFixed(2)},${y2.toFixed(2)}A${inner},${inner} 0 ${big} 0 ${x3.toFixed(2)},${y3.toFixed(2)}Z`;
      } else dpath += `L${cx},${cy}Z`;
      out += `<path d="${dpath}" fill="${color}" stroke="#fff" stroke-width="1.6"><title>${tip}</title></path>`;
    }
    a0 = a1;
  });
  return out;
}

// Pizza ou rosca com legenda: o círculo à esquerda e, à direita, uma linha por categoria com a cor, o nome, o valor e
// o percentual, da maior para a menor. As que não cabem na altura viram "Outros (n)".
function pieLegend(spec, data, w, h, total) {
  const rowH = 14;
  const maxRows = Math.max(2, Math.floor((h - 6) / rowH));
  const all = colorsFor(spec, data);
  let rows = data.map((d, i) => ({ ...d, fill: all[i] }));
  if (rows.length > maxRows) {
    const rest = rows.slice(maxRows - 1);
    rows = rows.slice(0, maxRows - 1).concat({ key: "outros", cat: `Outros (${rest.length})`, value: rest.reduce((s, d) => s + d.value, 0), fill: "#D9D9D9" });
  }
  const r = Math.max(18, Math.min(h / 2 - 6, w * 0.2));
  const cx = 6 + r, cy = h / 2;
  const tips = rows.map((d) => `${catText(d.cat)} ${fmtInt(d.value)} (${fmtPct(d.value / total, spec.pct)})`);
  let out = slices(rows, rows.map((d) => d.fill), tips, cx, cy, r, spec.type === "donut" ? r * 0.55 : 0);
  const lx = cx + r + 14, right = w - 4;
  const y0 = cy - (rows.length * rowH) / 2 + rowH / 2;
  const valueW = Math.max(...rows.map((d) => textWidth(`${fmtInt(d.value)} (${fmtPct(d.value / total, spec.pct)})`, 10.67)));
  const showValue = right - lx > valueW + 50;
  rows.forEach((d, i) => {
    const y = y0 + i * rowH;
    const value = `${fmtInt(d.value)} (${fmtPct(d.value / total, spec.pct)})`;
    out += `<rect x="${lx.toFixed(1)}" y="${(y - 4.5).toFixed(1)}" width="9" height="9" rx="2" fill="${d.fill}" stroke="#8C8C8C" stroke-width="0.6"/>`;
    const room = (showValue ? right - valueW - 8 : right) - (lx + 14);
    const label = showValue ? catText(d.cat) : `${catText(d.cat)} ${fmtPct(d.value / total, spec.pct)}`;
    out += `<text x="${(lx + 14).toFixed(1)}" y="${(y + 3.5).toFixed(1)}" fill="${BLACK}" style="${LABEL}">${escX(clip(label, 10.67, room))}<title>${escX(tips[i])}</title></text>`;
    if (showValue) out += `<text x="${right.toFixed(1)}" y="${(y + 3.5).toFixed(1)}" text-anchor="end" fill="#606060" style="${LABEL}">${escX(value)}</text>`;
  });
  return out;
}

// Eixo de valores com 3 a 5 marcas "redondas".
function ticks(max, room = 150) {
  if (!(max > 0)) return [0];
  const raw = max / Math.max(2, Math.min(4, Math.floor(room / 30)));
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw);
  const out = [];
  for (let v = 0; v <= max + step * 0.001; v += step) out.push(v);
  if (out[out.length - 1] < max) out.push(out[out.length - 1] + step);
  return out;
}
const axisText = (v, top) => (top >= 1000 ? (v / 1000).toLocaleString("pt-BR", { maximumFractionDigits: 1 }) + " Mil" : fmtInt(v));

// Colunas: eixo de valores à esquerda, o valor em cima de cada coluna (quando cabe, como no Power BI) e o nome
// embaixo, em linhas nos espaços ou inclinado.
function columns(spec, data, w, h) {
  if (!data.length) return "";
  const cats = data.map((d) => catText(d.cat));
  const slot0 = (w - 50) / data.length;
  const wrapped = cats.map((c) => {
    const lines = [];
    for (const word of c.split(" ")) {
      const last = lines[lines.length - 1];
      if (last && textWidth(last + " " + word, 10.67) <= slot0 - 4) lines[lines.length - 1] = last + " " + word;
      else lines.push(word);
    }
    return lines;
  });
  const rotate = wrapped.some((l) => l.length > 2 || l.some((x) => textWidth(x, 10.67) > slot0 - 4));
  const bottom = rotate ? Math.min(h * 0.45, Math.max(...cats.map((c) => textWidth(c, 10.67))) * 0.72 + 10)
    : 6 + 12 * Math.max(...wrapped.map((l) => l.length));
  const ph = h - bottom - 14;
  const t = ticks(Math.max(...data.map((d) => d.value)) * 1.08, ph);
  const top = t[t.length - 1];
  const left = Math.max(...t.map((v) => textWidth(axisText(v, top), 10.67))) + 8;
  const slot = (w - left - 6) / data.length;
  const y = (v) => 14 + ph * (1 - v / top);
  let s = "";
  for (const v of t) s += `<line x1="${left}" x2="${w - 4}" y1="${y(v)}" y2="${y(v)}" stroke="#e6e6e6"/><text x="${left - 5}" y="${y(v) + 3.5}" text-anchor="end" fill="#606060" style="${LABEL}">${axisText(v, top)}</text>`;
  const bw = Math.min(slot * 0.72, slot - 2);
  data.forEach((d, i) => {
    const x = left + slot * i + (slot - bw) / 2;
    const cat = cats[i];
    s += `<rect x="${x.toFixed(1)}" y="${y(d.value).toFixed(1)}" width="${bw.toFixed(1)}" height="${(y(0) - y(d.value)).toFixed(1)}" fill="${colorFor({ ...spec, type: "column" }, d, i)}"><title>${escX(cat)}: ${fmtInt(d.value)}</title></rect>`;
    if (textWidth(fmtInt(d.value), 10.67) <= slot) s += `<text x="${(x + bw / 2).toFixed(1)}" y="${(y(d.value) - 3).toFixed(1)}" text-anchor="middle" fill="${BLACK}" style="${LABEL}">${fmtInt(d.value)}</text>`;
    const cx = x + bw / 2, cy = y(0) + 12;
    s += rotate
      ? `<text transform="translate(${cx.toFixed(1)},${(cy - 4).toFixed(1)}) rotate(-45)" text-anchor="end" fill="#606060" style="${LABEL}">${escX(clip(cat, 10.67, bottom * 1.35))}</text>`
      : wrapped[i].map((line, k) => `<text x="${cx.toFixed(1)}" y="${(cy + 12 * k).toFixed(1)}" text-anchor="middle" fill="#606060" style="${LABEL}">${escX(clip(line, 10.67, slot))}</text>`).join("");
  });
  return s;
}

// Barras deitadas: nome à esquerda, valor no fim da barra.
function bars(spec, data, w, h) {
  if (!data.length) return "";
  const max = Math.max(...data.map((d) => d.value));
  const left = Math.min(w * 0.38, Math.max(...data.map((d) => textWidth(catText(d.cat), 10.67))) + 10);
  const valueRoom = textWidth(fmtInt(max), 10.67) + 8;
  const pw = Math.max(10, w - left - valueRoom - 4);
  const rowH = Math.min(26, (h - 6) / data.length), bh = Math.max(2, rowH * 0.64);
  let s = "";
  data.forEach((d, i) => {
    const y = 3 + rowH * i + (rowH - bh) / 2, bw = Math.max(1, (pw * d.value) / max);
    const cat = catText(d.cat);
    s += `<text x="${(left - 6).toFixed(1)}" y="${(y + bh / 2 + 3.5).toFixed(1)}" text-anchor="end" fill="#606060" style="${LABEL}">${escX(clip(cat, 10.67, left - 8))}</text>`;
    s += `<rect x="${left.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" fill="${colorFor({ ...spec, type: "bars" }, d, i)}"><title>${escX(cat)}: ${fmtInt(d.value)}</title></rect>`;
    if (rowH >= 9) s += `<text x="${(left + bw + 4).toFixed(1)}" y="${(y + bh / 2 + 3.5).toFixed(1)}" fill="${BLACK}" style="${LABEL}">${fmtInt(d.value)}</text>`;
  });
  return s;
}

// Uma barra só: o total de Length, com o eixo de valores embaixo.
function bar(spec, data, w, h) {
  const v = data.length ? data[0].value : 0;
  const t = ticks(v * 1.12, w);
  const top = t[t.length - 1] || 1;
  const left = 8, right = w - 14, y0 = 10, y1 = h - 22;
  const x = (val) => left + (right - left) * (val / top);
  let s = "";
  for (const tv of t) s += `<line x1="${x(tv)}" x2="${x(tv)}" y1="${y0}" y2="${y1}" stroke="#e6e6e6"/><text x="${x(tv)}" y="${y1 + 14}" text-anchor="middle" fill="#606060" style="${LABEL}">${fmtInt(tv)}</text>`;
  if (!data.length) return s;
  const bh = (y1 - y0) * 0.62, by = y0 + (y1 - y0 - bh) / 2;
  s += `<rect x="${left}" y="${by}" width="${Math.max(0, x(v) - left).toFixed(1)}" height="${bh}" fill="${YELLOW}"><title>Length: ${fmtInt(v)}</title></rect>`;
  s += `<text x="${(x(v) + 4).toFixed(1)}" y="${(by + bh / 2 + 3.5).toFixed(1)}" fill="${BLACK}" style="${LABEL}">${fmtInt(v)}</text>`;
  return s;
}

// Treemap "squarified": retângulos o mais perto possível de quadrados, o maior no canto de cima à esquerda.
function treemap(spec, data, w, h) {
  const fills = colorsFor(spec, data);
  const total = data.reduce((s, d) => s + d.value, 0);
  if (!total) return "";
  const items = data.map((d, i) => ({ d, i, area: (d.value / total) * w * h }));
  const rects = [];
  let rx = 0, ry = 0, rw = w, rh = h;
  let row = [];
  const worst = (list, side) => {
    const s = list.reduce((a, b) => a + b.area, 0);
    return Math.max(...list.map((it) => Math.max((side * side * it.area) / (s * s), (s * s) / (side * side * it.area))));
  };
  const layout = (list) => {
    const s = list.reduce((a, b) => a + b.area, 0);
    if (rw >= rh) {
      const cw = s / rh; let yy = ry;
      for (const it of list) { const hh = it.area / cw; rects.push({ ...it, x: rx, y: yy, w: cw, h: hh }); yy += hh; }
      rx += cw; rw -= cw;
    } else {
      const ch = s / rw; let xx = rx;
      for (const it of list) { const ww = it.area / ch; rects.push({ ...it, x: xx, y: ry, w: ww, h: ch }); xx += ww; }
      ry += ch; rh -= ch;
    }
  };
  for (const it of items) {
    const side = Math.min(rw, rh);
    if (!row.length || worst([...row, it], side) <= worst(row, side)) row.push(it);
    else { layout(row); row = [it]; }
  }
  if (row.length) layout(row);
  let s = "";
  for (const r of rects) {
    const fill = fills[r.i];
    const ink = DARK.has(fill.toUpperCase()) ? "#FFFFFF" : BLACK;
    s += `<rect x="${r.x.toFixed(1)}" y="${r.y.toFixed(1)}" width="${r.w.toFixed(1)}" height="${r.h.toFixed(1)}" fill="${fill}" stroke="#fff" stroke-width="1.6"><title>${escX(catText(r.d.cat))}: ${fmtInt(r.d.value)}</title></rect>`;
    if (r.w > 16 && r.h > 14) s += `<text x="${(r.x + 4).toFixed(1)}" y="${(r.y + 13).toFixed(1)}" fill="${ink}" style="${LABEL}">${escX(clip(catText(r.d.cat), 10.67, r.w - 6))}</text>`;
    if (r.w > 16 && r.h > 28) s += `<text x="${(r.x + 4).toFixed(1)}" y="${(r.y + 26).toFixed(1)}" fill="${ink}" style="${LABEL}">${escX(clip(fmtInt(r.d.value), 10.67, r.w - 6))}</text>`;
  }
  return s;
}

// Funil: uma barra por categoria, centrada e proporcional à maior, com o nome à esquerda e o valor no meio.
function funnel(spec, data, w, h) {
  if (!data.length) return "";
  const max = Math.max(...data.map((d) => d.value));
  const px = data.length > 4 ? 10.67 : 13.33;
  const left = Math.min(w * 0.4, Math.max(...data.map((d) => textWidth(catText(d.cat), px))) + 10);
  const pw = w - left - 6;
  const rowH = Math.min(36, (h - 6) / data.length);
  let s = "";
  data.forEach((d, i) => {
    const bw = Math.max(2, (pw * d.value) / max);
    const x = left + (pw - bw) / 2, y = 3 + rowH * i, bh = rowH * 0.8;
    s += `<text x="${left - 6}" y="${(y + bh / 2 + px / 3).toFixed(1)}" text-anchor="end" fill="#606060" style="font-family:'Segoe UI',sans-serif;font-size:${px}px">${escX(clip(catText(d.cat), px, left - 8))}</text>`;
    s += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" fill="${colorFor({ ...spec, type: "funnel" }, d, i)}"><title>${escX(catText(d.cat))}: ${fmtInt(d.value)}</title></rect>`;
    if (bh >= 9) s += `<text x="${(left + pw / 2).toFixed(1)}" y="${(y + bh / 2 + 3.5).toFixed(1)}" text-anchor="middle" fill="${BLACK}" style="${LABEL}">${fmtInt(d.value)}</text>`;
  });
  return s;
}

const DRAW = { pie, donut: pie, column: columns, bars, bar, treemap, funnel };

// Um visual desenhado em w × h px (só a área do gráfico, sem o título): o SVG e o que mostra.
function visual(table, vis, pick, w = vis.w, h = vis.h - TITLE_H) {
  const e = effective(vis, pick, table);
  const data = aggregate(table, vis, pick);
  const spec = { ...e, labels: e.labels };
  let body = DRAW[e.type](spec, data, w, h);
  if (!body && !vis.measure) body = `<text x="${w / 2}" y="${h / 2}" text-anchor="middle" fill="#606060" style="${LABEL}">Sem valores</text>`;
  if (body.includes("url(#PAT")) {
    // As texturas que o gráfico usa, com ids só dele (vários gráficos na mesma página).
    const id = "p" + (++patternSeq) + "-";
    const defs = PATTERNS.filter(([pid]) => body.includes(`url(#${pid})`)).map(([pid, bg, ink]) =>
      `<pattern id="${id}${pid}" width="6" height="6" patternUnits="userSpaceOnUse"><rect width="6" height="6" fill="${bg}"/>${ink}</pattern>`).join("");
    body = `<defs>${defs}</defs>` + body.replace(/url\(#PAT/g, `url(#${id}PAT`);
  }
  return {
    title: e.title, type: e.type, col: e.col, own: e.own, changed: e.changed, data,
    svg: `<svg class="pbi-plot" viewBox="0 0 ${w.toFixed(1)} ${h.toFixed(1)}" preserveAspectRatio="xMidYMid meet" role="img" aria-label="${escX(e.title)}">${body}</svg>`
  };
}

const api = { VISUALS, VISUALS_BOQ, visualsOf, FIELDS, TYPES, TITLE_H, theme, modelValue, effective, filterText, aggregate, compare, totals, kpis, fieldsOf, qtyColOf, lengthOf, findCol,
  valuesOf, filterTable, ofKind, ofFiles, dateRange, monthLabel, visual, fmtInt };
root.CBA_DASH = api;
if (typeof module === "object" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
