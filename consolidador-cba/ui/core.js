// Consolidação da aba Data: o mesmo que a consulta do Power Query (ProcessarArquivo + Combinado + Reordered Columns).
// Sem tela e sem acesso a disco: recebe os bytes de cada Excel e devolve a tabela pronta. Roda no app e no Node (testes).
(function (root) {
"use strict";

const DEFAULT_COLUMNS = [
  "Sales Doc.", "Item", "Created On", "Arquivo Origem", "SOrg.", "Material", "Order Quantity",
  "AT_MCP2_CTR_CRD_TYP", "AT_MCP2_PIT_M", "AT_MCP2_RD_POW_M", "AT_MCP2_MOT_POW_M",
  "AT_MCP2_FKT_ANG", "AT_MCP2_GEA_01_RAT", "AT_MCP2_BTF_LEN_M",
  "AT_MCP2_RD_VOT", "CC_VBAP_MATNR", "AT_MCP2_RD_INT_TYP", "AT_MCP2_SEN_SPLR_01",
  "AT_MCP2_BLT_TYP", "CC_VBAP_KWMENG", "AT_MCP2_MOD_LEN_M"
];
const BASE_COLS = ["Sales Doc.", "Item", "Created On", "Arquivo Origem", "SOrg.", "Material", "Order Quantity"];
const NUM_COLS = new Set(["Sales Doc.", "Item", "Order Quantity", "Length"]);
// Length só nas listas BoQ, em metros: a soma da coluna Module Length (ML) da lista (mm) ÷ 1000, posição por posição
// (as linhas repetidas de um SAP POS Number somam também). Nos arquivos do SAP a conta é feita à mão na planilha.
const LENGTH = "Length";
// As colunas da aba Data que a consolidação lê. sheet.go tem a mesma lista (sourceColumns) e só manda essas.
const SRC = {
  salesDoc: "Sales Doc.", item: "Item", createdOn: "Created On", sorg: "SOrg.", material: "Material",
  qty: "Order Quantity", charNo: "Internal char no.", charVal: "Characteristic Value", valFrom: "Val from"
};
const EPOCH = Date.UTC(1899, 11, 30);

// Outros nomes das colunas de base (campos do SAP, português, a saída do Power Query). planilha.go tem a mesma tabela.
const ALIASES = {
  salesdocument: "salesdoc", documentodevendas: "salesdoc", docvendas: "salesdoc", ordemdevenda: "salesdoc",
  ordemdevendas: "salesdoc", vbeln: "salesdoc",
  itm: "item", posnr: "item", itemsd: "item", itemdaordem: "item",
  criadoem: "createdon", datadecriacao: "createdon", erdat: "createdon",
  origem: "arquivoorigem", arquivo: "arquivoorigem", arquivodeorigem: "arquivoorigem",
  salesorg: "sorg", salesorganization: "sorg", orgvendas: "sorg", vkorg: "sorg",
  quantidade: "orderquantity", qtd: "orderquantity", qtde: "orderquantity", kwmeng: "orderquantity",
  matnr: "material"
};

// Forma em que dois nomes de coluna são comparados: "Sales Doc.", "SALES_DOC" e "Sales Document" são a mesma coluna.
function canon(name) {
  const s = String(name ?? "").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]/g, "");
  return ALIASES[s] || s;
}

// Uma lista de colunas guardada: sem vazias e sem repetidas. A 1.5 punha Length (comprimento × quantidade ÷ 1000)
// em todas as listas; no SAP a conta agora é feita à mão na planilha, então a Length sai da lista do SAP. Nas listas
// BoQ ela é a soma da coluna Module Length (ML) e fica (kind "boq").
function cleanColumns(cols, kind) {
  const out = [];
  for (const c of cols || []) { const t = String(c ?? "").trim(); if (t && (kind === "boq" || t !== LENGTH) && !out.includes(t)) out.push(t); }
  return out;
}
// A lista das listas BoQ sempre tem Length (logo depois de AT_MCP2_MOD_LEN_M, se a pessoa não a pôs em outro lugar).
function withLength(cols) {
  if (cols.includes(LENGTH)) return cols;
  const at = cols.indexOf("AT_MCP2_MOD_LEN_M");
  return at < 0 ? [...cols, LENGTH] : [...cols.slice(0, at + 1), LENGTH, ...cols.slice(at + 1)];
}

// Cada processo tem a sua lista de colunas: columns e extras para os arquivos do SAP, boqColumns e boqExtras para as
// listas BoQ.
function defaultSettings() {
  return { sheet: "Data", decimal: ",", columns: DEFAULT_COLUMNS.slice(), extras: false, boqColumns: withLength(DEFAULT_COLUMNS.slice()), boqExtras: false,
    repeated: "first", backup: true, theme: "auto" };
}

// A lista de colunas e o "incluir fora da lista" de um processo ("sap" ou "boq").
const COLUMN_KEYS = { sap: ["columns", "extras"], boq: ["boqColumns", "boqExtras"] };
function columnsOf(s, kind) {
  const [cols, extras] = COLUMN_KEYS[kind === "boq" ? "boq" : "sap"];
  return { columns: s[cols] || s.columns || DEFAULT_COLUMNS, extras: !!s[extras] };
}

// ---------- conversões ----------

const norm = (s) => String(s ?? "").trim().replace(/\s+/g, " ").toLowerCase();
const blank = (v) => v == null || (typeof v === "string" && v.trim() === "");
const userErr = (msg) => Object.assign(new Error(msg), { user: true });

function fmtNum(n, dec) {
  const s = String(Number(n.toPrecision(15)));
  return dec === "," ? s.replace(".", ",") : s;
}

// "1.000" e "1.234,5" com vírgula decimal; "1,000" e "1,234.5" com ponto.
const THOUSANDS = { ",": /^-?\d{1,3}(\.\d{3})+(,\d+)?$/, ".": /^-?\d{1,3}(,\d{3})+(\.\d+)?$/ };

// Lê número escrito como texto ("7,5", "1.000", "12.5"), usando o separador escolhido.
function parseNum(v, dec) {
  if (typeof v === "number") return Number.isFinite(v) ? v : null;
  if (v == null || typeof v === "boolean") return null;
  let s = String(v).trim().replace(/[\s ]/g, "");
  if (!s) return null;
  // Exportação crua do SAP: " 1,2340000000000000E+01" (notação científica, com vírgula ou ponto).
  const sci = s.match(/^(-?\d+)(?:[.,](\d+))?[eE]([+-]?\d+)$/);
  if (sci) return Number(`${sci[1]}.${sci[2] || "0"}e${sci[3]}`);
  const th = dec === "," ? "." : ",";
  if (THOUSANDS[dec].test(s)) s = s.split(th).join("");
  s = s.replace(dec, ".");
  if (/^-?\d+(\.\d+)?$/.test(s)) return Number(s);
  s = s.replace(",", ".");
  if (/^-?\d+(\.\d+)?$/.test(s)) return Number(s);
  return null;
}

function textOf(v, dec) {
  if (blank(v)) return null;
  if (typeof v === "number") return fmtNum(v, dec);
  return String(v).trim();
}

// Sales Doc. e Item viram inteiros, como no Int64.Type da consulta ("0012345" -> 12345).
function keyNum(v, dec) {
  if (blank(v)) return null;
  if (typeof v === "number") return v;
  const s = String(v).trim();
  if (/^\d+$/.test(s)) return Number(s);
  return parseNum(s, dec) ?? s;
}

function qtyOf(v, dec) {
  if (blank(v)) return null;
  return parseNum(v, dec) ?? String(v).trim();
}

function ymdToSerial(y, m, d) {
  if (y < 100) y += y < 70 ? 2000 : 1900;
  const t = Date.UTC(y, m - 1, d);
  const dt = new Date(t);
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return undefined;
  return Math.round((t - EPOCH) / 86400000);
}

// Created On: data do Excel, ou texto dd/mm/aaaa, dd.mm.aaaa, aaaa-mm-dd. Devolve undefined se não for data.
function toSerial(v, date1904) {
  if (blank(v)) return null;
  if (typeof v === "number") return Number.isFinite(v) ? Math.floor(v) + (date1904 ? 1462 : 0) : undefined;
  const s = String(v).trim();
  let m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4}|\d{2})(?=$|[\sT])/);
  if (m) return ymdToSerial(+m[3], +m[2], +m[1]);
  m = s.match(/^(\d{4})[\/.\-](\d{1,2})[\/.\-](\d{1,2})(?=$|[\sT])/);
  if (m) return ymdToSerial(+m[1], +m[2], +m[3]);
  if (/^\d{5}(\.\d+)?$/.test(s)) return Math.floor(Number(s));
  return undefined;
}

function serialToText(n) {
  const d = new Date(EPOCH + n * 86400000);
  const p = (x) => String(x).padStart(2, "0");
  return p(d.getUTCDate()) + "/" + p(d.getUTCMonth() + 1) + "/" + d.getUTCFullYear();
}

// ---------- chave de um item ----------

// Chave de um item na planilha, igual ao planilha.go (itemKey): "0005940235", 5940235 e "5940235" são o mesmo pedido.
function keyPart(v) {
  if (v == null) return "";
  const s = String(v).trim();
  if (!s) return "";
  const n = Number(s.replace(",", "."));
  if (Number.isFinite(n) && Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  return s.replace(/^0+/, "");
}

const REV_TOKEN = /^(rev|r)\.?(\d+)$/i;
const fileBase = (name) => String(name ?? "").trim().split(/[\\/]/).filter(Boolean).pop() || "";

// A lista BoQ de um nome de arquivo, sem pasta, extensão e revisões (REV03, R15), em minúsculas: o que não muda de
// uma revisão da lista para a seguinte. Igual ao boqList do planilha.go.
function boqList(name) {
  const base = fileBase(name).replace(/\.(xlsm|xlsx)$/i, "");
  return base.split(/[_ -]+/).filter((t) => t && !REV_TOKEN.test(t)).map((t) => t.toLowerCase()).join("_");
}

// O número da revisão no nome (o 3 de REV03), ou 0.
function boqRev(name) {
  for (const t of fileBase(name).replace(/\.(xlsm|xlsx)$/i, "").split(/[_ -]+/)) {
    const m = t.match(/^rev\.?(\d+)$/i);
    if (m) return Number(m[1]);
  }
  return 0;
}

// Sales Doc. + Item. Uma lista BoQ sem o número do pedido fica com a lista no lugar dele, então a REV04 é o mesmo
// item que a REV03.
function rowKey(r) {
  let d = keyPart(r["Sales Doc."]);
  const i = keyPart(r.Item);
  if (!d && !i) return "";
  if (!d && i) { const list = boqList(r["Arquivo Origem"]); if (list) d = "boq:" + list; }
  return d + "|" + i;
}

// ---------- leitura do Excel ----------

function readError(err) {
  const m = String((err && err.message) || err);
  if (/password|encrypt/i.test(m)) return "O arquivo está protegido por senha.";
  return "Não foi possível abrir o arquivo. Ele pode estar corrompido ou não ser um Excel válido.";
}

const REQUIRED = ["salesDoc", "item", "charNo"];
const headerOf = (aoa) => (aoa.find((r) => Array.isArray(r) && r.some((c) => !blank(c))) || []).map(norm);
const hasColumns = (head) => REQUIRED.every((k) => head.includes(norm(SRC[k])));

function readWorkbook(XLSX, bytes, sheet) {
  const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  // .xlsx/.xlsm são ZIP ("PK"); com senha o Excel grava em outro formato (D0 CF 11 E0).
  if (data[0] === 0xd0 && data[1] === 0xcf && data[2] === 0x11 && data[3] === 0xe0) throw userErr("O arquivo está protegido por senha. Abra no Excel, tire a senha e salve de novo.");
  if (data[0] !== 0x50 || data[1] !== 0x4b) throw userErr("Não foi possível abrir o arquivo. Ele pode estar corrompido ou não ser um Excel válido.");
  let names;
  try { names = XLSX.read(data, { type: "array", bookSheets: true }).SheetNames; }
  catch (err) { throw userErr(readError(err)); }
  let actual = names.find((n) => n === sheet) ?? names.find((n) => norm(n) === norm(sheet));
  let note = null;
  if (!actual) {
    // Sem a aba com esse nome (alguém salvou o mês com a aba renomeada): vale a primeira aba com as colunas da consulta.
    let peek;
    try { peek = XLSX.read(data, { type: "array", sheetRows: 20, cellText: false, cellHTML: false, cellFormula: false }); }
    catch (err) { throw userErr(readError(err)); }
    actual = names.find((n) => peek.Sheets[n] && hasColumns(headerOf(XLSX.utils.sheet_to_json(peek.Sheets[n], { header: 1, raw: true, defval: null, blankrows: false }))));
    if (!actual) throw userErr(`Não tem a aba "${sheet}", e nenhuma outra aba tem as colunas Sales Doc., Item e Internal char no. Abas do arquivo: ${names.join(", ") || "nenhuma"}.`);
    note = `A aba se chama "${actual}" em vez de "${sheet}". Foi lida assim mesmo, porque tem as colunas certas.`;
  }
  let wb;
  try { wb = XLSX.read(data, { type: "array", sheets: actual, cellText: false, cellHTML: false, cellFormula: false }); }
  catch (err) { throw userErr(readError(err)); }
  const ws = wb.Sheets[actual];
  const aoa = ws ? XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false }) : [];
  return { table: tableFromAoa(aoa), date1904: !!(wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904), note };
}

// ---------- a tabela compacta ----------
// Uma aba pronta para a consolidação: head é o cabeçalho (a primeira linha com algo), e codes tem, linha por linha,
// um código por coluna: -1 vazio, i >= 0 o texto strs[i], i <= -2 o número nums[-2 - i]. Cada texto e cada número
// diferente aparece uma vez, então uma aba de 170 mil linhas cabe em poucos MB e as conversões são feitas uma vez por valor.
// O programa (sheet.go) já manda a aba assim, só com as colunas de SRC; tableFromAoa faz o mesmo com o que a SheetJS lê.

function tableFromAoa(aoa) {
  const rows = aoa.filter((r) => Array.isArray(r) && r.some((c) => !blank(c)));
  if (!rows.length) return { head: null, rows: 0, codes: new Int32Array(0), strs: [], nums: [] };
  const head = rows[0].slice();
  const w = head.length;
  const strs = [], nums = [], si = new Map(), ni = new Map();
  const code = (v) => {
    if (v == null) return -1;
    if (typeof v === "number") {
      let k = ni.get(v);
      if (k === undefined) { k = nums.length; nums.push(v); ni.set(v, k); }
      return -2 - k;
    }
    const s = String(v); // true/false viram "true"/"false", como a consolidação já os tratava
    let k = si.get(s);
    if (k === undefined) { k = strs.length; strs.push(s); si.set(s, k); }
    return k;
  };
  const codes = new Int32Array((rows.length - 1) * w);
  for (let i = 1; i < rows.length; i++) for (let j = 0; j < w; j++) codes[(i - 1) * w + j] = code(rows[i][j]);
  return { head, rows: rows.length - 1, codes, strs, nums };
}

// O que /api/sheet manda: o tamanho de uma parte em JSON, o JSON, e os códigos como Int32Array.
function decodeTable(buf) {
  const n = new DataView(buf).getUint32(0, true);
  const meta = JSON.parse(new TextDecoder().decode(new Uint8Array(buf, 4, n)));
  const at = 4 + n + ((4 - (n % 4)) % 4);
  const width = meta.head ? meta.head.length : 0;
  const table = { head: meta.head, rows: meta.rows, codes: new Int32Array(buf, at, meta.rows * width), strs: meta.strs || [], nums: meta.nums || [] };
  return { table, date1904: !!meta.date1904, note: meta.note || null };
}

// ---------- a transformação (equivale à função ProcessarArquivo) ----------

function processSheet(t, fileName, date1904, opt) {
  const dec = opt.decimal;
  const msgs = [];
  if (!t.head) throw userErr(`A aba "${opt.sheet}" está vazia.`);

  const head = t.head.map(norm);
  const ix = {};
  for (const k in SRC) ix[k] = head.indexOf(norm(SRC[k]));
  const missing = ["salesDoc", "item", "charNo"].filter((k) => ix[k] < 0).map((k) => SRC[k]);
  if (ix.charVal < 0 && ix.valFrom < 0) missing.push("Characteristic Value ou Val from");
  if (missing.length) throw userErr("Faltam colunas na aba: " + missing.join(", ") + ".");
  const optional = ["material", "charVal", "valFrom"].filter((k) => ix[k] < 0).map((k) => SRC[k]);
  if (optional.length) msgs.push({ level: "warn", text: "Colunas não encontradas (ficam em branco): " + optional.join(", ") + "." });
  // Sem Created On, SOrg. ou Order Quantity (exportações só com Sales Doc., Item, Material e as características),
  // os valores vêm das características do SAP que os trazem; ver fromCharacteristics.
  const derived = ["createdOn", "sorg", "qty"].filter((k) => ix[k] < 0);

  const { codes, strs, nums } = t;
  const w = head.length;
  // Cada código é um valor, então cada conversão é feita uma vez por valor diferente, não uma vez por linha.
  const once = (fn) => {
    const memo = new Map();
    return (c) => {
      let v = memo.get(c);
      if (v === undefined && !memo.has(c)) { v = fn(c >= 0 ? strs[c] : c === -1 ? null : nums[-2 - c]); memo.set(c, v); }
      return v;
    };
  };
  const text = once((v) => textOf(v, dec));
  const valFrom = once((vf) => {
    if (blank(vf)) return "";
    const n = parseNum(vf, dec);
    return n == null ? String(vf).trim() : fmtNum(n, dec);
  });
  const serial = once((v) => toSerial(v, date1904));
  const keyOf = once((v) => keyNum(v, dec));
  const qty = once((v) => qtyOf(v, dec));
  // Posição de cada coluna na linha, ou -1 sem a coluna (e então o código lido é -1, vazio).
  const cNo = ix.charNo, cVal = ix.charVal, cFrom = ix.valFrom;
  const keyCols = Int32Array.from(["salesDoc", "item", "createdOn", "sorg", "material", "qty"], (k) => ix[k]);
  const at = (base, c) => (c < 0 ? -1 : codes[base + c]);
  const last = new Int32Array(keyCols.length);

  const groups = new Map();
  const chars = [];
  const seen = new Set();
  const all = opt.repeated === "all";
  // Só conta repetição de característica que vai para a tabela: listas como CC_SDCOM_VKOND ficam de fora de qualquer jeito.
  const wanted = opt.extras || !opt.columns ? null : new Set(opt.columns);
  const examples = [];
  let badDates = 0, repeats = 0;
  let g = null, badDate = false;

  for (let i = 0, base = 0; i < t.rows; i++, base += w) {
    const code = text(at(base, cNo));
    if (!code) continue; // Filtered Rows: sem "Internal char no."

    // Final value: Characteristic Value; se vazio, Val from em texto; se os dois vazios, "".
    let fin = text(at(base, cVal));
    if (!fin) fin = valFrom(at(base, cFrom));

    // As linhas de um item vêm juntas: com as mesmas células de Sales Doc., Item... da linha anterior, é o mesmo item.
    let same = g !== null;
    for (let j = 0; same && j < keyCols.length; j++) same = at(base, keyCols[j]) === last[j];
    if (!same) {
      for (let j = 0; j < keyCols.length; j++) last[j] = at(base, keyCols[j]);
      let co = serial(last[2]);
      badDate = co === undefined;
      if (badDate) co = null;
      const sd = keyOf(last[0]), it = keyOf(last[1]), so = text(last[3]), ma = text(last[4]), qt = qty(last[5]);
      // Pivot: uma linha por item da ordem, agrupando só pelas colunas que vão para o resultado.
      const key = JSON.stringify([sd, it, co, so, ma, qt]);
      g = groups.get(key);
      if (!g) {
        g = { "Sales Doc.": sd, "Item": it, "Created On": co, "Arquivo Origem": fileName, "SOrg.": so, "Material": ma, "Order Quantity": qt, c: new Map() };
        groups.set(key, g);
      }
    }
    if (badDate) badDates++;
    if (!seen.has(code)) { seen.add(code); chars.push(code); }
    // A mesma característica de novo no mesmo item: a consulta ficava com o primeiro valor (List.First).
    // Com "Todos", os valores diferentes ficam juntos na célula.
    const prev = g.c.get(code);
    if (prev === undefined || prev === "") g.c.set(code, fin);
    else if (fin !== "" && !prev.split(" | ").includes(fin)) {
      const counted = !wanted || wanted.has(code);
      if (counted) repeats++;
      if (counted && examples.length < 2) examples.push(`Sales Doc. ${g["Sales Doc."]}, item ${g["Item"]}, ${code}: "${prev.split(" | ")[0]}" e "${fin}"`);
      if (all) g.c.set(code, prev + " | " + fin);
    }
  }

  if (badDates) msgs.push({ level: "warn", text: badDates === 1
    ? '1 linha com "Created On" que não é uma data. A data ficou em branco.'
    : `${badDates} linhas com "Created On" que não é uma data. As datas ficaram em branco.` });
  if (repeats) {
    const n = repeats.toLocaleString("pt-BR");
    const ex = ` Exemplo: ${examples.join("; ")}.`;
    msgs.push({ level: "info", text: all
      ? `${n} ${repeats === 1 ? "vez" : "vezes"} a mesma característica veio de novo no mesmo item com outro valor. Os valores ficaram juntos na célula, separados por " | ".${ex}`
      : `${n} ${repeats === 1 ? "valor ficou" : "valores ficaram"} de fora: a mesma característica vem mais de uma vez no mesmo item, com valores diferentes, e fica o primeiro (a consulta do Power Query fazia igual).${ex} Para ver todos os valores, mude em Ajustes > Característica repetida.` });
  }
  if (!groups.size) msgs.push({ level: "warn", text: 'Nenhuma linha com "Internal char no." preenchido.' });
  const rows = [...groups.values()];
  if (derived.length && rows.length) {
    const none = fromCharacteristics(rows, derived, dec);
    const names = derived.map((k) => SRC[k]);
    const left = derived.filter((k) => none[k]).map((k) => `${none[k].toLocaleString("pt-BR")} sem ${SRC[k]}`);
    msgs.push({ level: "info", text: `O arquivo não tem ${names.length === 1 ? "a coluna" : "as colunas"} ${names.join(", ")}: ${names.length === 1 ? "o valor veio" : "os valores vieram"} das características do SAP (data e organização de vendas do pedido, quantidade do item).` +
      (left.length ? ` Ficaram em branco os itens sem essas características no SAP: ${left.join(", ")}.` : "") });
  }
  return { rows, chars, msgs };
}

// Onde estão, nas características, os dados das colunas que algumas exportações não trazem. A data e a organização
// de vendas são do pedido (VBAK): valem para todos os itens do mesmo Sales Doc. Conferido com os meses que têm as
// colunas: SOrg. e Order Quantity iguais em todos os itens; Created On igual em 99%, fora itens incluídos no pedido
// depois, quando o SAP não traz a data do pedido.
const FROM_CHARS = {
  createdOn: { order: ["CC_VBAK_ERDAT", "CC_VBAK_AUDAT"], items: ["CC_VBAP_ERDAT", "RD_MOD_REF_VBAP_ERDAT"] },
  sorg: { order: ["CC_VBAK_VKORG", "RD_MOD_REF_VBAK_VKORG"] },
  qty: { item: ["CC_VBAP_KWMENG", "RD_VBAP_KWMENG", "RD_MOD_REF_VBAP_KWMENG", "RD_MOD_NREF_VBAP_KWMENG"] }
};

// "20260629" (como o SAP grava ERDAT) ou uma data escrita, como número de data do Excel.
function ymdSerial(v) {
  if (v == null || v === "") return null;
  let s = String(v).trim();
  // Como texto, o SAP às vezes manda o número em notação científica: "2,0260810000000000E+07".
  if (/^-?\d+([.,]\d+)?e[+-]?\d+$/i.test(s)) { const n = parseNum(s, ","); if (n != null) s = String(Math.round(n)); }
  const m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  const n = m ? ymdToSerial(+m[1], +m[2], +m[3]) : toSerial(s, false);
  return n == null ? null : n;
}

// Preenche Created On, SOrg. e Order Quantity (os que faltam, em keys) a partir das características de cada item:
// primeiro as do próprio item, depois as de outro item do mesmo pedido; a data, por último, a do item mais antigo
// do pedido, e a organização de vendas, a mais comum do arquivo. Devolve quantos itens ficaram sem cada uma.
function fromCharacteristics(rows, keys, dec) {
  const first = (g, codes) => { for (const c of codes) { const v = g.c.get(c); if (v) return v; } return null; };
  const orders = new Map();
  for (const g of rows) {
    const k = String(g["Sales Doc."]);
    if (!orders.has(k)) orders.set(k, []);
    orders.get(k).push(g);
  }
  const ofOrder = (g, codes) => first(g, codes) ?? orders.get(String(g["Sales Doc."])).map((o) => first(o, codes)).find(Boolean) ?? null;
  const none = { createdOn: 0, sorg: 0, qty: 0 };
  let common = null;
  if (keys.includes("sorg")) {
    const count = new Map();
    for (const g of rows) { const v = first(g, FROM_CHARS.sorg.order); if (v) count.set(v, (count.get(v) || 0) + 1); }
    for (const [v, n] of count) if (common === null || n > count.get(common)) common = v;
  }
  for (const g of rows) {
    if (keys.includes("createdOn")) {
      let co = null;
      for (const code of FROM_CHARS.createdOn.order) if (co == null) co = ymdSerial(ofOrder(g, [code]));
      if (co == null) {
        for (const o of orders.get(String(g["Sales Doc."]))) {
          const d = ymdSerial(first(o, FROM_CHARS.createdOn.items));
          if (d != null && (co == null || d < co)) co = d;
        }
      }
      g["Created On"] = co;
      if (co == null) none.createdOn++;
    }
    if (keys.includes("sorg")) {
      g["SOrg."] = ofOrder(g, FROM_CHARS.sorg.order) ?? common;
      if (g["SOrg."] == null) none.sorg++;
    }
    if (keys.includes("qty")) {
      const q = first(g, FROM_CHARS.qty.item);
      g["Order Quantity"] = q == null ? null : qtyOf(q, dec);
      if (g["Order Quantity"] == null) none.qty++;
    }
  }
  return none;
}

// ---------- listas BoQ (Sales BoQ List .xlsm) ----------
// A lista já vem organizada, um item por linha: só é preciso achar as colunas pelo nome (a linha do cabeçalho tem
// "SAP POS Number") e os dados do pedido no alto da aba (o valor fica na célula à direita do nome).

const BOQ_SHEET = "BoQ";
const BOQ_BASE = { item: "SAP POS Number", material: "SAP Material Number", qty: "Qty of Modules" };
// Característica do SAP <- coluna da lista; x1000 nas potências, que a lista dá em kW e o SAP em W (0,035 -> 35).
const BOQ_CHARS = [
  ["AT_MCP2_CTR_CRD_TYP", "Control Card Abbreviation"],
  ["AT_MCP2_PIT_M", "Pitch (P)"],
  ["AT_MCP2_RD_POW_M", "Motor Power (Main Drive)", 1000],
  ["AT_MCP2_MOT_POW_M", "Motor Power (Motor Type 2)", 1000],
  ["AT_MCP2_FKT_ANG", "Function Angle"],
  ["AT_MCP2_GEA_01_RAT", "Gear Ratio (Main Drive)"],
  ["AT_MCP2_BTF_LEN_M", "Between Frames (BF)"],
  ["AT_MCP2_RD_VOT", "Motor Voltage (Main Drive)"],
  ["CC_VBAP_MATNR", BOQ_BASE.material],
  ["AT_MCP2_RD_INT_TYP", "Electrical Interfaces"],
  ["AT_MCP2_SEN_SPLR_01", "Sensor Supplier"],
  ["AT_MCP2_BLT_TYP", "Belt Type"],
  ["CC_VBAP_KWMENG", BOQ_BASE.qty],
  ["AT_MCP2_MOD_LEN_M", "Module Length (ML)"]
];
// De onde vem, numa lista BoQ, cada coluna do consolidado (para os Ajustes mostrarem).
const BOQ_SOURCES = { "Item": BOQ_BASE.item, "Material": BOQ_BASE.material, "Order Quantity": BOQ_BASE.qty, "Created On": "Order Date",
  "Sales Doc.": "SU Order No", ...Object.fromEntries(BOQ_CHARS.map(([code, name]) => [code, name])), [LENGTH]: "soma de Module Length (ML)" };

// Nome de coluna ou rótulo como é comparado: sem unidade entre colchetes, sem ":", espaços simples, minúsculas.
const boqName = (v) => String(v ?? "").replace(/\[[^\]]*\]|:/g, " ").replace(/\s+/g, " ").trim().toLowerCase();

// rows: a aba como o programa manda (grid.go), uma lista por linha a partir da linha 1.
function processBoq(grid, fileName, opt) {
  const dec = opt.decimal;
  const msgs = [];
  const rows = grid.rows || [];
  const headAt = rows.findIndex((r, i) => i < 40 && (r || []).some((v) => boqName(v) === boqName(BOQ_BASE.item)));
  if (headAt < 0) throw userErr(`A aba ${grid.sheet || BOQ_SHEET} não tem a coluna "${BOQ_BASE.item}" nas primeiras linhas. Não parece uma lista BoQ.`);
  const head = rows[headAt].map(boqName);
  const col = (name) => {
    const n = boqName(name);
    const exact = head.indexOf(n);
    return exact >= 0 ? exact : head.findIndex((h) => h.startsWith(n + " ") || h.startsWith(n + "("));
  };
  // O valor de um rótulo do alto da aba: a célula à direita dele.
  const labelIn = (list, labels) => {
    for (const r of list) {
      for (let j = 0; j < (r || []).length; j++) {
        const h = boqName(r[j]);
        if (h && labels.some((l) => h === l || h.startsWith(l + " "))) {
          const v = r[j + 1];
          if (!blank(v)) return v;
        }
      }
    }
    return null;
  };
  const top = (...labels) => labelIn(rows.slice(0, headAt), labels);
  // A aba lida e por quê (o programa escolhe: a protegida, senão a BoQ_Grouped).
  const WHY = { protegida: "a aba protegida (com cadeado)", agrupada: "a BoQ_Grouped", BoQ: "não há aba protegida nem BoQ_Grouped" };
  if (grid.reason) msgs.push({ level: "info", text: `Lida a aba "${grid.sheet}": ${WHY[grid.reason] || grid.reason}.` });
  const dateOf = (v) => {
    if (blank(v)) return null;
    const n = toSerial(v, !!grid.date1904);
    return n == null ? null : n;
  };
  // A Order Date vale para todas as linhas. Sem ela na aba lida, a de outra aba do arquivo (o alto de cada uma).
  let created = dateOf(top("order date"));
  if (created === null && grid.tops) {
    for (const t of grid.tops) {
      created = dateOf(labelIn(t.rows, ["order date"]));
      if (created !== null) { msgs.push({ level: "info", text: `A Order Date (${serialToText(created)}) veio da aba "${t.sheet}".` }); break; }
    }
  }
  if (created === null) {
    const updated = dateOf(top("updated"));
    if (updated !== null) {
      created = updated;
      msgs.push({ level: "warn", text: `Sem a data em "Order Date" (célula ao lado, na coluna M): Created On ficou com a data de "Updated" (${serialToText(updated)}).` });
    } else {
      msgs.push({ level: "warn", text: 'Sem data em "Order Date" nem em "Updated": Created On ficou em branco.' });
    }
  }
  const doc = keyNum(top("su order no") ?? top("ordernumber"), dec);
  if (doc == null) msgs.push({ level: "info", text: "Sem o número do pedido (SU Order No ou Ordernumber): Sales Doc. fica em branco, e cada item é reconhecido pela lista (o nome do arquivo sem a revisão) e pelo SAP POS Number." });

  const cItem = col(BOQ_BASE.item), cMat = col(BOQ_BASE.material), cQty = col(BOQ_BASE.qty), cLen = col("Module Length (ML)");
  const chars = BOQ_CHARS.map(([code, name, mult]) => ({ code, at: col(name), mult }));
  const missing = [[BOQ_BASE.material, cMat], [BOQ_BASE.qty, cQty], ...BOQ_CHARS.map(([, name], i) => [name, chars[i].at])]
    .filter(([, at]) => at < 0).map(([name]) => name);
  if (missing.length) msgs.push({ level: "warn", text: "Colunas não encontradas na lista (ficam em branco): " + [...new Set(missing)].join(", ") + "." });

  // As outras colunas da lista também vêm, com o nome da lista ("System Type", "Conveyor Speed (v)"): a lista de
  // colunas das listas BoQ (Ajustes) escolhe quais vão para o consolidado. As que já viram colunas do SAP não se repetem.
  const mappedAt = new Set([cItem, cMat, cQty, ...chars.map((c) => c.at)]);
  const taken = new Set([...BASE_COLS, ...BOQ_CHARS.map(([code]) => code), LENGTH].map(canon));
  const others = [];
  const names = new Set();
  rows[headAt].forEach((h, j) => {
    const name = String(h ?? "").replace(/\s+/g, " ").trim();
    if (!name || mappedAt.has(j) || taken.has(canon(name)) || names.has(boqName(name))) return;
    names.add(boqName(name));
    others.push({ at: j, name });
  });

  const rev = boqRev(fileName);
  const out = [];
  const used = new Set();
  // Um SAP POS Number em várias linhas (na BoQ_Grouped, o primeiro com a quantidade e os outros com 0; na BoQ, uma
  // linha por posição do layout): fica uma linha só, com a quantidade somada e o resto da primeira que tem.
  const byItem = new Map();
  let repeated = 0;
  for (let i = headAt + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const item = keyNum(r[cItem], dec);
    if (item == null) continue;
    const qty = cQty < 0 ? null : qtyOf(r[cQty], dec);
    const ml = cLen < 0 || blank(r[cLen]) ? null : parseNum(r[cLen], dec);
    const prev = byItem.get(String(item));
    if (prev) {
      repeated++;
      if (typeof qty === "number") prev["Order Quantity"] = (typeof prev["Order Quantity"] === "number" ? prev["Order Quantity"] : 0) + qty;
      if (prev.Material == null && cMat >= 0) prev.Material = textOf(r[cMat], dec);
    }
    const g = prev || { "Sales Doc.": doc, "Item": item, "Created On": created, "Arquivo Origem": fileName, "SOrg.": null,
      "Material": cMat < 0 ? null : textOf(r[cMat], dec), "Order Quantity": qty, c: new Map(), rev };
    for (const ch of chars) {
      if (ch.at < 0 || blank(r[ch.at]) || g.c.has(ch.code)) continue;
      let v = r[ch.at];
      if (ch.mult) { const n = parseNum(v, dec); if (n != null) v = n * ch.mult; }
      g.c.set(ch.code, textOf(v, dec));
      used.add(ch.code);
    }
    for (const o of others) {
      if (blank(r[o.at]) || g.c.has(o.name)) continue;
      g.c.set(o.name, textOf(r[o.at], dec));
      used.add(o.name);
    }
    if (ml != null) g.len = (g.len || 0) + ml;
    if (!prev) { byItem.set(String(item), g); out.push(g); }
  }
  // Length em metros: a soma da coluna Module Length (ML) de cada posição (a lista dá em mm) ÷ 1000.
  for (const g of out) if (g.len != null) { g.c.set(LENGTH, Number((g.len / 1000).toPrecision(15))); used.add(LENGTH); }
  // CC_VBAP_KWMENG é a mesma quantidade (Qty of Modules): fica com a soma também.
  for (const g of out) if (g.c.has("CC_VBAP_KWMENG") && g["Order Quantity"] != null) g.c.set("CC_VBAP_KWMENG", textOf(g["Order Quantity"], dec));
  if (repeated) msgs.push({ level: "info", text: `${repeated.toLocaleString("pt-BR")} ${repeated === 1 ? "linha repete" : "linhas repetem"} um SAP POS Number de outra linha da aba: cada posição fica numa linha só, com a Qty of Modules somada.` });
  if (!out.length) msgs.push({ level: "warn", text: `Nenhuma linha com "${BOQ_BASE.item}" preenchido.` });
  return { rows: out, chars: [...chars.map((c) => c.code), LENGTH, ...others.map((o) => o.name)].filter((c) => used.has(c)), msgs };
}

// Junta todos os arquivos e aplica a ordem de colunas (Combinado + Reordered Columns). Um item (rowKey) fica numa
// linha só: se veio em mais de um arquivo, vale a linha da revisão mais nova da lista BoQ (no SAP, a primeira), e o
// que ela não tem vem das outras.
function combine(parts, s, kind) {
  const rows = [];
  const at = new Map();
  const isBlank = (v) => v == null || v === "";
  let merged = 0;
  const revisions = new Map(); // lista BoQ -> arquivos
  for (const p of parts) for (const r of p.rows) {
    const k = rowKey(r);
    if (r.rev !== undefined) {
      const list = boqList(r["Arquivo Origem"]);
      if (!revisions.has(list)) revisions.set(list, new Set());
      revisions.get(list).add(r["Arquivo Origem"]);
    }
    const i = k ? at.get(k) : undefined;
    if (i === undefined) { if (k) at.set(k, rows.length); rows.push(r); continue; }
    // Revisões de uma lista BoQ têm a sua própria nota, abaixo.
    if (r.rev === undefined || rows[i]["Arquivo Origem"] === r["Arquivo Origem"]) merged++;
    let win = rows[i], lose = r;
    if ((r.rev || 0) > (win.rev || 0)) { win = r; lose = rows[i]; rows[i] = r; }
    for (const c of BASE_COLS) if (isBlank(win[c]) && !isBlank(lose[c])) win[c] = lose[c];
    for (const [c, v] of lose.c) if (isBlank(win.c.get(c)) && !isBlank(v)) win.c.set(c, v);
  }

  const charOrder = [];
  const seen = new Set();
  for (const p of parts) for (const c of p.chars) if (!seen.has(c)) { seen.add(c); charOrder.push(c); }
  const existing = new Set([...BASE_COLS, ...charOrder]);
  if (!kind) kind = parts.some((p) => p.rows.some((r) => r.rev !== undefined)) ? "boq" : "sap";
  const { columns, extras: all } = columnsOf(s, kind);
  const list = kind === "boq" ? withLength(columns) : columns;
  const listed = new Set(list);
  const cols = list.filter((c) => existing.has(c));
  const extras = charOrder.filter((c) => !listed.has(c) && !BASE_COLS.includes(c));
  if (all) cols.push(...extras);
  const notes = [];
  if (merged) notes.push(`${merged.toLocaleString("pt-BR")} ${merged === 1 ? "linha era de um item que já veio" : "linhas eram de itens que já vieram"} em outra linha ou outro arquivo (mesmo Sales Doc. e Item) e ${merged === 1 ? "foi juntada" : "foram juntadas"} a ela: cada item fica numa linha só, e o que uma linha não tinha veio da outra.`);
  for (const files of revisions.values()) {
    if (files.size < 2) continue;
    const names = [...files].sort((a, b) => boqRev(b) - boqRev(a));
    notes.push(`A lista ${names[0]} está em ${files.size} revisões na pasta. Vale a mais nova (${names[0]}); as outras (${names.slice(1).join(", ")}) só completam o que ela não tem.`);
  }
  return { cols, rows, extras, notes, chars: charOrder };
}

const cellValue = (row, col) => (BASE_COLS.includes(col) ? row[col] : row.c.get(col)) ?? null;

function displayValue(row, col, dec) {
  const v = cellValue(row, col);
  if (v == null) return "";
  if (col === "Created On" && typeof v === "number") return serialToText(v);
  if (typeof v === "number") return fmtNum(v, dec);
  return String(v);
}

// ---------- saída ----------

// A cópia em Excel é montada pelo programa (export.go). A tela manda as colunas e, de cada linha, só as células com
// algo, em pares coluna, valor: com as características fora da lista são 1.700 colunas, quase todas vazias.
function exportTable(res) {
  const at = new Map(res.cols.map((c, i) => [c, i]));
  const base = BASE_COLS.filter((c) => at.has(c));
  const rows = res.rows.map((r) => {
    const out = [];
    for (const c of base) if (r[c] != null && r[c] !== "") out.push(at.get(c), r[c]);
    for (const [c, v] of r.c) {
      const i = at.get(c);
      if (i !== undefined && v != null && v !== "") out.push(i, v);
    }
    return out;
  });
  return { cols: res.cols, dateCol: res.cols.indexOf("Created On"), rows };
}

function delimited(res, dec, sep) {
  const q = (v) => (v === "" ? v : /[";\t\r\n]/.test(v) || v.includes(sep) ? '"' + v.replace(/"/g, '""') + '"' : v);
  // Com as características fora da lista são milhões de células, quase todas vazias: o que é de base é visto uma vez.
  const base = res.cols.map((c) => BASE_COLS.includes(c));
  const lines = [res.cols.map(q).join(sep)];
  for (const r of res.rows) {
    const out = new Array(res.cols.length);
    for (let i = 0; i < out.length; i++) {
      const c = res.cols[i];
      out[i] = base[i] || r.c.has(c) ? q(displayValue(r, c, dec)) : "";
    }
    lines.push(out.join(sep));
  }
  return lines.join("\r\n");
}

// ---------- exemplo (dados inventados, gravados como Excel de verdade) ----------

const SAMPLE_HEAD = ["Sales Doc.", "Item", "Created On", "SOrg.", "Material", "Order Quantity", "Internal char no.", "Characteristic Value", "Val from"];
const sampleItem = (sd, it, co, mat, qty, chars) => chars.map(([c, cv, vf]) => [sd, it, co, "BR10", mat, qty, c, cv ?? null, vf ?? null]);
const SAMPLE_FILES = [
  { rel: "Pedidos_2026-01.xlsx", aoa: [SAMPLE_HEAD,
    ...sampleItem(2000154312, 10, 46027, "MCP2-30-1000", 1, [
      ["AT_MCP2_CTR_CRD_TYP", "MCB-200"], ["AT_MCP2_PIT_M", null, 1.2], ["AT_MCP2_RD_POW_M", null, 11],
      ["AT_MCP2_MOT_POW_M", null, 7.5], ["AT_MCP2_FKT_ANG", null, 30], ["AT_MCP2_GEA_01_RAT", "1:24"],
      ["AT_MCP2_BTF_LEN_M", null, 6.8], ["AT_MCP2_RD_VOT", "380 V"], ["AT_MCP2_HND_COL", "Preto"]]),
    ...sampleItem(2000154312, 20, 46027, "MCP2-35-800", 2, [
      ["AT_MCP2_CTR_CRD_TYP", "MCB-200"], ["AT_MCP2_PIT_M", null, 1.1], ["AT_MCP2_MOT_POW_M", null, 5.5],
      ["AT_MCP2_FKT_ANG", null, 35], ["AT_MCP2_RD_VOT", "380 V"], ["AT_MCP2_BLT_TYP", "Lisa"]]),
    [2000154312, 30, 46027, "BR10", "MCP2-35-800", 1, null, "linha sem característica", null],
    ...sampleItem("2000154398", 10, "12/01/2026", "MCP2-30-1000", 1, [
      ["AT_MCP2_CTR_CRD_TYP", "MCB-300"], ["AT_MCP2_PIT_M", null, 1.3], ["AT_MCP2_RD_POW_M", null, 15],
      ["AT_MCP2_MOT_POW_M", null, 11], ["AT_MCP2_FKT_ANG", null, 30], ["AT_MCP2_GEA_01_RAT", "1:28"],
      ["AT_MCP2_RD_VOT", "440 V"], ["AT_MCP2_HND_COL", "Inox"]])
  ] },
  { rel: "fevereiro/Pedidos_2026-02.xlsx", aoa: [SAMPLE_HEAD,
    ...sampleItem("2000155020", 10, "03.02.2026", "MCP2-30-1200", 1, [
      ["AT_MCP2_CTR_CRD_TYP", "MCB-300"], ["AT_MCP2_PIT_M", null, 1.25], ["AT_MCP2_RD_POW_M", null, 18.5],
      ["AT_MCP2_MOT_POW_M", null, 15], ["AT_MCP2_FKT_ANG", null, 30], ["AT_MCP2_BTF_LEN_M", null, 7.2],
      ["AT_MCP2_RD_VOT", "380 V"], ["AT_MCP2_SEN_SPLR_01", "Fornecedor A"], ["AT_MCP2_MOD_LEN_M", null, 2.4]])
  ] },
  { rel: "fevereiro/~$Pedidos_2026-02.xlsx", temp: true }
];

// Duas revisões de uma lista BoQ inventada, como o programa manda a aba (linha 1 em diante).
const sampleBoq = (date, rows) => [
  [null, null, null, null, null, "Updated", 46261],
  ["Offer-Number / Opportunity ID", null, "Opportunity ID Revision", null, "Ordernumber:", null, "Customer:", null, null, null, "Incoterm:", "Order Date:", date],
  ["Layout-Drawing-Number:", null, null, null, null, null, null, null, null, null, null, "Delivery Date:", null, null, "SU Order No: führende SAP-Nr.:"],
  [],
  ["Layout Position Number", "SAP POS Number", "SAP Material Number", "Area Code", "Product Code", "Qty of Modules", "System Type", "Conveyor Type", "Module Length (ML)", "Zone Length (ZL)", "Qty of Zones", "Pitch (P)", "Between Frames (BF)", "Belt Type", "Function Angle", "Motor Power (Main Drive)", "Motor Voltage (Main Drive)", "Gear Ratio (Main Drive)", "Motor Power (Motor Type 2)", "Control Card Abbreviation", "Electrical Interfaces", "Sensor Supplier"],
  [null, null, null, null, null, null, null, null, " [mm]", " [mm]", null, " [mm]", " [mm]", null, " [°]", " [kW]", "[V]", null, "[kW]"],
  ...rows
];
const SAMPLE_BOQ = [
  { rel: "Projeto_Exemplo_Sales_BoQ_List_R15_REV01.xlsm", grid: sampleBoq("05/10/2026", [
    ["CC-0100", 10, "AT-RM8310-E2", null, null, 1, "R24V", "Straight", 780, null, null, 60, 420, "PolyV", null, 0.035, 24, 42, null, "MC", "AI", "Sick"],
    ["CC-0110", 20, "AT-RM8340-E1", null, null, 2, "R24V", "Skewed", 1110, null, null, 60, 420, "ORing", 15.2, 0.035, 24, 42, null, "", "AI", "Sick"]
  ]) },
  { rel: "Projeto_Exemplo_Sales_BoQ_List_R15_REV02.xlsm", grid: sampleBoq("05/10/2026", [
    ["CC-0100", 10, "AT-RM8310-E2", null, null, 1, "R24V", "Straight", 900, null, null, 60, 420, "PolyV", null, 0.035, 24, 42, null, "MC", "AI", "Sick"],
    ["CC-0110", 20, "AT-RM8340-E1", null, null, 2, "R24V", "Skewed", 1110, null, null, 60, 420, "ORing", 15.2, 0.035, 24, 42, null, "MC", "AI", "Sick"],
    ["SUP-01", 30, "1111807", null, null, 12, "Support", null, null, null, null, null, null, null, null, null, null, null, null, null, null, null]
  ]) }
];

function sampleBytes(XLSX, aoa) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), "Data");
  return new Uint8Array(XLSX.write(wb, { bookType: "xlsx", type: "array" }));
}

const api = {
  DEFAULT_COLUMNS, BASE_COLS, NUM_COLS, SAMPLE_FILES, SAMPLE_BOQ, BOQ_SHEET, BOQ_SOURCES, defaultSettings, columnsOf, canon, cleanColumns, withLength, LENGTH,
  fmtNum, parseNum, toSerial, serialToText, readWorkbook, readError, tableFromAoa, decodeTable, processSheet, processBoq,
  combine, keyPart, rowKey, boqList, boqRev, cellValue, displayValue, exportTable, delimited, sampleBytes
};
root.CBA = api;
if (typeof module === "object" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
