// Teste de ponta a ponta: o programa (go build, a versão de desenvolvimento de main_other.go) servindo a tela e um
// Chromium usando o app como a pessoa usa, com arquivos de verdade numa pasta temporária.
//   node e2e/app.e2e.js            (precisa de Go e do pacote playwright)
//   KEEP=1 node e2e/app.e2e.js     (não apaga a pasta temporária, para olhar a planilha e a captura de tela)
"use strict";
const { chromium } = require("playwright");
const { execFileSync, spawn } = require("child_process");
const crypto = require("crypto");
const fs = require("fs");
const os = require("os");
const path = require("path");
const XLSX = require(path.join(__dirname, "..", "ui", "xlsx.full.min.js"));

const root = path.join(__dirname, "..");
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "cba-e2e-"));
const dir = (name) => { const d = path.join(tmp, name); fs.mkdirSync(d, { recursive: true }); return d; };
const sapDir = dir("DadosCBA"), boqDir = dir("Listas BoQ"), out = dir("saida");
const planilha = path.join(out, "Consolidado_CBA.xlsx"), planilhaBoq = path.join(out, "Consolidado_BoQ.xlsx");

let failed = 0, passed = 0;
function check(name, ok, detail) {
  if (ok) { passed++; console.log("ok   " + name); }
  else { failed++; console.log("FAIL " + name + (detail === undefined ? "" : "\n     " + JSON.stringify(detail))); }
}

// ---------- arquivos ----------

// protect: as abas com cadeado (Revisão > Proteger Planilha).
function book(file, sheets, bookType = "xlsx", protect = []) {
  const wb = XLSX.utils.book_new();
  for (const [name, aoa] of Object.entries(sheets)) {
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    if (protect.includes(name)) ws["!protect"] = { password: "x" };
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  fs.writeFileSync(file, XLSX.write(wb, { bookType, type: "buffer" })); // o pacote da tela não tem acesso ao disco
}

const HEAD = ["Sales Doc.", "Item", "Created On", "SOrg.", "Material", "Order Quantity", "Internal char no.", "Characteristic Value", "Val from"];
const item = (doc, it, date, mat, qty, chars) => chars.map(([c, cv, vf]) => [doc, it, date, "BR10", mat, qty, c, cv ?? null, vf ?? null]);
function sapFiles() {
  book(path.join(sapDir, "BR10_06.xlsx"), { Data: [HEAD,
    ...item(4711, 10, 46200, "MCP2-30", 2, [["AT_MCP2_MOD_LEN_M", null, 1000], ["AT_MCP2_PIT_M", null, 60]]),
    ...item(4711, 20, 46200, "MCP2-35", 1, [["AT_MCP2_MOD_LEN_M", null, 1500], ["AT_MCP2_BLT_TYP", "PolyV"]]),
    ...item(900, 10, 46205, "AT-RM8310-E2", 1, [["AT_MCP2_MOD_LEN_M", null, 1200], ["AT_MCP2_PIT_M", null, 72]])
  ] });
  // Exportação sem Created On, SOrg. e Order Quantity: vêm das características.
  book(path.join(sapDir, "EXPORT_20260924.xlsx"), { Data: [["Sales Doc.", "Item", "Material", "Internal char no.", "Characteristic Value", "Val from"],
    [700, 10, "MCP2-30", "CC_VBAK_ERDAT", null, "2,0260814000000000E+07"],
    [700, 10, "MCP2-30", "CC_VBAK_VKORG", "BR10", null],
    [700, 10, "MCP2-30", "CC_VBAP_KWMENG", null, 3],
    [700, 10, "MCP2-30", "AT_MCP2_MOD_LEN_M", null, 500]
  ] });
}

const BOQ_HEAD = ["Layout Position Number", "SAP POS Number", "SAP Material \nNumber", "Qty of Modules", "Module Length (ML)", "Pitch (P)",
  "Between Frames (BF)", "Belt Type", "Function Angle", "Motor Power (Main Drive)", "Motor Voltage (Main Drive)", "Gear Ratio (Main Drive)",
  "Motor Power (Motor Type 2)", "Control Card\nAbbreviation", "Electrical Interfaces", "Sensor Supplier", "System Type"];
const conveyor = (pos, mat, qty, len) => ["CC-" + pos, pos, mat, qty, len, 60, 420, "PolyV", null, 0.035, 24, 42, null, "MC", "AI", "Sick", "R24V"];
const boqSheet = ({ date, su, order }, items) => [
  ["#VALUE!", null, null, null, null, "Updated", 46261],
  ["Offer-Number /\nOpportunity ID", null, "Opportunity ID Revision", null, "Ordernumber:", order ?? null, "Customer:", null, null, null, "Incoterm: ↓", "Order Date:", date ?? null],
  ["Layout-Drawing-Number:", null, null, null, null, null, null, null, null, null, null, "Delivery Date:", null, null, "SU Order No: \nführende SAP-Nr.:", su ?? null],
  [],
  BOQ_HEAD,
  [null, null, null, null, " [mm]", " [mm]", " [mm]", null, " [°]", " [kW]", "[V]", null, "[kW]"],
  ...items
];
// Como as listas de hoje: a aba BoQ com cadeado e uma Sheet1 vazia.
function boqFile(name, top, items) {
  book(path.join(boqDir, name), { BoQ: boqSheet(top, items), Sheet1: [[]] }, "xlsm", ["BoQ"]);
}
function boqFiles() {
  boqFile("Obra_Sales_BoQ_List_R15_REV01.xlsm", { date: "7/2/2026" }, [conveyor(10, "AT-RM8310-E2", 1, 780), conveyor(20, "AT-RM8340-E1", 2, 660)]);
  boqFile("Obra_Sales_BoQ_List_R15_REV02.xlsm", { date: 46240 }, [conveyor(10, "AT-RM8310-E2", 1, 900)]);
  boqFile("Pedido_Sales_BoQ_List_R15_REV01.xlsm", { date: 46230, su: 900 }, [conveyor(10, "AT-RM8310-E2", 1, 780), ["SUP", 20, 1111807, 12]]);
}

// A planilha como o Excel a vê: o cabeçalho e cada linha por nome de coluna.
function readPlanilha(file = planilha) {
  const wb = XLSX.read(fs.readFileSync(file));
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false, defval: "" });
  const head = aoa[0];
  const rows = aoa.slice(1).map((r) => Object.fromEntries(head.map((h, i) => [h, r[i]])));
  const key = (r) => `${r["Sales Doc."] || "boq:" + r["Arquivo Origem"].replace(/_REV\d+\.xlsm$/, "")}|${r.Item}`;
  return { head, rows, by: Object.fromEntries(rows.map((r) => [key(r), r])), keys: rows.map(key) };
}

// Um PDF salvo pelo app: começa com %PDF e tem páginas.
function pdfOk(file) {
  if (!fs.existsSync(file)) return false;
  const b = fs.readFileSync(file);
  return b.slice(0, 5).toString() === "%PDF-" && /\/Type \/Page\b/.test(b.toString("latin1"));
}

// ---------- o app ----------

async function main() {
  const exe = path.join(tmp, "cba-dev");
  execFileSync("go", ["build", "-o", exe, "."], { cwd: root, stdio: "inherit" });
  sapFiles();
  boqFiles();
  const server = spawn(exe, ["-addr", "127.0.0.1:0", "-config", path.join(tmp, "config.json"), "-out", out], { stdio: ["ignore", "pipe", "inherit"] });
  const url = await new Promise((resolve, reject) => {
    server.stdout.once("data", (d) => resolve(String(d).trim().split("\n")[0]));
    server.once("exit", (code) => reject(new Error("o programa parou: " + code)));
  });
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1360, height: 860 } });
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
  const idle = () => page.waitForFunction(() => window.cbaModel && !window.cbaModel.busy && window.cbaModel.phase !== "start");
  const model = (fn) => page.evaluate(fn);
  const primary = () => page.textContent("#primary");
  const toast = async () => { await page.waitForSelector("#toast:not([hidden])"); return page.textContent("#toast"); };
  const gravar = async () => {
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#primary");
    const t = await toast();
    await idle();
    return t;
  };
  const openFolder = async (p) => { await page.fill("#path-input", p); await page.press("#path-input", "Enter"); await idle(); };

  try {
    await page.goto(url);
    await idle();
    check("abre sem pasta, na leitura do SAP", await page.isVisible("#empty") && await page.getAttribute('[data-kind="sap"]', "aria-checked") === "true");

    // 0. O exemplo nas duas abas.
    await page.click('#empty [data-action="sample"]');
    await idle();
    check("exemplo do SAP, sem a coluna Length", (await model(() => window.cbaModel.result.rows.length)) === 4 && !(await page.textContent("#grid thead")).includes("Length"));
    await page.click('[data-kind="boq"]');
    await idle();
    check("aba BoQ sem pasta ainda", await page.isVisible("#empty"));
    check("aba BoQ explica a pasta das listas", (await page.textContent("#empty-intro")).includes("listas BoQ"));
    await page.click('#empty [data-action="sample"]');
    await idle();
    const sample = await model(() => window.cbaModel.result.rows.map((r) => r.c.get("Module Length (ML)") || "").join());
    check("exemplo das listas BoQ: 3 itens, revisões juntas", sample === "900,1110,", sample);
    await page.click('[data-kind="sap"]');
    await idle();
    await page.click('[data-kind="boq"]');
    await idle();

    // 1. Listas BoQ: duas revisões da mesma obra e um pedido com o número do SAP.
    await openFolder(boqDir);
    const boq = await model(() => window.cbaModel.result.rows.map((r) => [r["Sales Doc."], r.Item, r["Arquivo Origem"], r.c.get("Module Length (ML)")]));
    check("lê as 3 listas e junta as revisões: 4 itens", boq.length === 4, boq);
    check("item da obra vem da REV02", JSON.stringify(boq[0]) === JSON.stringify([null, 10, "Obra_Sales_BoQ_List_R15_REV02.xlsm", 900]), boq[0]);
    const head = await page.textContent("#grid thead");
    check("as colunas da linha 5 da lista, com o nome da lista", head.includes("System Type") && head.includes("Module Length (ML)") && head.includes("SAP Material Number") &&
      !head.includes("AT_MCP2") && !head.includes("Length (m)"), head);
    const notes = await page.textContent("#issues-list");
    check("avisa das revisões", notes.includes("está em 2 revisões na pasta. Vale a mais nova (Obra_Sales_BoQ_List_R15_REV02.xlsm)"), notes);
    check("avisa do Sales Doc. em branco", notes.includes("Sales Doc. fica em branco"), notes);
    // Ajustes: só as colunas que os arquivos da aba trazem, todas marcadas. Desmarcar Pitch (P) tira da tabela.
    await page.keyboard.press("Control+,");
    await page.waitForSelector("#settings:not([hidden])");
    check("Ajustes abre na lista do processo aberto", (await page.getAttribute('#cols-kind [data-cols-kind="boq"]', "aria-checked")) === "true");
    const boqList = await page.$$eval("#col-list input[data-col]", (els) => els.map((e) => [e.dataset.col, e.checked]));
    check("Ajustes: todas as colunas lidas das listas, todas marcadas", boqList.length === 21 && boqList.every(([, on]) => on) &&
      boqList.some(([c]) => c === "System Type") && !boqList.some(([c]) => /^AT_|^CC_|^Length$|^SOrg\.$|^Material$/.test(c)), boqList);
    await page.uncheck('#col-list input[data-col="Pitch (P)"]');
    await idle();
    check("Sales Doc. e Item não se desmarcam", await page.isDisabled('#col-list input[data-col="Item"]'));
    await page.waitForTimeout(300); // a animação da janela
    await page.screenshot({ path: path.join(tmp, "ajustes.png") });
    await page.click('#cols-kind [data-cols-kind="sap"]');
    const sapList = await page.$$eval("#col-list input[data-col]", (els) => els.map((e) => e.dataset.col));
    check("a lista do SAP é só do SAP", !sapList.includes("System Type") && !sapList.includes("Pitch (P)") && sapList.includes("AT_MCP2_MOD_LEN_M"), sapList);
    await page.click('[data-action="close-settings"]');
    check("Pitch (P) saiu da tabela das listas", !(await page.textContent("#grid thead")).includes("Pitch (P)"));

    fs.writeFileSync(path.join(out, ".planilha"), planilhaBoq);
    await page.click("#primary"); // Escolher planilha…
    await page.waitForFunction(() => window.cbaModel.planilha);
    check("botão grava os 4", (await primary()).trim() === "Gravar 4 novos", await primary());
    let t = await gravar();
    check("gravou 4 itens", t.includes("4 itens novos gravados"), t);
    let pl = readPlanilha(planilhaBoq);
    check("planilha das listas com as colunas da lista e sem duplicados", pl.head.includes("System Type") && pl.head.includes("Module Length (ML)") &&
      !pl.head.includes("Length") && !pl.head.includes("Pitch (P)") && !pl.head.some((h) => h.startsWith("AT_")) && pl.rows.length === 4 && new Set(pl.keys).size === 4, [pl.head, pl.keys]);
    const obra = pl.by["boq:Obra_Sales_BoQ_List_R15|10"];
    check("obra: data da Order Date da REV02, comprimento da REV02", obra && obra["Created On"] === "06/08/2026" && obra["Module Length (ML)"] === "900" &&
      obra["System Type"] === "R24V" && obra["Motor Power (Main Drive)"] === "0.035", obra);
    check("obra, item 20: data em texto 7/2/2026", pl.by["boq:Obra_Sales_BoQ_List_R15|20"]["Created On"] === "07/02/2026", pl.by["boq:Obra_Sales_BoQ_List_R15|20"]);
    check("pedido com o número do SAP", pl.by["900|10"] && pl.by["900|10"]["Arquivo Origem"] === "Pedido_Sales_BoQ_List_R15_REV01.xlsm", pl.keys);

    // 2. SAP: cada aba tem a sua planilha; o item 900/10 da lista não tem nada a ver com o do SAP.
    await page.click('[data-kind="sap"]');
    await idle();
    check("aba SAP sem pasta ainda", await page.isVisible("#empty"));
    await openFolder(sapDir);
    check("a aba SAP não usa a planilha das listas", (await primary()).trim() === "Escolher planilha…" && !(await model(() => window.cbaModel.planilha)), await primary());
    fs.writeFileSync(path.join(out, ".planilha"), planilhaBoq);
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#primary");
    const refused = await toast();
    check("a planilha das listas não serve para o SAP", refused.includes("já é a planilha das listas BoQ") && !(await model(() => window.cbaModel.planilha)), refused);
    fs.writeFileSync(path.join(out, ".planilha"), planilha);
    await page.click("#primary");
    await page.waitForFunction(() => window.cbaModel.planilha);
    await idle();
    check("botão: 4 novos (nada das listas)", (await primary()).trim() === "Gravar 4 novos", await primary());

    // Conferir sem gravar: o painel do Power BI hoje e depois, e a planilha não muda.
    const stamp = (f) => (fs.existsSync(f) ? crypto.createHash("sha256").update(fs.readFileSync(f)).digest("hex") + fs.statSync(f).mtimeMs : "");
    const bak = path.join(out, "Consolidado_CBA.bak.xlsx");
    const antes = stamp(planilha) + stamp(bak);
    await page.click("#conferir");
    await page.waitForFunction(() => window.cbaModel.conference && !window.cbaModel.conference.loading);
    const sub = await page.textContent("#dash-sub");
    check("conferência diz o que o Gravar faria", sub.includes("Nada foi gravado. Gravar faria: 4 itens novos"), sub);
    check("os 14 gráficos do Power BI", (await page.$$("#dash-page .pbi-card")).length === 14);
    const pitch = async () => page.$$eval('#dash-page [data-visual="pitch"] text', (els) => els.map((e) => e.textContent).join(" | "));
    check("Pitch depois de gravar, só com o SAP", (await pitch()) === "60 2 (66,7%) | 72 1 (33,3%)", await pitch());
    check("o gráfico que muda fica marcado, com o quanto muda", await page.getAttribute('#dash-page [data-visual="pitch"]', "class") === "pbi-card changed" &&
      (await page.textContent('#dash-page [data-visual="pitch"] .delta')) === "+3");
    const totals = await page.textContent("#dash-totals");
    check("totais de antes e depois, só do SAP", totals.includes("Linhas do SAP na planilha0") && totals.includes("4+4"), totals);
    const changes = await page.textContent("#dash-changes");
    check("lista do que muda", changes.includes("Pitch") && changes.includes("0 → 2"), changes);
    await page.waitForTimeout(400);
    await page.screenshot({ path: path.join(tmp, "conferencia.png") });
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#dash-pdf");
    check("Conferir em PDF", (await toast()).includes("foi salvo") && pdfOk(path.join(out, fs.readdirSync(out).find((f) => /^Conferir_sem_gravar_.*\.pdf$/.test(f)) || "x")));

    // Clicar num gráfico abre o painel Visualizações: outro tipo, outra coluna, (Em branco); fica guardado.
    await page.click('#dash-page [data-visual="pitch"]');
    await page.waitForSelector("#dash-pane:not([hidden])");
    check("painel Visualizações com o filtro do .pbix", (await page.textContent("#dash-pane")).includes("AT_MCP2_PIT_M não é 120 nem (Em branco)"));
    await page.click('#dash-pane [data-type="bars"]');
    await page.waitForFunction(() => document.querySelectorAll('#dash-page [data-visual="pitch"] rect').length === 2);
    check("Pitch em barras", true);
    await page.check('#dash-pane [data-col="SOrg."]');
    await page.waitForFunction(() => document.querySelector('#dash-page [data-visual="pitch"] .t').textContent === "SOrg.");
    check("Pitch mostrando SOrg.", (await page.textContent('#dash-page [data-visual="pitch"] svg')).includes("BR10"));
    await page.waitForTimeout(600);
    const saved = JSON.parse(fs.readFileSync(path.join(tmp, "config.json"), "utf8")).visuals;
    check("a escolha fica guardada", JSON.stringify(saved) === JSON.stringify({ pitch: { col: "SOrg.", type: "bars" } }), saved);
    await page.screenshot({ path: path.join(tmp, "visualizacoes.png") });
    await page.click('#dash-pane [data-pane="reset"]');
    await page.waitForFunction(() => document.querySelector('#dash-page [data-visual="pitch"] .t').textContent === "Pitch");
    check("volta ao gráfico do Power BI", (await pitch()) === "60 2 (66,7%) | 72 1 (33,3%)", await pitch());
    await page.keyboard.press("Escape");
    check("Esc fecha primeiro o painel Visualizações", await page.isHidden("#dash-pane") && await page.isVisible("#conferencia"));

    await page.click('#dash-view [data-view="before"]');
    check("planilha de hoje ainda não existe: sem valores", (await pitch()) === "Sem valores", await pitch());
    await page.keyboard.press("Escape");
    check("fecha com Esc", await page.isHidden("#conferencia"));
    check("a conferência não tocou na planilha nem na cópia .bak", stamp(planilha) + stamp(bak) === antes);

    t = await gravar();
    check("gravou os 4", t.includes("4 itens novos gravados"), t);
    pl = readPlanilha();
    check("4 itens, sem duplicados", pl.rows.length === 4 && new Set(pl.keys).size === 4, pl.keys);
    const p900 = pl.by["900|10"];
    check("900/10: só os valores do SAP, nada da lista", p900["Arquivo Origem"] === "BR10_06.xlsx" && p900.AT_MCP2_MOD_LEN_M === "1200" && p900.AT_MCP2_PIT_M === "72" &&
      p900["SOrg."] === "BR10" && !("System Type" in p900) && !("AT_MCP2_RD_INT_TYP" in p900), p900);
    check("a planilha das listas não mudou", readPlanilha(planilhaBoq).rows.length === 4);
    const p700 = pl.by["700|10"];
    check("700/10 da exportação sem colunas: data, SOrg. e quantidade", p700["Created On"] === "14/08/2026" && p700["SOrg."] === "BR10" && p700["Order Quantity"] === "3", p700);
    check("a tabela do SAP segue a lista do SAP", !(await page.textContent("#grid thead")).includes("System Type"));

    // Filtrar: a coluna Material, buscando o valor, só MCP2-30; a etiqueta aparece e o × tira.
    const shownRows = () => model(() => window.cbaModel.visibleRows().length);
    const allRows = await shownRows();
    await page.click("#filter-btn");
    await page.waitForSelector("#filter-pop:not([hidden])");
    await page.selectOption("#filter-col", "Material");
    await page.click("#filter-none");
    await page.fill("#filter-search", "mcp2-30");
    await page.waitForFunction(() => document.querySelectorAll("#filter-values input[data-value]").length === 1);
    await page.check('#filter-values input[data-value="MCP2-30"]');
    await page.waitForFunction(() => window.cbaModel.visibleRows().length === 2);
    check("Filtrar: busca o valor e mostra só as linhas dele", (await page.textContent("#filter-count")).includes("1 de 3 marcados"), await page.textContent("#filter-count"));
    await page.click("#filter-ok");
    check("etiqueta do filtro", (await page.textContent("#filter-chips")).includes("Material: MCP2-30") && (await page.textContent("#filter-btn")).includes("Filtrar (1)"));
    await page.click('#filter-chips [data-unchip="Material"]');
    check("o × tira o filtro", (await shownRows()) === allRows && !(await page.textContent("#filter-chips")));

    // Painel: os gráficos com a planilha de hoje, com filtros.
    await page.click("#painel-btn");
    await page.waitForFunction(() => window.cbaModel.painel && window.cbaModel.painel.table);
    check("Painel com os 14 gráficos", (await page.$$("#painel-page .pbi-card")).length === 14 && await page.isVisible("#painel"));
    const psub = await page.textContent("#painel-sub");
    check("Painel com os arquivos lidos agora", psub.includes("Os arquivos lidos agora (2 arquivos, gravados ou não)") && psub.includes("4 linhas") &&
      (await page.getAttribute('#f-source [data-source="lidos"]', "aria-checked")) === "true", psub);
    await page.click('#f-source [data-source="planilha"]');
    await page.waitForFunction(() => window.cbaModel.painel && window.cbaModel.painel.table && document.querySelector("#painel-sub").textContent.includes("Consolidado_CBA.xlsx"));
    check("ou com a planilha gravada", (await page.textContent("#painel-sub")).includes("4 linhas"));
    await page.click('#f-source [data-source="lidos"]');
    await page.waitForFunction(() => document.querySelector("#painel-sub").textContent.includes("Os arquivos lidos agora"));
    const kpis = await page.textContent("#painel-kpis");
    check("Painel: módulos dos 18 materiais AT e Total Length do SAP", kpis.includes("Módulos (18 materiais AT)0") && kpis.includes("Total Length (m)1,5"), kpis);
    await page.selectOption("#f-file", "BR10_06.xlsx");
    await page.waitForFunction(() => document.querySelector("#painel-sub").textContent.includes("3 linhas de 4"));
    check("filtro por arquivo", true);
    await page.waitForTimeout(300);
    await page.screenshot({ path: path.join(tmp, "painel.png") });
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#painel-pdf");
    check("Painel em PDF, com o filtro", (await toast()).includes("foi salvo") && pdfOk(path.join(out, fs.readdirSync(out).find((f) => /^Painel_SAP_.*\.pdf$/.test(f)) || "x")));
    await page.click("#f-clear");
    await page.waitForFunction(() => document.querySelector("#painel-sub").textContent.includes("4 linhas ·"));
    await page.keyboard.press("Escape");
    check("Painel fecha com Esc", await page.isHidden("#painel"));

    // Ver no gráfico, na linha do Filtrar: escolhe os arquivos e o Painel abre só com eles.
    await page.click("#chart-btn");
    check("Ver no gráfico: os arquivos da tabela, todos marcados", (await page.textContent("#chart-count")).includes("2 de 2 marcados") &&
      (await page.textContent("#chart-note")).includes("todos os arquivos"), await page.textContent("#chart-pop"));
    await page.uncheck('#chart-values [data-file="EXPORT_20260924.xlsx"]');
    check("desmarcar um arquivo", (await page.textContent("#chart-count")).includes("1 de 2 marcados"));
    await page.screenshot({ path: path.join(tmp, "ver-no-grafico.png") });
    await page.click("#chart-ok");
    await page.waitForFunction(() => window.cbaModel.painel && window.cbaModel.painel.table && document.querySelector("#painel-sub").textContent.includes("escolhido"));
    const csub = await page.textContent("#painel-sub");
    check("Painel só com o arquivo escolhido", csub.includes("3 linhas") && csub.includes("1 arquivo escolhido em Ver no gráfico") && await page.isHidden("#chart-pop"), csub);
    await page.selectOption("#f-file", "*all");
    await page.waitForFunction(() => document.querySelector("#painel-sub").textContent.includes("4 linhas ·"));
    check("volta para todos os arquivos da aba", !(await page.textContent("#painel-sub")).includes("escolhido"));
    await page.keyboard.press("Escape");

    // 3. De volta às listas: a pasta reabre, e nada muda o que veio do SAP.
    await page.click('[data-kind="boq"]');
    await idle();
    check("a aba BoQ lembra a pasta", (await model(() => window.cbaModel.folder)) === boqDir);
    check("planilha das listas em dia", (await primary()).trim() === "Planilha em dia", await primary());

    // 4. Uma revisão nova da obra: o item é atualizado, sem linha nova.
    // O app confere a pasta sozinho (aqui, ao voltar o foco para a janela): a revisão nova entra sem clicar em nada.
    await page.evaluate(() => { window.cbaModel.toast = null; });
    boqFile("Obra_Sales_BoQ_List_R15_REV03.xlsm", { date: 46240 }, [conveyor(10, "AT-RM8310-E2", 1, 1000)]);
    await page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await page.waitForFunction(() => window.cbaModel.files.length === 4 && !window.cbaModel.busy);
    check("lê sozinho o arquivo novo da pasta", (await toast()).includes("A pasta mudou (1 arquivo novo)"));
    await idle();
    check("REV03: 1 item a atualizar", (await primary()).trim() === "Atualizar 1 item", await primary());
    t = await gravar();
    pl = readPlanilha(planilhaBoq);
    check("REV03 gravada por cima", t.includes("1 item atualizado") && pl.rows.length === 4 && pl.by["boq:Obra_Sales_BoQ_List_R15|10"]["Module Length (ML)"] === "1000" &&
      pl.by["boq:Obra_Sales_BoQ_List_R15|10"]["Arquivo Origem"] === "Obra_Sales_BoQ_List_R15_REV03.xlsm", [t, pl.by["boq:Obra_Sales_BoQ_List_R15|10"]]);
    // Busca na barra lateral: filtra a lista e marca só os que aparecem.
    await page.fill("#file-q", "obra");
    await page.waitForFunction(() => document.querySelectorAll("#file-list [data-pick]").length === 3);
    check("busca de arquivo na barra lateral", (await page.textContent("#file-q-count")) === "3 de 4" && await page.isVisible("#file-q-mark"));
    await page.click("#file-q-mark");
    await page.waitForFunction(() => window.cbaModel.selection && window.cbaModel.selection.length === 3);
    check("marcar só os que aparecem", (await page.textContent("#files-count")) === "3 de 4");
    await page.fill("#file-q", "");
    await page.click('#file-list [data-select="all"]');
    await idle();
    // Painel na aba das listas: as linhas delas, e o Total Length é a soma da Module Length (ML) ÷ 1000 (1 + 0,66 + 0,78).
    await page.click("#painel-btn");
    await page.waitForFunction(() => window.cbaModel.painel && window.cbaModel.painel.table);
    const bk = await page.textContent("#painel-kpis"), bs = await page.textContent("#painel-sub");
    check("Painel das listas: Total Length da Module Length (ML)", bs.includes("4 linhas") && bk.includes("Total Length (m)2,44"), [bs, bk]);
    // Os gráficos do .pbix novo (tabela Consolidado): BF pela coluna Between Frames (BF), somando Qty of Modules (1 + 2 + 1);
    // Module Quantity só com Smooth e Longitudinal groove (as listas daqui são PolyV); Pitch (P) foi desmarcada nos Ajustes.
    const bf = await page.textContent('#painel-page [data-visual="bf"] svg');
    const belt = await page.textContent('#painel-page [data-visual="correia"] svg');
    const bpitch = await page.textContent('#painel-page [data-visual="pitch"] svg');
    check("gráficos das listas com a lógica do .pbix", bf.includes("420") && bf.includes("4") && belt.includes("Sem valores") && bpitch.includes("Sem valores") &&
      (await page.$$("#painel-page .pbi-card")).length === 13 && (await page.textContent('#painel-page [data-visual="drive"] .t')) === "Power Gear/Drum Moto", [bf, belt, bpitch]);
    // O Total Length soma a coluna que a pessoa escolher, e só na aba das listas.
    await page.click('#painel-page [data-visual="length"]');
    await page.waitForSelector("#painel-pane:not([hidden])");
    check("Total Length: a coluna somada é a Module Length (ML) ÷ 1000", (await page.$eval("#painel-pane [data-len-col]", (e) => e.value)) === "Module Length (ML)" &&
      await page.isChecked("#painel-pane [data-len-div]"));
    await page.selectOption("#painel-pane [data-len-col]", "Qty of Modules");
    await page.waitForFunction(() => document.querySelector("#painel-pane [data-len-col]").value === "Qty of Modules");
    await page.uncheck("#painel-pane [data-len-div]");
    await page.waitForFunction(() => document.querySelector("#painel-kpis").textContent.includes("Total Length (m)16"));
    await page.waitForTimeout(600);
    const cfgLen = JSON.parse(fs.readFileSync(path.join(tmp, "config.json"), "utf8"));
    check("a coluna do Length fica guardada só nas listas", JSON.stringify(cfgLen.boqVisuals) === JSON.stringify({ length: { col: "Qty of Modules", div1000: false } }) &&
      !(cfgLen.visuals && cfgLen.visuals.length), [cfgLen.boqVisuals, cfgLen.visuals]);
    await page.click('#painel-pane [data-pane="reset"]');
    await page.waitForFunction(() => document.querySelector("#painel-kpis").textContent.includes("Total Length (m)2,44"));
    await page.keyboard.press("Escape");
    await page.keyboard.press("Escape");

    // 5. Regravar todas as listas.
    await page.click("#regravar");
    await page.waitForSelector("#confirm:not([hidden])");
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#confirm-yes");
    t = await toast();
    await idle();
    pl = readPlanilha(planilhaBoq);
    check("Regravar as listas", t.includes("atualizados, 0 novos") && pl.rows.length === 4 && readPlanilha().by["900|10"]["Arquivo Origem"] === "BR10_06.xlsx", t);

    // 6. Cópia em Excel com as colunas das listas, e a próxima abertura volta nas listas, com a lista de colunas guardada.
    await page.click("#more");
    await page.click('#more-menu [data-action="export"]');
    await toast();
    const copy = fs.readdirSync(out).find((f) => f.startsWith("Consolidado_CBA_2"));
    const copyHead = copy ? XLSX.utils.sheet_to_json(XLSX.read(fs.readFileSync(path.join(out, copy))).Sheets.Consolidado, { header: 1 })[0] : [];
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#more");
    await page.click('#more-menu [data-action="pdf"]');
    await toast();
    const pdfName = fs.readdirSync(out).find((f) => /^Consolidado_CBA_BoQ_.*\.pdf$/.test(f));
    check("tabela em PDF", !!pdfName && pdfOk(path.join(out, pdfName)), fs.readdirSync(out));
    check("cópia em Excel com as colunas das listas", copyHead.includes("System Type") && copyHead.includes("Module Length (ML)") && !copyHead.includes("Pitch (P)"), copyHead);
    await page.screenshot({ path: path.join(tmp, "boq.png") });
    await page.reload();
    await idle();
    check("reabre na aba BoQ, na pasta das listas", (await model(() => [window.cbaModel.kind, window.cbaModel.files.length].join())) === "boq,4");
    check("as desmarcadas de cada aba ficam guardadas", await model(() => window.cbaModel.settings.boqHidden.includes("Pitch (P)") && !window.cbaModel.settings.hidden.includes("Pitch (P)")));

    // 7. Uma lista sem aba protegida, com BoQ_Grouped (como a da maxcam): só ela é lida, com a Order Date de cima
    // para todas as linhas, e a posição repetida fica numa linha com a quantidade somada.
    const grouped = boqSheet({ date: 46205, order: 21382726 }, [conveyor(10, "AT-RM8320-E2", 1, 1626), conveyor(120, "AT-RM8811-E3", 13, 484),
      conveyor(120, "AT-RM8811-E3", 0, 484), conveyor(120, "AT-RM8811-E3", 0, 484)]);
    const other = boqSheet({ date: 46100 }, [conveyor(10, "OUTRA-ABA", 5, 9999)]);
    book(path.join(boqDir, "Maxcam_Sales_BoQ_List_R15_REV03.xlsm"),
      { Sheet2: [[]], "BoQ_Grouped_02072026 145339": grouped, Sheet1: [[]], BoQ: other, "BoQ_Checked_02072026 145008": other }, "xlsm");
    await page.click("#refresh");
    await idle();
    const maxcam = await model(() => window.cbaModel.result.rows.filter((r) => r["Sales Doc."] === 21382726)
      .map((r) => [r.Item, r.c.get("SAP Material Number"), r.c.get("Qty of Modules"), CBA.serialToText(r["Created On"]), r.c.get("Module Length (ML)")].join(" | ")));
    check("BoQ_Grouped: só ela, Order Date de cima e a posição 120 somada", JSON.stringify(maxcam) ===
      JSON.stringify(["10 | AT-RM8320-E2 | 1 | 02/07/2026 | 1626", "120 | AT-RM8811-E3 | 13 | 02/07/2026 | 1452"]), maxcam);
    const read = await page.textContent("#issues-list");
    const cut = await page.$$eval("#grid tbody td", (tds) => tds.filter((td) => /Sales_BoQ_List/.test(td.textContent) && td.scrollWidth > td.clientWidth).length);
    check("Arquivo Origem com o nome inteiro do arquivo", cut === 0, cut);
    check("diz qual aba leu em cada lista", read.includes('Lida a aba "BoQ_Grouped_02072026 145339": a BoQ_Grouped.') &&
      read.includes('Lida a aba "BoQ": a aba protegida (com cadeado).'), read);

    // Aba lida de cada arquivo: escolher à mão, por regra, ou a mesma em vários de uma vez.
    const maxcamMats = () => model(() => window.cbaModel.result.rows.filter((r) => /Maxcam/.test(r["Arquivo Origem"])).map((r) => r.c.get("SAP Material Number")).join());
    await page.click("#more");
    await page.click('#more-menu [data-action="abas"]');
    await page.waitForSelector("#abas:not([hidden])");
    const mrow = '#abas-files li:has([data-sheet-pick="Maxcam_Sales_BoQ_List_R15_REV03.xlsm"])';
    check("cada arquivo com a aba lida e o motivo", (await page.textContent(mrow)).includes("Automático (lê “BoQ_Grouped_02072026 145339”)") &&
      (await page.textContent(mrow)).includes("a BoQ_Grouped mais nova"), await page.textContent(mrow));
    await page.selectOption('[data-sheet-pick="Maxcam_Sales_BoQ_List_R15_REV03.xlsm"]', "BoQ");
    await page.waitForFunction(() => !window.cbaModel.busy && window.cbaModel.result.rows.some((r) => r.c.get("SAP Material Number") === "OUTRA-ABA"));
    check("a aba escolhida à mão é lida", (await maxcamMats()) === "OUTRA-ABA" && (await page.textContent(mrow)).includes("escolhida à mão"), await maxcamMats());
    await page.selectOption('[data-sheet-pick="Maxcam_Sales_BoQ_List_R15_REV03.xlsm"]', "");
    await page.waitForFunction(() => !window.cbaModel.busy && !window.cbaModel.result.rows.some((r) => r.c.get("SAP Material Number") === "OUTRA-ABA"));
    // Regra: o nome da aba começa com BoQ_Checked; só a lista da Maxcam tem.
    await page.selectOption("#abas-rule-kind", "comeca");
    await page.fill("#abas-rule-text", "boq_checked");
    await page.click("#abas-rule-add");
    await page.waitForFunction(() => !window.cbaModel.busy && window.cbaModel.result.rows.some((r) => r.c.get("SAP Material Number") === "OUTRA-ABA"));
    check("regra automática", (await page.textContent("#abas-rules")).includes("acha aba em 1 de 5 arquivos") && (await page.textContent(mrow)).includes("pela regra 1") &&
      (await maxcamMats()) === "OUTRA-ABA", await page.textContent("#abas-rules"));
    await page.click('#abas-rules [data-rule-miss="0"]');
    check("ver os arquivos sem a aba da regra", (await page.textContent("#abas-miss-text")).includes("4 arquivos em que a regra 1") &&
      (await page.$$("#abas-files [data-mark]")).length === 4 && !(await page.textContent("#abas-files")).includes("Maxcam"), await page.textContent("#abas-miss"));
    await page.click("#abas-miss-off");
    check("sugestões pelas abas dos arquivos", (await page.textContent("#abas-suggest")).includes("Começa com “BoQ_Grouped”"), await page.textContent("#abas-suggest"));
    await page.screenshot({ path: path.join(tmp, "abas.png") });
    await page.click('#abas-rules [data-rule-del="0"]');
    await page.waitForFunction(() => !window.cbaModel.busy && !window.cbaModel.result.rows.some((r) => r.c.get("SAP Material Number") === "OUTRA-ABA"));
    // Vários de uma vez: a busca, Marcar os que aparecem e a mesma aba em todos.
    await page.fill("#abas-q", "obra");
    await page.click("#abas-mark-all");
    check("marcar vários", (await page.textContent("#abas-sel-count")).includes("3 arquivos marcados") &&
      (await page.$$eval("#abas-bulk-sheet option", (o) => o.map((x) => x.textContent).join("|"))).includes("Sheet1 (em 3 de 3)"));
    await page.selectOption("#abas-bulk-sheet", "Sheet1");
    await page.click("#abas-bulk-apply");
    await page.waitForFunction(() => !window.cbaModel.busy && Object.keys(window.cbaModel.sheetPicks()).length === 3);
    check("a mesma aba nos marcados", await model(() => window.cbaModel.files.filter((f) => /Obra/.test(f.rel)).every((f) => f.sheetRead === "Sheet1" || f.status === "error")));
    await page.click("#abas-clear");
    await page.waitForFunction(() => !window.cbaModel.busy && Object.keys(window.cbaModel.sheetPicks()).length === 0 && window.cbaModel.files.every((f) => f.status !== "error"));
    check("voltar todos ao automático", (await model(() => window.cbaModel.files.filter((f) => /Obra/.test(f.rel)).map((f) => f.sheetRead).join())) === "BoQ,BoQ,BoQ");
    await page.click('[data-action="close-abas"]');

    // Botão direito: excluir a linha do item 21382726/120 (a posição 120 da lista da Maxcam) sai do arquivo da lista,
    // com uma cópia de antes; a tabela é lida de novo sem ele.
    const maxcamFile = path.join(boqDir, "Maxcam_Sales_BoQ_List_R15_REV03.xlsm");
    const i120 = await model(() => window.cbaModel.visibleRows().findIndex((r) => r["Sales Doc."] === 21382726 && r.Item === 120));
    await page.click(`#grid tr[data-i="${i120}"] td[data-c="1"]`, { button: "right" });
    await page.waitForSelector("#ctx-menu:not([hidden])");
    const ctx = await page.textContent("#ctx-menu");
    check("menu do botão direito", ctx.includes("Excluir o valor desta célula") && ctx.includes("Excluir a linha (item 21382726/120)") && ctx.includes("Excluir a coluna Item"), ctx);
    check("a coluna Item não se exclui", await page.isDisabled('#ctx-menu [data-i="3"]'));
    await page.click('#ctx-menu [data-i="2"]');
    await page.waitForSelector("#confirm:not([hidden])");
    check("pergunta antes, dizendo o arquivo", (await page.textContent("#confirm")).includes("Maxcam_Sales_BoQ_List_R15_REV03.xlsm"));
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#confirm-yes");
    const tx = await toast();
    await idle();
    const left = XLSX.utils.sheet_to_json(XLSX.read(fs.readFileSync(maxcamFile)).Sheets["BoQ_Grouped_02072026 145339"], { header: 1 }).filter((r) => r[1] === 120).length;
    check("a linha saiu do arquivo da lista", left === 0 && tx.includes("Excluído de Maxcam_Sales_BoQ_List_R15_REV03.xlsm"), [left, tx]);
    check("cópia de antes", fs.readdirSync(path.join(tmp, "copias")).length === 1);
    check("a tabela foi lida de novo sem o item", !(await model(() => window.cbaModel.result.rows.some((r) => r["Sales Doc."] === 21382726 && r.Item === 120))));

    // Com a busca ativa, aparece o botão "Excluir as N linhas filtradas".
    await page.fill("#search", "Obra_Sales_BoQ_List_R15_REV0");
    await page.waitForFunction(() => !document.querySelector("#filtered-delete").hidden);
    check("botão das linhas filtradas", /Excluir as \d+ linhas filtradas/.test(await page.textContent("#filtered-delete")), await page.textContent("#filtered-delete"));
    await page.fill("#search", "");
    await page.waitForFunction(() => document.querySelector("#filtered-delete").hidden);
    // Seleção: clique e Shift+clique selecionam um retângulo de 2 linhas × 2 colunas; o botão direito exclui as
    // 2 linhas de uma vez.
    const before = await model(() => window.cbaModel.result.rows.length);
    await page.click('#grid tr[data-i="0"] td[data-c="4"]');
    await page.click('#grid tr[data-i="1"] td[data-c="5"]', { modifiers: ["Shift"] });
    check("Shift+clique seleciona o retângulo", (await page.$$("#grid td.sel")).length === 4);
    await page.click('#grid tr[data-i="1"] td[data-c="5"]', { button: "right" });
    await page.waitForSelector("#ctx-menu:not([hidden])");
    const ctx2 = await page.textContent("#ctx-menu");
    check("menu da seleção", ctx2.includes("4 células selecionadas") && ctx2.includes("Excluir as 2 linhas selecionadas"), ctx2);
    await page.click('#ctx-menu [data-i="2"]');
    await page.waitForSelector("#confirm:not([hidden])");
    check("pergunta pelas 2 linhas", (await page.textContent("#confirm-title")).includes("Excluir 2 linhas"), await page.textContent("#confirm-title"));
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#confirm-yes");
    await toast();
    await idle();
    const after = await model(() => window.cbaModel.result.rows.length);
    check("as 2 linhas saíram de uma vez", after === before - 2, [before, after]);

    // Adicionar coluna: escolhe o arquivo e a aba, clica na primeira célula; com algo escrito, pergunta se muda o nome.
    await page.click("#more");
    await page.click('#more-menu [data-action="add-column"]');
    await page.waitForSelector("#addcol:not([hidden])");
    // Busca de arquivo.
    await page.fill("#addcol-file-q", "obra rev03".split(" ")[0]);
    check("busca de arquivo", (await page.textContent("#addcol-file-count")).includes("3 de 5 arquivos"), await page.textContent("#addcol-file-count"));
    await page.fill("#addcol-file-q", "REV03.xlsm");
    await page.click('#addcol-files [data-file="Obra_Sales_BoQ_List_R15_REV03.xlsm"]');
    await page.waitForFunction(() => document.querySelector("#addcol-size").textContent.includes('Aba "BoQ"'));
    check("a aba inteira: todas as colunas", (await page.textContent("#addcol-size")).includes("× 17 colunas (A até Q)"), await page.textContent("#addcol-size"));
    check("as abas do arquivo para escolher", (await page.$$eval("#addcol-sheet option", (o) => o.map((x) => x.value).join())) === "BoQ,Sheet1");
    await page.selectOption("#addcol-sheet", "Sheet1");
    await page.waitForFunction(() => document.querySelector("#addcol-size").textContent.includes("está vazia"));
    await page.selectOption("#addcol-sheet", "BoQ");
    await page.waitForSelector('#addcol-grid [data-r="3"][data-c="0"]');
    await page.click('#addcol-grid [data-r="3"][data-c="0"]');
    check("célula vazia: pede o nome", (await page.textContent("#addcol-q")).includes("A célula A4 está vazia") && await page.isVisible("#addcol-name") && await page.isDisabled("#addcol-ok"));
    // Busca de célula: um endereço e um texto; a célula achada fica à vista e escolhida.
    await page.fill("#addcol-cell-q", "q5");
    await page.waitForFunction(() => document.querySelector("#addcol-hits").textContent.includes("Ir para Q5"));
    await page.fill("#addcol-cell-q", "system type");
    await page.waitForFunction(() => /Q5\s*System Type/.test(document.querySelector("#addcol-hits").textContent));
    await page.click("#addcol-hits [data-go]");
    check("célula com nome: pergunta se muda", (await page.textContent("#addcol-q")) === "A célula Q5 tem “System Type”. Quer mudar o nome?" &&
      await page.isHidden("#addcol-name") && !(await page.isDisabled("#addcol-ok")) && await page.isVisible('#addcol-grid .vc.pick[data-c="16"]'), await page.textContent("#addcol-q"));
    check("nos outros arquivos: a aba que o app lê de cada um", await page.isChecked('#addcol-mode input[value="lida"]') &&
      (await page.textContent("#addcol-scope")).includes("Em todos os 5 arquivos, na mesma célula (Q5)"), await page.textContent("#addcol-step"));
    await page.click('#addcol-scope [data-scope="arquivo"]');
    check("só neste arquivo", await page.isHidden("#addcol-mode") && (await page.textContent("#addcol-where")).includes("Os outros arquivos ficam com a coluna em branco"));
    await page.click('#addcol-scope [data-scope="todos"]');
    check("diz de onde vêm os dados", /Os dados vão de Q6 até o fim da coluna|Abaixo de Q5 não há nada/.test(await page.textContent("#addcol-data")) &&
      (await page.textContent("#addcol-where")).includes("Nos outros arquivos, a mesma célula Q5 na aba que o app lê de cada um"), await page.textContent("#addcol-where"));
    await page.focus("#addcol-grid");
    await page.keyboard.press("ArrowDown");
    check("as setas mudam a célula", (await page.textContent("#addcol-q")).startsWith("A célula Q6"));
    await page.keyboard.press("ArrowUp");
    await page.screenshot({ path: path.join(tmp, "adicionar-coluna.png") });
    await page.click('#addcol-rename [data-rename="1"]');
    await page.fill("#addcol-name", "Tipo do sistema");
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#addcol-ok");
    check("coluna adicionada", (await toast()).includes('Coluna "Tipo do sistema" adicionada') && await page.isHidden("#addcol"));
    await idle();
    const added = await model(() => window.cbaModel.result.rows.map((r) => [r["Arquivo Origem"], r.Item, r.c.get("System Type") ?? "", r.c.get("Tipo do sistema") ?? ""]));
    check("os dados de cada arquivo, no item da mesma linha", added.length > 1 && added.filter((r) => r[2] === "R24V").length > 1 && added.every((r) => r[2] === r[3]) &&
      (await page.textContent("#grid thead")).includes("Tipo do sistema"), added);
    await page.keyboard.press("Control+,");
    await page.waitForSelector("#settings:not([hidden])");
    check("Ajustes lista a coluna adicionada", (await page.textContent("#added-list")).includes("Tipo do sistema") && (await page.textContent("#added-list")).includes("Q5 para baixo · em todos os arquivos, na aba que o app lê de cada um"));
    await page.click('#cols-kind [data-cols-kind="sap"]');
    check("a coluna adicionada é só das listas", (await page.textContent("#added-list")).includes("Nenhuma"));
    await page.click('#cols-kind [data-cols-kind="boq"]');
    await page.click('#added-list [data-remove-added="0"]');
    await idle();
    await page.click('[data-action="close-settings"]');
    check("tirar a coluna adicionada", !(await page.textContent("#grid thead")).includes("Tipo do sistema"));

    // 8. Atualização do app: no desenvolvimento ela fica desligada (sem faixa); com uma versão nova baixada (simulada
    // aqui), a faixa aparece e Reiniciar agora pede ao programa para trocar. Depois de atualizar, um aviso.
    check("sem faixa de atualização quando não há versão nova", await page.isHidden("#update-bar"));
    await page.keyboard.press("Control+,");
    await page.waitForSelector("#settings:not([hidden])");
    check("Atualizar o app sozinho vem ligado", await page.isChecked("#opt-autoupdate"));
    await page.uncheck("#opt-autoupdate");
    await page.waitForTimeout(600);
    const cfg = JSON.parse(fs.readFileSync(path.join(tmp, "config.json"), "utf8"));
    check("desligar fica guardado", cfg.autoUpdate === false, cfg.autoUpdate);
    await page.check("#opt-autoupdate");
    await page.click('[data-action="close-settings"]');
    let applied = false;
    await page.route("**/api/update", (r) => r.fulfill({ contentType: "application/json", body: JSON.stringify({ current: "1.8.0", latest: "1.8.1", ready: true, busy: false, previous: "1.7.1" }) }));
    await page.route("**/api/update/aplicar", (r) => { applied = true; r.fulfill({ contentType: "application/json", body: "{}" }); });
    await page.reload();
    await idle();
    await page.waitForSelector("#update-bar:not([hidden])");
    check("faixa da versão nova", (await page.textContent("#update-bar")).includes("A versão 1.8.1 do app foi baixada."));
    check("aviso depois de atualizar", (await toast()).includes("O app foi atualizado da versão 1.7.1 para a 1.8.0."));
    await page.click('[data-action="apply-update"]');
    await page.waitForFunction(() => document.querySelector("#update-bar").textContent.includes("Reiniciando"));
    check("Reiniciar agora pede a troca", applied);
    await page.unroute("**/api/update");
    await page.unroute("**/api/update/aplicar");

    // 9. Quem tinha as duas abas na mesma planilha (até a 1.14): a aba das listas pede outra planilha.
    await page.goto("about:blank");
    const cfg9 = JSON.parse(fs.readFileSync(path.join(tmp, "config.json"), "utf8"));
    cfg9.boqPlanilha = cfg9.planilha;
    cfg9.juntas = true;
    cfg9.kind = "boq";
    const cfg9Path = path.join(tmp, "config-antiga.json");
    fs.writeFileSync(cfg9Path, JSON.stringify(cfg9));
    const old = spawn(exe, ["-addr", "127.0.0.1:0", "-config", cfg9Path, "-out", out], { stdio: ["ignore", "pipe", "inherit"] });
    const oldUrl = await new Promise((resolve) => old.stdout.once("data", (d) => resolve(String(d).trim().split("\n")[0])));
    await page.goto(oldUrl);
    await page.waitForFunction(() => window.cbaModel && window.cbaModel.planilha);
    const card9 = await page.textContent("#planilha-card");
    old.kill();
    check("planilha das duas juntas: as listas pedem outra", card9.includes("Esta planilha é a mesma dos arquivos do SAP") && card9.includes("Trocar planilha"), card9);

    // A única resposta de erro esperada: a planilha das listas recusada na aba do SAP (409).
    check("sem erros na página", errors.filter((e) => !e.includes("409 (Conflict)")).length === 0, errors);
  } finally {
    await browser.close();
    server.kill();
  }
}

main()
  .catch((err) => { failed++; console.log("FAIL " + (err.stack || err)); })
  .finally(() => {
    console.log(`\n${passed} ok, ${failed} com falha${process.env.KEEP ? " · arquivos em " + tmp : ""}`);
    if (!process.env.KEEP) fs.rmSync(tmp, { recursive: true, force: true });
    process.exit(failed ? 1 : 0);
  });
