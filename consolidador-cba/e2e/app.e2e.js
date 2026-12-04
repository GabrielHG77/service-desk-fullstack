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
const planilha = path.join(out, "Consolidado_CBA.xlsx");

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
function readPlanilha() {
  const wb = XLSX.read(fs.readFileSync(planilha));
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
    const sample = await model(() => window.cbaModel.result.rows.map((r) => r.c.get("AT_MCP2_MOD_LEN_M") || "").join());
    check("exemplo das listas BoQ: 3 itens, revisões juntas", sample === "900,1110,", sample);
    await page.click('[data-kind="sap"]');
    await idle();
    await page.click('[data-kind="boq"]');
    await idle();

    // 1. Listas BoQ: duas revisões da mesma obra e um pedido com o número do SAP.
    await openFolder(boqDir);
    const boq = await model(() => window.cbaModel.result.rows.map((r) => [r["Sales Doc."], r.Item, r["Arquivo Origem"], r.c.get("AT_MCP2_MOD_LEN_M")]));
    check("lê as 3 listas e junta as revisões: 4 itens", boq.length === 4, boq);
    check("item da obra vem da REV02", JSON.stringify(boq[0]) === JSON.stringify([null, 10, "Obra_Sales_BoQ_List_R15_REV02.xlsm", "900"]), boq[0]);
    const notes = await page.textContent("#issues-list");
    check("avisa das revisões", notes.includes("está em 2 revisões na pasta. Vale a mais nova (Obra_Sales_BoQ_List_R15_REV02.xlsm)"), notes);
    check("avisa do Sales Doc. em branco", notes.includes("Sales Doc. fica em branco"), notes);
    // Ajustes: a lista das listas BoQ é só delas. Marcar System Type (uma coluna da lista que não vira coluna do SAP).
    await page.keyboard.press("Control+,");
    await page.waitForSelector("#settings:not([hidden])");
    check("Ajustes abre na lista do processo aberto", (await page.getAttribute('#cols-kind [data-cols-kind="boq"]', "aria-checked")) === "true");
    check("mostra de onde vem cada coluna da lista", (await page.textContent("#col-list")).includes("AT_MCP2_MOD_LEN_M← Module Length (ML)"));
    await page.fill("#col-search", "system");
    await page.waitForSelector('#col-list input[data-col="System Type"]');
    await page.check('#col-list input[data-col="System Type"]');
    await idle();
    await page.fill("#col-search", "");
    await page.waitForTimeout(300); // a busca e a animação da janela
    await page.screenshot({ path: path.join(tmp, "ajustes.png") });
    await page.click('#cols-kind [data-cols-kind="sap"]');
    const sapList = await model(() => window.cbaModel.settings.columns);
    check("a lista do SAP não ganhou System Type", !sapList.includes("System Type") && await page.isChecked('#col-list input[data-col="AT_MCP2_MOD_LEN_M"]'), sapList);
    await page.click('[data-action="close-settings"]');
    check("System Type e Length na tabela das listas", (await page.textContent("#grid thead")).includes("System Type") && (await page.textContent("#grid thead")).includes("Length"));

    fs.writeFileSync(path.join(out, ".planilha"), planilha);
    await page.click("#primary"); // Escolher planilha…
    await page.waitForFunction(() => window.cbaModel.planilha);
    check("botão grava os 4", (await primary()).trim() === "Gravar 4 novos", await primary());
    let t = await gravar();
    check("gravou 4 itens", t.includes("4 itens novos gravados"), t);
    let pl = readPlanilha();
    check("planilha com System Type, Length e sem duplicados", pl.head.includes("System Type") && pl.head.includes("Length") && pl.rows.length === 4 && new Set(pl.keys).size === 4, [pl.head, pl.keys]);
    check("Length das listas = soma da coluna Module Length (ML)", pl.by["boq:Obra_Sales_BoQ_List_R15|10"].Length === "0.9" && pl.by["900|10"].Length === "0.78", [pl.by["boq:Obra_Sales_BoQ_List_R15|10"], pl.by["900|10"]]);
    const obra = pl.by["boq:Obra_Sales_BoQ_List_R15|10"];
    check("obra: data da Order Date da REV02, comprimento da REV02", obra && obra["Created On"] === "06/08/2026" && obra.AT_MCP2_MOD_LEN_M === "900" && obra["System Type"] === "R24V" && obra.AT_MCP2_RD_POW_M === "35", obra);
    check("obra, item 20: data em texto 7/2/2026", pl.by["boq:Obra_Sales_BoQ_List_R15|20"]["Created On"] === "07/02/2026", pl.by["boq:Obra_Sales_BoQ_List_R15|20"]);
    check("pedido com o número do SAP", pl.by["900|10"] && pl.by["900|10"]["Arquivo Origem"] === "Pedido_Sales_BoQ_List_R15_REV01.xlsm", pl.keys);

    // 2. SAP: o item 900/10 já está, vindo da lista; o SAP vale mais e atualiza.
    await page.click('[data-kind="sap"]');
    await idle();
    check("aba SAP sem pasta ainda", await page.isVisible("#empty"));
    await openFolder(sapDir);
    // Cada aba tem a sua planilha: o SAP ainda não tem, e os itens das listas não aparecem como já gravados.
    check("a aba SAP não usa a planilha das listas sem pedir", (await primary()).trim() === "Escolher planilha…" && !(await model(() => window.cbaModel.planilha)), await primary());
    const askSame = async () => {
      fs.writeFileSync(path.join(out, ".planilha"), planilha);
      await page.click("#primary");
      await page.waitForSelector("#confirm:not([hidden])");
      return page.textContent("#confirm");
    };
    let ask = await askSame();
    check("a mesma planilha das listas: pergunta se junta as 2 operações", ask.includes("As duas abas estão usando a mesma planilha") &&
      ask.includes("Deseja adicionar os dados das 2 operações juntos") && ask.includes("Não, cada uma com a sua"), ask);
    await page.click("#confirm-no");
    check("sem juntar, o SAP continua sem planilha", !(await model(() => window.cbaModel.planilha)) && (await toast()).includes("cada aba grava na sua planilha"));
    ask = await askSame();
    await page.click("#confirm-yes");
    await page.waitForFunction(() => window.cbaModel.planilha && window.cbaModel.planilha.juntas);
    check("juntas: a planilha diz que guarda as duas abas", (await page.textContent("#planilha-card")).includes("Junto com as listas BoQ"));
    await idle();
    check("botão: 3 novos e 1 a atualizar", (await primary()).trim() === "Gravar 3 novos e atualizar 1", await primary());

    // Conferir sem gravar: o painel do Power BI hoje e depois, e a planilha não muda.
    const stamp = (f) => (fs.existsSync(f) ? crypto.createHash("sha256").update(fs.readFileSync(f)).digest("hex") + fs.statSync(f).mtimeMs : "");
    const bak = path.join(out, "Consolidado_CBA.bak.xlsx");
    const antes = stamp(planilha) + stamp(bak);
    await page.click("#conferir");
    await page.waitForFunction(() => window.cbaModel.conference && !window.cbaModel.conference.loading);
    const sub = await page.textContent("#dash-sub");
    check("conferência diz o que o Gravar faria", sub.includes("Nada foi gravado. Gravar faria: 3 itens novos, 1 a atualizar"), sub);
    check("os 14 gráficos do Power BI", (await page.$$("#dash-page .pbi-card")).length === 14);
    const pitch = async () => page.$$eval('#dash-page [data-visual="pitch"] text', (els) => els.map((e) => e.textContent).join(" | "));
    // Na aba do SAP, só as linhas do SAP: as 4 das listas que já estão na planilha não entram nos gráficos.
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
    check("planilha de hoje sem linhas do SAP: os itens das listas não entram", (await pitch()) === "Sem valores", await pitch());
    await page.keyboard.press("Escape");
    check("fecha com Esc", await page.isHidden("#conferencia"));
    check("a conferência não tocou na planilha nem na cópia .bak", stamp(planilha) + stamp(bak) === antes);

    t = await gravar();
    check("gravou e atualizou", t.includes("3 itens novos gravados e 1 item atualizado"), t);
    pl = readPlanilha();
    check("7 itens, sem duplicados", pl.rows.length === 7 && new Set(pl.keys).size === 7, pl.keys);
    const p900 = pl.by["900|10"];
    check("900/10: valores do SAP, e o que só a lista tinha ficou", p900["Arquivo Origem"] === "BR10_06.xlsx" && p900.AT_MCP2_MOD_LEN_M === "1200" && p900.AT_MCP2_PIT_M === "72" &&
      p900.AT_MCP2_RD_INT_TYP === "AI" && p900["System Type"] === "R24V" && p900["SOrg."] === "BR10", p900);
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
    check("Painel diz de onde vêm os números", psub.includes("Consolidado_CBA.xlsx") && psub.includes("4 linhas"), psub);
    const kpis = await page.textContent("#painel-kpis");
    check("Painel: módulos dos 18 materiais AT", kpis.includes("Módulos (18 materiais AT)1") && kpis.includes("Total Length (m)2,7"), kpis);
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
    check("planilha em dia: a lista não muda o que veio do SAP", (await primary()).trim() === "Planilha em dia", await primary());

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
    pl = readPlanilha();
    check("REV03 gravada por cima", t.includes("1 item atualizado") && pl.rows.length === 7 && pl.by["boq:Obra_Sales_BoQ_List_R15|10"].AT_MCP2_MOD_LEN_M === "1000" &&
      pl.by["boq:Obra_Sales_BoQ_List_R15|10"]["Arquivo Origem"] === "Obra_Sales_BoQ_List_R15_REV03.xlsm", [t, pl.by["boq:Obra_Sales_BoQ_List_R15|10"]]);
    // Painel na aba das listas: só as linhas das listas, e o Total Length é a soma da coluna Length (1 + 0,66).
    await page.click("#painel-btn");
    await page.waitForFunction(() => window.cbaModel.painel && window.cbaModel.painel.table);
    const bk = await page.textContent("#painel-kpis"), bs = await page.textContent("#painel-sub");
    check("Painel das listas: só as linhas delas, Total Length da coluna Length", bs.includes("3 linhas") && bk.includes("Total Length (m)1,66"), [bs, bk]);
    await page.keyboard.press("Escape");

    // 5. Regravar todas as listas: o item que veio do SAP continua do SAP.
    await page.click("#regravar");
    await page.waitForSelector("#confirm:not([hidden])");
    await page.evaluate(() => { window.cbaModel.toast = null; });
    await page.click("#confirm-yes");
    t = await toast();
    await idle();
    pl = readPlanilha();
    check("Regravar as listas não passa por cima do SAP", t.includes("3 itens atualizados, 0 novos") && pl.rows.length === 7 && pl.by["900|10"]["Arquivo Origem"] === "BR10_06.xlsx" && pl.by["900|10"].AT_MCP2_MOD_LEN_M === "1200", [t, pl.by["900|10"]]);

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
    check("cópia em Excel com as colunas das listas", copyHead.includes("System Type") && copyHead.includes("Length"), copyHead);
    await page.screenshot({ path: path.join(tmp, "boq.png") });
    await page.reload();
    await idle();
    check("reabre na aba BoQ, na pasta das listas", (await model(() => [window.cbaModel.kind, window.cbaModel.files.length].join())) === "boq,4");
    check("as duas listas de colunas ficam guardadas", await model(() => window.cbaModel.settings.boqColumns.includes("System Type") && !window.cbaModel.settings.columns.includes("System Type")));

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
      .map((r) => [r.Item, r.Material, r["Order Quantity"], CBA.serialToText(r["Created On"]), r.c.get("AT_MCP2_MOD_LEN_M")].join(" | ")));
    check("BoQ_Grouped: só ela, Order Date de cima e a posição 120 somada", JSON.stringify(maxcam) ===
      JSON.stringify(["10 | AT-RM8320-E2 | 1 | 02/07/2026 | 1626", "120 | AT-RM8811-E3 | 13 | 02/07/2026 | 484"]), maxcam);
    const read = await page.textContent("#issues-list");
    const cut = await page.$$eval("#grid tbody td", (tds) => tds.filter((td) => /Sales_BoQ_List/.test(td.textContent) && td.scrollWidth > td.clientWidth).length);
    check("Arquivo Origem com o nome inteiro do arquivo", cut === 0, cut);
    check("diz qual aba leu em cada lista", read.includes('Lida a aba "BoQ_Grouped_02072026 145339": a BoQ_Grouped.') &&
      read.includes('Lida a aba "BoQ": a aba protegida (com cadeado).'), read);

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

    // 9. Quem já usava uma planilha só para as duas abas (até a 1.9.1): a aba das listas pergunta se junta.
    await page.goto("about:blank");
    const cfg9 = JSON.parse(fs.readFileSync(path.join(tmp, "config.json"), "utf8"));
    delete cfg9.juntas;
    cfg9.boqPlanilha = "";
    cfg9.kind = "boq";
    const cfg9Path = path.join(tmp, "config-antiga.json");
    fs.writeFileSync(cfg9Path, JSON.stringify(cfg9));
    const old = spawn(exe, ["-addr", "127.0.0.1:0", "-config", cfg9Path, "-out", out], { stdio: ["ignore", "pipe", "inherit"] });
    const oldUrl = await new Promise((resolve) => old.stdout.once("data", (d) => resolve(String(d).trim().split("\n")[0])));
    await page.goto(oldUrl);
    await page.waitForSelector("#confirm:not([hidden])");
    check("planilha de antes: pergunta se junta as 2 operações", (await page.textContent("#confirm")).includes("Os arquivos do SAP já gravam em Consolidado_CBA.xlsx"));
    await page.click("#confirm-no");
    await page.waitForFunction(() => window.cbaModel.toast && window.cbaModel.toast.text.includes("Cada aba grava na sua planilha"));
    const cfgNo = JSON.parse(fs.readFileSync(cfg9Path, "utf8"));
    old.kill();
    check("não: as listas ficam sem planilha até escolher uma", cfgNo.juntas === false && !cfgNo.boqPlanilha && cfgNo.planilha === planilha &&
      (await page.textContent("#planilha-card")).includes("Nenhuma planilha"), cfgNo);

    check("sem erros na página", errors.length === 0, errors);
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
