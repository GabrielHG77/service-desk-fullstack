// Tela do Consolidador CBA, organizada como um app SwiftUI:
// - AppModel é o view model "@Observable": cada view registra as propriedades que lê e só é redesenhada quando uma delas muda;
// - as fontes de dados (pasta real e exemplo) e a ponte com o Windows entram por injeção, como @Environment;
// - views pequenas e separadas (barra lateral, toolbar, cards, tabela, sheet de ajustes), e a tabela é "lazy":
//   só desenha as linhas visíveis, como um LazyVStack.
"use strict";
(() => {
const { CBA, XLSX, CBA_DASH, CBA_PDF } = window;

const $ = (id) => document.getElementById(id);
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const tick = () => new Promise((r) => setTimeout(r, 0));
// Quantos arquivos o programa lê ao mesmo tempo: um por núcleo, deixando um para a janela.
const READERS = Math.max(2, Math.min(4, (navigator.hardwareConcurrency || 4) - 1));
const fmtInt = (n) => n.toLocaleString("pt-BR");
const plural = (n, one, many) => `${fmtInt(n)} ${n === 1 ? one : many}`;
const fold = (s) => s.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
const collator = new Intl.Collator("pt-BR", { numeric: true, sensitivity: "base" });
const baseName = (p) => p.split(/[\\/]/).filter(Boolean).pop() || p;
const themeOf = (t) => (t === "light" || t === "dark" ? t : "auto");
const hasValue = (v) => v != null && String(v).trim() !== "";
// As linhas da tabela prontas para a planilha, uma por item (Sales Doc. + Item): se um item veio em mais de uma
// linha, cada coluna fica com o primeiro valor que alguma delas tem. Nenhum valor dos arquivos fica de fora.
function itemValues(res, rows) {
  const byKey = new Map();
  for (const r of rows) {
    const k = rowKey(r);
    if (!k) continue;
    const v = res.cols.map((c) => CBA.cellValue(r, c));
    const prev = byKey.get(k);
    if (!prev) byKey.set(k, v);
    else v.forEach((x, i) => { if (!hasValue(prev[i]) && hasValue(x)) prev[i] = x; });
  }
  return [...byKey.values()];
}
// A coluna i da linha tem algo na planilha? mask vem de readPlanilha: dígitos hexadecimais, 4 colunas cada.
const filledAt = (mask, i) => i >= 0 && (i >> 2) < mask.length && ((parseInt(mask[i >> 2], 16) >> (i & 3)) & 1) === 1;
function today() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

// Chave de um item na planilha (Sales Doc. + Item, ou a lista BoQ + Item), igual ao planilha.go.
const rowKey = (r) => CBA.rowKey(r);
// Arquivo Origem de uma linha da planilha que veio de uma lista BoQ (Sales BoQ List).
const fromBoq = (origin) => /boq/i.test(origin || "");
// O SAP vale mais que uma lista BoQ, e a revisão mais nova de uma lista mais que a mais velha: com um item que já está
// na planilha, wins diz se a linha r passa por cima do que veio de origin; keeps, se só pode completar (mesmo no Regravar).
function wins(r, origin) {
  if (r.rev === undefined || !fromBoq(origin)) return false;
  const o = r["Arquivo Origem"];
  return CBA.boqList(o) === CBA.boqList(origin) && CBA.boqRev(o) > CBA.boqRev(origin);
}
function keeps(r, origin) {
  if (r.rev === undefined || !fromBoq(origin)) return false;
  const o = r["Arquivo Origem"];
  return CBA.boqList(o) === CBA.boqList(origin) && CBA.boqRev(o) < CBA.boqRev(origin);
}
// Os dois tipos de leitura: a aba Data do SAP (pivot das características) e as listas BoQ, já organizadas.
const KINDS = {
  sap: { label: "SAP", folderHint: "Escolha a pasta DadosCBA.", placeholder: "Y:\\BR10\\…\\Dashboard\\2026\\DadosCBA",
    intro: "Selecione a pasta <b>DadosCBA</b>. O app lê a aba Data de cada Excel, transforma as características em colunas e junta tudo em uma tabela. Da próxima vez ele já abre nessa pasta." },
  boq: { label: "BoQ", folderHint: "Escolha a pasta das listas BoQ.", placeholder: "Y:\\…\\Sales BoQ List",
    intro: "Selecione a pasta com as <b>listas BoQ</b> (Sales BoQ List .xlsm). O app lê a aba BoQ de cada lista, que já vem organizada, um item por linha, e a data do alto da aba. Da próxima vez ele já abre nessa pasta." }
};

// Ícones no estilo SF Symbols.
const ICON = {
  folder: '<path fill="currentColor" d="M2 5.75C2 4.78 2.78 4 3.75 4h3.6c.46 0 .9.19 1.23.52L9.9 5.8h6.35c.97 0 1.75.78 1.75 1.75v7.7c0 .97-.78 1.75-1.75 1.75H3.75C2.78 17 2 16.22 2 15.25z"/>',
  table: '<rect x="2.75" y="3.75" width="14.5" height="12.5" rx="2.2" fill="none" stroke="currentColor" stroke-width="1.5"/><path stroke="currentColor" stroke-width="1.5" d="M2.75 8h14.5M2.75 12.1h14.5M7.6 8v8.25M12.4 8v8.25"/>',
  doc: '<path fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round" d="M5.5 2.75h5.4l3.6 3.6v9.4c0 .83-.67 1.5-1.5 1.5H5.5c-.83 0-1.5-.67-1.5-1.5V4.25c0-.83.67-1.5 1.5-1.5z"/><path fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round" d="M10.75 2.9v3.6h3.6"/>',
  ok: '<circle cx="10" cy="10" r="7.5" fill="currentColor"/><path fill="none" stroke="#fff" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" d="m6.6 10.2 2.3 2.3 4.5-4.8"/>',
  warn: '<path fill="currentColor" d="M8.68 3.2a1.5 1.5 0 0 1 2.64 0l6.2 11.1A1.5 1.5 0 0 1 16.2 16.5H3.8a1.5 1.5 0 0 1-1.32-2.2z"/><path stroke="#fff" stroke-width="1.7" stroke-linecap="round" d="M10 7.4v3.8"/><circle cx="10" cy="13.7" r="1" fill="#fff"/>',
  error: '<path fill="currentColor" d="M7.1 2.5h5.8l4.6 4.6v5.8l-4.6 4.6H7.1l-4.6-4.6V7.1z"/><path stroke="#fff" stroke-width="1.7" stroke-linecap="round" d="m7.6 7.6 4.8 4.8m0-4.8-4.8 4.8"/>',
  info: '<circle cx="10" cy="10" r="7.5" fill="currentColor"/><path stroke="#fff" stroke-width="1.7" stroke-linecap="round" d="M10 9.2v4.6"/><circle cx="10" cy="6.6" r="1" fill="#fff"/>',
  skip: '<circle cx="10" cy="10" r="6.75" fill="none" stroke="currentColor" stroke-width="1.5"/><path stroke="currentColor" stroke-width="1.5" stroke-linecap="round" d="M6.9 10h6.2"/>',
  chevron: '<path fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" d="m7.5 4.5 5.5 5.5-5.5 5.5"/>',
  up: '<path fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" d="m5 12.5 5-5 5 5"/>',
  down: '<path fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" d="m5 7.5 5 5 5-5"/>'
};
const icon = (name, cls = "") => `<svg class="sym ${cls}" viewBox="0 0 20 20" aria-hidden="true">${ICON[name]}</svg>`;
const STATUS_ICON = {
  ok: () => icon("ok", "tint-green"), warn: () => icon("warn", "tint-orange"), error: () => icon("error", "tint-red"),
  temp: () => icon("skip", "tint-gray"), pending: () => icon("doc", "tint-gray"), reading: () => '<span class="spinner"></span>'
};

// ---------- Observation ----------

// Como @Observable: rastreia cada propriedade; uma view registra as que lê e é redesenhada uma vez por mudança.
function observable(obj, keys) {
  const values = {};
  const subs = new Map();
  let dirty = new Set();
  let queued = false;
  const flush = () => {
    queued = false;
    const changed = dirty;
    dirty = new Set();
    const run = new Set();
    for (const k of changed) for (const view of subs.get(k) || []) run.add(view);
    for (const view of run) view();
  };
  for (const k of keys) {
    values[k] = obj[k];
    Object.defineProperty(obj, k, {
      enumerable: true,
      get: () => values[k],
      set: (v) => {
        if (Object.is(values[k], v)) return;
        values[k] = v;
        dirty.add(k);
        if (!queued) { queued = true; queueMicrotask(flush); }
      }
    });
  }
  obj.observe = (reads, view) => {
    for (const k of reads) {
      if (!subs.has(k)) subs.set(k, new Set());
      subs.get(k).add(view);
    }
    view();
  };
}

// ---------- dependências (injetadas no modelo, como @Environment) ----------

// Ponte com o programa do Windows: pasta, leitura dos arquivos e janelas de salvar.
class NativeBridge {
  constructor(token) { this.token = token; }
  async call(method, path, body, raw) {
    const headers = { "X-Token": this.token };
    if (body && !raw) headers["Content-Type"] = "application/json";
    let res;
    try {
      res = await fetch(path, { method, headers, body: raw ? body : body ? JSON.stringify(body) : undefined });
    } catch (err) {
      throw Object.assign(new Error("O app perdeu a conexão com o programa. Feche e abra de novo."), { transient: true });
    }
    if (!res.ok) {
      let msg = `Erro ${res.status}.`;
      try { msg = (await res.json()).error || msg; } catch (e) { /* sem corpo */ }
      throw Object.assign(new Error(msg), { user: true, status: res.status, transient: res.status === 409 });
    }
    return res;
  }
  async json(method, path, body) {
    const res = await this.call(method, path, body);
    return res.status === 204 ? null : res.json();
  }
  config() { return this.json("GET", "/api/config"); }
  // Adicionar coluna: as primeiras linhas de uma aba de um arquivo (para clicar na célula) e os valores de uma coluna
  // adicionada num arquivo ([Sales Doc., Item, valor] de cada linha abaixo da célula).
  cells(id, kind, sheet, main) {
    return this.json("GET", `/api/celulas?id=${encodeURIComponent(id)}&kind=${kind}&sheet=${encodeURIComponent(sheet || "")}&main=${encodeURIComponent(main || "")}`);
  }
  column(id, kind, def, main) {
    return this.json("GET", `/api/coluna?id=${encodeURIComponent(id)}&kind=${kind}&sheet=${encodeURIComponent(def.sheet || "")}&col=${def.col}&row=${def.row}` +
      `${def.index != null ? `&idx=${def.index}` : ""}&main=${encodeURIComponent(main || "")}`);
  }
  saveConfig(c) { return this.json("PUT", "/api/config", c); }
  async pickFolder(kind) { const r = await this.json("POST", "/api/pick-folder?kind=" + kind); return r.cancelled ? null : r.path; }
  scan(path, kind) { return this.json("GET", `/api/scan?kind=${kind}&path=${encodeURIComponent(path)}`); }
  // A aba inteira, linha por linha (grid.go), para as listas BoQ; ou o problema do arquivo.
  async grid(id, sheet, spec) {
    const r = await this.json("GET", `/api/grid?id=${encodeURIComponent(id)}&sheet=${encodeURIComponent(sheet)}${specQuery(spec)}`);
    return r.problem ? { error: r.problem, sheets: r.sheets || [] } : { grid: r, note: r.note || null };
  }
  // A aba já lida pelo programa, só com as colunas que a consolidação usa (ver sheet.go); ou o problema do arquivo.
  async sheet(id, sheet, spec) {
    const res = await this.call("GET", `/api/sheet?id=${encodeURIComponent(id)}&sheet=${encodeURIComponent(sheet)}${specQuery(spec)}`);
    if ((res.headers.get("Content-Type") || "").startsWith("application/json")) { const j = await res.json(); return { error: j.problem, sheets: j.sheets || [] }; }
    return CBA.decodeTable(await res.arrayBuffer());
  }
  // bytes prontos (CSV) ou a tabela, que o programa transforma em Excel (exportTable em core.js).
  async exportFile(name, kind, body) {
    const res = await this.call("POST", `/api/export?kind=${kind}&name=${encodeURIComponent(name)}`, body, body instanceof Uint8Array);
    const r = await res.json();
    return r.cancelled ? null : r.path;
  }
  open(path) { return this.json("POST", "/api/open", { path }); }
  reveal(path) { return this.json("POST", "/api/reveal", { path }); }
  ping() { return this.call("POST", "/api/ping").catch(() => {}); }
  // Cada aba (kind: sap ou boq) grava na sua planilha; as duas nunca usam o mesmo arquivo.
  planilha(kind) { return this.json("GET", "/api/planilha?kind=" + kind); }
  async choosePlanilha(kind) { const r = await this.json("POST", "/api/planilha/escolher?kind=" + kind); return r.cancelled ? null : r; }
  gravar(body, kind) { return this.json("POST", "/api/planilha/gravar?kind=" + kind, body); }
  // O mesmo pedido do Gravar, feito numa cópia na memória: o que mudaria e o painel antes e depois (dash.go).
  conferir(body, kind) { return this.json("POST", "/api/planilha/conferir?kind=" + kind, body); }
  // A tabela que o Power BI lê, da planilha como está, para o Painel (dash.go).
  painel(kind) { return this.json("GET", "/api/planilha/painel?kind=" + kind); }
  // A atualização do próprio app (update.go): o que há, e Reiniciar agora.
  update() { return this.json("GET", "/api/update"); }
  applyUpdate() { return this.json("POST", "/api/update/aplicar"); }
  // Excluir (excluir.go): a célula, a linha ou a coluna, nos arquivos de origem (pelos ids da leitura) e na planilha.
  excluir(body, kind) { return this.json("POST", "/api/excluir?kind=" + kind, body); }
  organizar(columns, drop, backup, kind) { return this.json("POST", "/api/planilha/organizar?kind=" + kind, { columns, drop, backup }); }
}

// Duas fontes com o mesmo formato, como um repositório com uma implementação real e uma de exemplo (a "preview").
// A aba escolhida para o arquivo e as regras da aba (sheetpick.go), no pedido de leitura.
function specQuery(spec) {
  if (!spec) return "";
  return (spec.pick ? `&pick=${encodeURIComponent(spec.pick)}` : "") + (spec.rules && spec.rules.length ? `&rules=${encodeURIComponent(JSON.stringify(spec.rules))}` : "");
}

class FolderSource {
  constructor(native, path, kind) { this.native = native; this.path = path; this.kind = kind; }
  list() { return this.native.scan(this.path, this.kind); }
  // Lista BoQ: o programa escolhe a aba (a protegida, senão a BoQ_Grouped; ver boqSheet em grid.go).
  load(file, sheet, spec) { return this.kind === "boq" ? this.native.grid(file.id, "", spec) : this.native.sheet(file.id, sheet, spec); }
}

class SampleSource {
  constructor(kind) { this.kind = kind; this.files = kind === "boq" ? CBA.SAMPLE_BOQ : CBA.SAMPLE_FILES; }
  async list() {
    const files = this.files.map((s, i) => ({ id: "s" + (i + 1), rel: s.rel, name: baseName(s.rel), size: 0, modified: 0, temp: !!s.temp }));
    return { folder: "", files, other: 0, truncated: false };
  }
  async load(file, sheet) {
    const f = this.files.find((s) => s.rel === file.rel);
    if (this.kind === "boq") return { grid: { sheet: CBA.BOQ_SHEET, date1904: false, rows: f.grid } };
    return CBA.readWorkbook(XLSX, CBA.sampleBytes(XLSX, f.aoa), sheet);
  }
}

// ---------- view model ----------

class AppModel {
  constructor(native) {
    this.native = native;
    this.source = null;
    this.cache = new Map();
    this.run = 0;
    this.phase = "start";      // start | empty | failed | ready
    this.mode = "none";        // none | folder | sample
    this.kind = "sap";         // sap | boq: a aba Data do SAP ou as listas BoQ, cada uma com a sua pasta
    this.folders = { sap: "", boq: "" };
    this.available = { sap: [], boq: [] }; // as colunas que os arquivos de cada processo trouxeram (para os Ajustes)
    this.folder = "";
    this.failure = "";
    this.files = [];
    this.other = 0;
    this.truncated = false;
    this.busy = false;
    this.progress = "";
    this.result = null;
    this.updatedAt = null;
    this.selection = null;     // null = todos os arquivos; senão, os caminhos relativos marcados (estáveis entre leituras)
    this.anchor = null;        // último arquivo clicado, para o Shift+clique
    this.search = "";
    this.sort = null;          // { col, dir: "asc" | "desc" }
    // o tema já vem na página (data-theme), para não piscar claro antes de ler os ajustes
    this.settings = { ...CBA.defaultSettings(), theme: themeOf(document.documentElement.dataset.theme) };
    this.settingsOpen = false;
    this.addCol = null;          // Adicionar coluna aberta
    this.abas = null;            // Aba lida de cada arquivo aberta ({ query })
    this.colCache = new Map();   // os valores de cada coluna adicionada, por arquivo
    this.toast = null;
    this.planilha = null;      // { path, exists, rows, keys: Map "doc|item" -> arquivo, error }
    this.show = "all";         // all | new | saved: filtro da tabela
    this.colFilters = {};      // Filtrar: coluna -> os valores (como aparecem na tabela) que ficam
    this.confirm = null;       // pergunta aberta antes de regravar
    this.conference = null;    // Conferir sem gravar: { loading } ou { before, after, result, view }
    this.painel = null;        // Painel: { loading } ou { table, filters } ou { error }
    this.update = null;        // a atualização do app: { current, latest, ready, busy, previous, error }
    this.pdfs = {};            // Exportar PDF do Painel e do Conferir: cada view registra como faz o seu
    observable(this, ["phase", "mode", "kind", "available", "folder", "failure", "files", "busy", "progress", "result", "updatedAt",
      "selection", "search", "sort", "settings", "settingsOpen", "addCol", "abas", "toast", "planilha", "show", "colFilters", "confirm", "conference", "painel", "update"]);
  }

  // Como .task {}: roda uma vez quando a tela aparece.
  async start() {
    try {
      const c = await this.native.config();
      const d = CBA.defaultSettings();
      this.settings = {
        sheet: c.sheet || d.sheet,
        decimal: c.decimal === "." ? "." : ",",
        // A ordem das colunas e as desmarcadas de cada aba (todas as colunas lidas entram, menos as desmarcadas).
        columns: CBA.cleanColumns(Array.isArray(c.columns) && c.columns.length ? c.columns : d.columns),
        hidden: CBA.cleanColumns(c.hidden),
        boqColumns: CBA.cleanColumns(c.boqColumns),
        boqHidden: CBA.cleanColumns(c.boqHidden),
        // A aba lida de cada arquivo (escolhida à mão) e as regras que escolhem a aba, de cada aba do app.
        sheetPicks: c.sheetPicks && typeof c.sheetPicks === "object" ? c.sheetPicks : {},
        sheetRules: Array.isArray(c.sheetRules) ? c.sheetRules : [],
        boqSheetPicks: c.boqSheetPicks && typeof c.boqSheetPicks === "object" ? c.boqSheetPicks : {},
        boqSheetRules: Array.isArray(c.boqSheetRules) ? c.boqSheetRules : [],
        // As colunas adicionadas pela célula (Adicionar coluna), de cada aba.
        added: Array.isArray(c.added) ? c.added : [],
        boqAdded: Array.isArray(c.boqAdded) ? c.boqAdded : [],
        repeated: c.repeated === "all" ? "all" : "first",
        backup: c.backup !== false,
        theme: themeOf(c.theme),
        kind: c.kind === "boq" ? "boq" : "sap",
        autoUpdate: c.autoUpdate !== false,
        visuals: c.visuals && typeof c.visuals === "object" ? c.visuals : {},
        boqVisuals: c.boqVisuals && typeof c.boqVisuals === "object" ? c.boqVisuals : {}
      };
      this.watchUpdates();
      this.watchFolder();
      this.kind = this.settings.kind;
      this.folders = { sap: c.folder || "", boq: c.boqFolder || "" };
      await this.loadPlanilha();
      if (this.folders[this.kind]) return this.openFolder(this.folders[this.kind]);
    } catch (err) {
      this.notify(err.message, "error");
    }
    this.phase = "empty";
  }

  async chooseFolder() {
    try {
      const path = await this.native.pickFolder(this.kind);
      if (path) await this.openFolder(path);
    } catch (err) {
      this.notify(err.message, "error");
    }
  }

  async openFolder(path) {
    this.source = new FolderSource(this.native, path, this.kind);
    this.mode = "folder";
    this.folder = path;
    this.folders = { ...this.folders, [this.kind]: path };
    this.selection = null;
    await this.refresh();
  }

  // Troca entre a leitura do SAP e a das listas BoQ: cada uma abre a sua pasta, e a planilha é a mesma.
  async switchKind(kind) {
    if (kind === this.kind || !KINDS[kind]) return;
    this.run++; // a leitura da outra aba, se estiver no meio, para
    this.kind = kind;
    this.settings = { ...this.settings, kind };
    this.native.saveConfig(this.settings).catch((err) => this.notify(err.message, "error"));
    this.source = null;
    this.busy = false;
    this.progress = "";
    this.files = [];
    this.result = null;
    this.selection = null;
    this.anchor = null;
    this.search = "";
    this.sort = null;
    this.show = "all";
    this.colFilters = {};
    this.planilha = null;
    this.busy = true;
    this.progress = "Abrindo a planilha…";
    await this.loadPlanilha(); // cada aba tem a sua planilha (ou a mesma, se a pessoa juntou)
    if (kind !== this.kind) return;
    this.busy = false;
    this.progress = "";
    const path = this.folders[kind];
    if (path) return this.openFolder(path);
    this.mode = "none";
    this.folder = "";
    this.phase = "empty";
  }

  async showSample() {
    this.source = new SampleSource(this.kind);
    this.mode = "sample";
    this.folder = "";
    this.selection = null;
    await this.refresh();
  }

  async refresh() {
    if (!this.source) return this.chooseFolder();
    const run = ++this.run;
    this.busy = true;
    this.progress = "Lendo a pasta…";
    if (this.planilha) await this.loadPlanilha(); // alguém pode ter gravado nela desde a última vez
    let list;
    try {
      list = await this.source.list();
    } catch (err) {
      if (run !== this.run) return;
      this.busy = false;
      this.progress = "";
      this.failure = err.message;
      this.phase = "failed";
      return;
    }
    if (run !== this.run) return;
    this.other = list.other;
    this.truncated = !!list.truncated;
    this.files = list.files.map((f) => ({ ...f, status: f.temp ? "temp" : "pending", note: "", rows: 0 }));
    if (this.selection) {
      const left = this.selection.filter((rel) => this.files.some((f) => f.rel === rel));
      this.selection = left.length || !this.selection.length ? left : null;
    }
    this.phase = "ready";
    await this.consolidate(run);
  }

  async consolidate(run = ++this.run) {
    const s = this.settings;
    const files = this.files.map((f) => ({ ...f }));
    const todo = files.filter((f) => !f.temp);
    const kind = this.kind;
    const specOf = (f) => ({ pick: (s[this.picksKey(kind)] || {})[f.rel] || "", rules: s[this.rulesKey(kind)] || [] });
    const keyOf = (f) => [kind, this.mode, f.rel, f.size, f.modified, kind === "boq" ? "boq" : s.sheet, JSON.stringify(specOf(f))].join("\u0000");
    const done = new Array(todo.length); // por arquivo, na ordem da pasta: { part, msgs }
    this.busy = true;
    const settle = (i, data) => {
      const f = todo[i];
      // As abas do arquivo, a lida e por quê: para a janela de escolher a aba.
      f.sheets = data.sheets || (data.grid && data.grid.sheets) || [];
      f.sheetRead = data.sheet || (data.grid && data.grid.sheet) || "";
      f.sheetWhy = data.why || (data.grid && data.grid.reason) || "";
      const fail = (text) => {
        f.status = "error"; f.note = text; f.rows = 0;
        done[i] = { msgs: [{ level: "error", file: f.rel, text }] };
      };
      if (data.error) return fail(data.error);
      try {
        const p = kind === "boq" ? CBA.processBoq(data.grid, f.name, s) : CBA.processSheet(data.table, f.name, data.date1904, s);
        for (const r of p.rows) r.file = f.rel;
        if (data.note) p.msgs.unshift({ level: "info", text: data.note });
        f.status = p.msgs.some((m) => m.level === "warn") ? "warn" : "ok";
        f.rows = p.rows.length;
        done[i] = { part: p, msgs: p.msgs.map((m) => ({ ...m, file: f.rel })) };
      } catch (err) {
        fail(err.user ? err.message : "Erro inesperado: " + err.message);
      }
    };
    // Os que já estão na memória (um ajuste, um Atualizar): um por vez, deixando a tela se desenhar entre eles.
    const waiting = [];
    for (let i = 0; i < todo.length; i++) {
      const data = this.cache.get(keyOf(todo[i]));
      if (!data) { waiting.push(i); continue; }
      settle(i, data);
      if (i + 1 < todo.length) {
        await tick();
        if (run !== this.run) return;
      }
    }

    // Os que não estão na memória: alguns ao mesmo tempo, cada um lido pelo programa num núcleo do processador.
    // Cada arquivo entra na tabela assim que chega; a tela continua respondendo enquanto os outros são lidos.
    let next = 0, read = 0;
    const report = () => {
      this.progress = waiting.length === 1
        ? `Lendo ${todo[waiting[0]].name}…`
        : `Lendo ${fmtInt(waiting.length)} arquivos: ${fmtInt(read)} ${read === 1 ? "pronto" : "prontos"}`;
      this.files = files.map((x) => ({ ...x }));
    };
    const reader = async () => {
      while (next < waiting.length && run === this.run) {
        const i = waiting[next++], f = todo[i];
        f.status = "reading";
        report();
        let data;
        try { data = await this.source.load(f, s.sheet, specOf(f)); }
        catch (err) {
          // Um erro do pedido (arquivo bloqueado, conexão), e não do arquivo, não fica guardado: um arquivo bloqueado
          // agora pode abrir no próximo Atualizar.
          const transient = !!err.transient || err.status !== undefined;
          data = { error: err.user || err.transient ? err.message : CBA.readError(err), transient };
        }
        if (run !== this.run) return;
        if (!data.transient) this.cache.set(keyOf(f), data);
        settle(i, data);
        read++;
        report();
        await tick();
      }
    };
    if (waiting.length) {
      report();
      await tick();
      await Promise.all(Array.from({ length: Math.min(READERS, waiting.length) }, reader));
      if (run !== this.run) return;
    }
    if (this.mode === "folder" && this.addedCols(kind).length) {
      await this.applyAdded(kind, todo, done, keyOf, s.sheet, run);
      if (run !== this.run) return;
    }
    const parts = done.filter((d) => d.part).map((d) => d.part);
    const msgs = done.flatMap((d) => d.msgs);

    // Em quais arquivos está cada item, e que colunas cada arquivo tem: o Excluir muda todos os arquivos que têm o
    // item (as revisões de uma lista, um item em duas exportações), senão ele voltaria na próxima leitura.
    const keyFiles = new Map(), fileCols = new Map();
    for (const p of parts) for (const r of p.rows) {
      const k = rowKey(r);
      if (!k) continue;
      if (!keyFiles.has(k)) keyFiles.set(k, new Set());
      keyFiles.get(k).add(r.file);
      if (!fileCols.has(r.file)) fileCols.set(r.file, new Set([...CBA.BASE_COLS, ...p.chars]));
    }
    const res = CBA.combine(parts, s, kind);
    res.keyFiles = keyFiles;
    res.fileCols = fileCols;
    res.fileCount = parts.length;
    res.kind = kind;
    if (parts.length) this.available = { ...this.available, [kind]: res.present };
    for (const text of res.notes) msgs.push({ level: "info", text });
    for (const f of files) if (f.temp) msgs.push({ level: "info", file: f.rel, text: "Ignorado: é o arquivo temporário que o Excel cria enquanto alguém está com o original aberto." });
    if (this.other) msgs.push({ level: "info", text: `${plural(this.other, "arquivo de outro tipo foi ignorado", "arquivos de outros tipos foram ignorados")}. Só entram .xlsx e .xlsm.` });
    if (this.truncated) msgs.push({ level: "warn", text: `A pasta tem arquivos demais e só uma parte foi lida. ${kind === "boq" ? "Escolha a pasta das listas BoQ" : "Escolha a pasta DadosCBA"}, não o drive inteiro.` });
    res.msgs = msgs;

    this.files = files;
    this.result = res;
    this.busy = false;
    this.progress = "";
    this.updatedAt = new Date();
  }

  // ---------- Aba lida de cada arquivo ----------

  picksKey(kind = this.kind) { return kind === "boq" ? "boqSheetPicks" : "sheetPicks"; }
  rulesKey(kind = this.kind) { return kind === "boq" ? "boqSheetRules" : "sheetRules"; }
  sheetPicks() { return this.settings[this.picksKey()] || {}; }
  sheetRules() { return this.settings[this.rulesKey()] || []; }
  openAbas(query = "") {
    if (this.mode !== "folder") { this.notify("Abra uma pasta para escolher a aba de cada arquivo.", "info"); return; }
    this.settingsOpen = false;
    this.abas = { query };
  }
  // A aba de alguns arquivos (sheet ""= volta ao automático: as regras e o padrão do app).
  setSheetPick(rels, sheet) {
    const picks = { ...this.sheetPicks() };
    for (const rel of rels) { if (sheet) picks[rel] = sheet; else delete picks[rel]; }
    this.updateSettings({ [this.picksKey()]: picks });
  }
  setSheetRules(rules) { this.updateSettings({ [this.rulesKey()]: rules }); }

  // ---------- Adicionar coluna ----------

  addedKey(kind = this.kind) { return kind === "boq" ? "boqAdded" : "added"; }
  addedCols(kind = this.kind) { return this.settings[this.addedKey(kind)] || []; }
  openAddCol() {
    if (this.mode !== "folder" || !this.files.some((f) => !f.temp)) {
      this.notify(`Abra a pasta ${this.kind === "boq" ? "das listas BoQ" : "dos arquivos do SAP"} para escolher a célula num dos arquivos.`, "info");
      return;
    }
    this.settingsOpen = false;
    this.addCol = { at: Date.now() };
  }
  // Guarda a coluna (nome, aba, coluna e linha da primeira célula); devolve o problema, se houver.
  saveAddedCol(def) {
    const name = String(def.name || "").replace(/\s+/g, " ").trim();
    if (!name) return "Dê um nome para a coluna.";
    const taken = [...CBA.BASE_COLS, ...(this.available[this.kind] || []), ...this.addedCols().map((d) => d.name)];
    if (taken.some((c) => CBA.canon(c) === CBA.canon(name))) return `Já existe uma coluna "${name}" nesta aba: escolha outro nome.`;
    const one = def.scope === "arquivo";
    this.updateSettings({ [this.addedKey()]: [...this.addedCols(), { name, sheet: def.sheet, col: def.col, row: def.row,
      scope: one ? "arquivo" : "todos", file: def.file, sheetMode: one ? "nome" : def.sheetMode || "nome", index: def.index }] });
    this.addCol = null;
    this.notify(`Coluna "${name}" adicionada: de ${colLetter(def.col)}${def.row + 1} até o fim da coluna, ${addedWhere({ ...def, scope: one ? "arquivo" : "todos" })}.`, "ok");
    return "";
  }
  removeAddedCol(kind, i) {
    const list = this.addedCols(kind).slice();
    list.splice(i, 1);
    this.updateSettings({ [this.addedKey(kind)]: list });
  }
  // Os valores das colunas adicionadas, arquivo por arquivo: cada um vai para o item da mesma linha (Sales Doc. e Item
  // no SAP, SAP POS Number nas listas); o primeiro valor de um item vale.
  async applyAdded(kind, todo, done, keyOf, sheet, run) {
    const defs = this.addedCols(kind);
    this.progress = "Lendo as colunas adicionadas…";
    const jobs = [];
    todo.forEach((f, i) => { if (done[i] && done[i].part) for (const def of defs) jobs.push([f, done[i], def]); });
    const results = await Promise.all(jobs.map(async ([f, d, def]) => {
      // Só no arquivo dela, ou em todos na mesma posição: a aba pelo nome, a que o app lê de cada um, ou a da mesma posição.
      if (def.scope === "arquivo" && def.file && f.rel !== def.file) return [f, d, def, { skip: true }];
      const mode = def.scope === "arquivo" || f.rel === def.file ? "nome" : def.sheetMode || "nome";
      const ask = mode === "lida" ? { sheet: f.sheetRead } : mode === "posicao" ? { sheet: "", index: def.index || 0 } : { sheet: def.sheet };
      if (mode === "lida" && !f.sheetRead) return [f, d, def, { skip: true }];
      const ck = keyOf(f) + "\u0000" + [ask.sheet, ask.index, def.col, def.row, f.sheetRead || sheet].join("\u0000");
      let r = this.colCache.get(ck);
      if (!r) {
        try { r = await this.native.column(f.id, kind, { ...ask, col: def.col, row: def.row }, f.sheetRead || sheet); if (!r.problem) this.colCache.set(ck, r); }
        catch (err) { r = { problem: err.message }; }
      }
      return [f, d, def, r];
    }));
    if (run !== this.run) return;
    const keyOfRow = (doc, item) => (kind === "boq" ? CBA.keyPart(item) : CBA.keyPart(doc) + "|" + CBA.keyPart(item));
    for (const [f, d, def, r] of results) {
      if (!d.part.chars.includes(def.name)) d.part.chars.push(def.name);
      if (r.skip) continue;
      if (r.problem) { d.msgs.push({ level: "warn", file: f.rel, text: `Coluna adicionada "${def.name}": ${r.problem}` }); continue; }
      if (!r.found) {
        d.msgs.push({ level: "info", file: f.rel, text: def.sheetMode === "posicao" && f.rel !== def.file
          ? `Sem a ${(def.index || 0) + 1}ª aba: a coluna adicionada "${def.name}" ficou em branco.`
          : `Sem a aba "${def.sheet}": a coluna adicionada "${def.name}" ficou em branco.` });
        continue;
      }
      const vals = new Map();
      for (const [doc, item, v] of r.entries) { const k = keyOfRow(doc, item); if (!vals.has(k)) vals.set(k, v); }
      for (const row of d.part.rows) {
        const k = keyOfRow(row["Sales Doc."], row.Item);
        if (vals.has(k) && !hasValue(row.c.get(def.name))) row.c.set(def.name, vals.get(k));
      }
    }
  }

  updateSettings(patch) {
    this.settings = { ...this.settings, ...patch };
    clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(() => this.native.saveConfig(this.settings).catch((err) => this.notify(err.message, "error")), 300);
    // Só o que muda a tabela aberta a refaz: a lista do outro processo, o tema e a cópia .bak não.
    const other = this.kind === "boq" ? ["columns", "hidden", "added", "sheet", "repeated", "sheetPicks", "sheetRules"] : ["boqColumns", "boqHidden", "boqAdded", "boqSheetPicks", "boqSheetRules"];
    if (this.phase !== "ready" || Object.keys(patch).every((k) => k === "backup" || k === "theme" || k === "kind" || k === "autoUpdate" || k === "visuals" || k === "boqVisuals" || other.includes(k))) return;
    // A chave ou o campo mudam na hora; a tabela é refeita logo depois, para a tela poder mostrar a mudança antes
    // (com os arquivos do SAP, refazer leva um ou dois segundos, e com as características fora da lista, mais).
    this.busy = true;
    this.progress = "Aplicando os ajustes…";
    clearTimeout(this.applyTimer);
    this.applyTimer = setTimeout(() => this.consolidate(), 40);
  }
  resetSettings() { this.updateSettings({ ...CBA.defaultSettings(), visuals: {}, boqVisuals: {} }); }
  // As escolhas dos gráficos de cada aba (painel Visualizações): o SAP e as listas BoQ não compartilham nada.
  visualsKey() { return this.kind === "boq" ? "boqVisuals" : "visuals"; }
  visualPicks() { return this.settings[this.visualsKey()] || {}; }

  // O que um gráfico do painel mostra (painel Visualizações): outra coluna, outro tipo, o (Em branco); null volta ao
  // do Power BI. Vale para o Conferir e para o Painel, e fica guardado nos ajustes.
  pickVisual(id, patch) {
    const vis = CBA_DASH.visualsOf(this.kind).find((v) => v.id === id);
    if (!vis) return;
    const all = { ...this.visualPicks() };
    const next = patch ? { ...all[id], ...patch } : {};
    if (!next.col || next.col === vis.col) { delete next.col; delete next.blank; }
    if (!next.type || next.type === vis.type) delete next.type;
    if (!next.blank) delete next.blank;
    if (typeof next.div1000 !== "boolean") delete next.div1000;
    if (Object.keys(next).length) all[id] = next; else delete all[id];
    this.updateSettings({ [this.visualsKey()]: all });
  }

  // O programa procura versão nova sozinho; a tela só acompanha (a cada 15 s, uma pergunta local) e, depois de uma
  // atualização, avisa uma vez de qual versão veio.
  watchUpdates() {
    let told = false;
    const look = async () => {
      try {
        const u = await this.native.update();
        if (!u) return;
        if (u.previous && !told) {
          told = true;
          this.notify(`O app foi atualizado da versão ${u.previous} para a ${u.current}.`, "ok");
        }
        const was = this.update;
        if (!was || was.ready !== u.ready || was.latest !== u.latest || was.busy !== u.busy) this.update = u;
      } catch (err) { /* sem resposta agora: tenta de novo daqui a pouco */ }
    };
    look();
    setInterval(look, 15000);
  }

  // A pasta aberta é conferida sozinha (a cada 20 s e quando a janela volta a ficar em primeiro plano): um arquivo
  // alterado, novo ou que saiu faz a tabela ser lida de novo. Só os arquivos que mudaram são relidos (o resto vem
  // da memória). Nada é gravado sozinho.
  watchFolder() {
    setInterval(() => this.checkFolder(), 20000);
    window.addEventListener("focus", () => this.checkFolder());
  }
  async checkFolder() {
    if (this.checking || this.busy || this.mode !== "folder" || !this.source || this.conference || this.painel || this.confirm || this.phase !== "ready") return;
    this.checking = true;
    const source = this.source;
    try {
      const list = await source.list();
      if (source !== this.source || this.busy) return;
      const sig = (f) => `${f.size}|${f.modified}`;
      // O ~$arquivo que o Excel cria enquanto alguém está com um arquivo aberto não conta.
      const was = new Map(this.files.filter((f) => !f.temp).map((f) => [f.rel, sig(f)]));
      const now = new Map(list.files.filter((f) => !f.temp).map((f) => [f.rel, sig(f)]));
      const changed = [...now].filter(([rel, s]) => was.has(rel) && was.get(rel) !== s).length;
      const added = [...now.keys()].filter((rel) => !was.has(rel)).length;
      const removed = [...was.keys()].filter((rel) => !now.has(rel)).length;
      if (!changed && !added && !removed) return;
      await this.refresh();
      const what = [changed && plural(changed, "arquivo alterado", "arquivos alterados"), added && plural(added, "arquivo novo", "arquivos novos"),
        removed && plural(removed, "arquivo saiu", "arquivos saíram")].filter(Boolean).join(", ");
      this.notify(`A pasta mudou (${what}): a tabela foi lida de novo.`, "info");
    } catch (err) { /* a pasta não respondeu agora (o drive Y: fora do ar): tenta de novo depois */ }
    finally { this.checking = false; }
  }

  // ---------- Excluir ----------

  // O que não se exclui numa célula ou coluna: as colunas que dizem de qual item é a linha e, nas listas BoQ, a Order
  // Date (Created On), que vem do alto da aba.
  canExclude(col) {
    if (["Sales Doc.", "Item", "Arquivo Origem"].includes(col)) return "Esta coluna diz de qual item é a linha: exclua a linha inteira.";
    if (this.kind === "boq" && col === "Created On") return "Na lista BoQ este valor vem do alto da aba (Order Date), não de uma coluna.";
    if (this.addedCols().some((d) => d.name === col)) return "Coluna adicionada pela célula: para tirar, use Ajustes > Colunas adicionadas.";
    return "";
  }
  itemLabel(r) {
    return r["Sales Doc."] != null && r["Sales Doc."] !== "" ? `${r["Sales Doc."]}/${r.Item}` : `${CBA.boqList(r["Arquivo Origem"]) || r["Arquivo Origem"]} · POS ${r.Item}`;
  }
  // Pergunta antes: diz o que sai, de quais arquivos, e onde fica a cópia de antes. ops: [{ what, rows, col }]; várias
  // vão juntas (as células, linhas ou colunas selecionadas), com uma cópia de cada arquivo.
  askExcluir(what, rows, col) { this.askExcluirOps([{ what, rows, col }]); }
  askExcluirOps(ops) {
    const res = this.result;
    if (!res || this.mode !== "folder") return;
    const byRel = new Map(this.files.map((f) => [f.rel, f]));
    const filesOf = (r) => [...(res.keyFiles.get(rowKey(r)) || [r.file])];
    const marked = this.isAll() ? this.selectable() : this.selection;
    for (const op of ops) {
      op.rels = (op.what === "column" ? marked.filter((rel) => (res.fileCols.get(rel) || new Set()).has(op.col))
        : [...new Set(op.rows.flatMap(filesOf))]).filter((rel) => byRel.has(rel));
    }
    ops = ops.filter((op) => op.rels.length);
    if (!ops.length) { this.notify("Nenhum arquivo da pasta tem isso para excluir.", "info"); return; }
    const rels = [...new Set(ops.flatMap((op) => op.rels))];
    const names = rels.map((rel) => byRel.get(rel).name);
    const list = names.length > 4 ? `${names.slice(0, 4).join(", ")} e mais ${fmtInt(names.length - 4)}` : names.join(", ");
    const pl = this.planilha && !this.planilha.error && this.planilha.exists ? this.planilha : null;
    const cells = ops.filter((o) => o.what === "cell"), rowsOps = ops.filter((o) => o.what === "row"), colOps = ops.filter((o) => o.what === "column");
    const nCells = cells.reduce((n, o) => n + o.rows.length, 0), nRows = rowsOps.reduce((n, o) => n + o.rows.length, 0);
    const colNames = colOps.map((o) => o.col);
    let title;
    if (ops.length === 1 && nCells === 1) title = `Excluir o valor de ${cells[0].col} do item ${this.itemLabel(cells[0].rows[0])}?`;
    else if (ops.length === 1 && nRows === 1) title = `Excluir o item ${this.itemLabel(rowsOps[0].rows[0])}?`;
    else if (colOps.length === ops.length) title = colNames.length === 1 ? `Excluir a coluna ${colNames[0]}?` : `Excluir as ${fmtInt(colNames.length)} colunas ${colNames.join(", ")}?`;
    else title = "Excluir " + [nCells && plural(nCells, "valor de célula", "valores de células"), nRows && plural(nRows, "linha", "linhas"),
      colNames.length && plural(colNames.length, "coluna", "colunas")].filter(Boolean).join(", ") + "?";
    const boq = this.kind === "boq";
    const what = [
      nRows && (boq ? "as linhas da posição (SAP POS Number) saem da aba da lista" : "todas as linhas do item saem da aba Data"),
      nCells && (boq ? "as células ficam em branco na aba da lista" : "as linhas das características dos itens saem da aba Data (ou a célula fica em branco, se for uma coluna da aba)"),
      colNames.length && (boq ? "as colunas saem da aba da lista" : "as características saem de todos os itens da aba Data")
    ].filter(Boolean).join("; ");
    const inPl = [nRows && "as linhas dos itens saem", nCells && "as células ficam em branco", colNames.length && "as colunas saem"].filter(Boolean).join(", ");
    const text = `Muda ${names.length === 1 ? "o arquivo" : `${fmtInt(names.length)} arquivos`}: ${list} (${what}).` +
      (pl ? `\n\nNa planilha ${baseName(pl.path)}: ${inPl}.` : "") +
      (colNames.length ? `\n\n${colNames.length === 1 ? "A coluna também sai" : "As colunas também saem"} da lista de colunas ${boq ? "das listas BoQ" : "do SAP"} (Ajustes).` : "") +
      `\n\nAntes, uma cópia de cada arquivo fica na pasta copias, junto dos ajustes do app (%APPDATA%\\ConsolidadorCBA\\copias).`;
    this.confirm = { title, text, yes: "Excluir", run: () => this.excluirOps(ops) };
  }
  async excluirOps(ops) {
    const byRel = new Map(this.files.map((f) => [f.rel, f]));
    const res = this.result;
    const fileSheets = Object.fromEntries(this.files.filter((f) => f.sheetRead).map((f) => [f.id, f.sheetRead]));
    const body = { sheet: this.settings.sheet, backup: this.settings.backup, fileSheets, ops: ops.map((op) => {
      const items = [];
      if (op.what !== "column") for (const r of op.rows) {
        for (const rel of res.keyFiles.get(rowKey(r)) || [r.file]) {
          const f = byRel.get(rel);
          if (f) items.push({ file: f.id, doc: r["Sales Doc."] ?? null, item: r.Item, key: rowKey(r) });
        }
      }
      const col = op.col || "";
      return { what: op.what, column: col, source: col, items,
        files: op.what === "column" ? op.rels.map((rel) => byRel.get(rel).id) : [] };
    }) };
    this.busy = true;
    this.progress = "Excluindo…";
    let out;
    try {
      out = await this.native.excluir(body, this.kind);
    } catch (err) {
      this.busy = false;
      this.progress = "";
      this.notify(err.message, "error");
      return;
    }
    this.busy = false;
    this.progress = "";
    const gone = ops.filter((o) => o.what === "column").map((o) => o.col);
    if (gone.length) {
      const key = this.kind === "boq" ? "boqColumns" : "columns";
      const cols = CBA.columnsOf(this.settings, this.kind).columns.filter((c) => !gone.includes(c));
      this.settings = { ...this.settings, [key]: cols };
      this.native.saveConfig(this.settings).catch(() => {});
    }
    await this.refresh(); // os arquivos mudaram: só eles são lidos de novo
    const parts = [out.files.length ? `de ${out.files.length > 3 ? plural(out.files.length, "arquivo", "arquivos") : out.files.join(", ")}` : "", out.planilha ? "da planilha" : ""].filter(Boolean).join(" e ");
    this.notify(`Excluído ${parts || "(nada mudou nos arquivos)"}.${(out.unfiltered || []).map((x) => " " + x).join("")}${out.copies ? ` A cópia de antes está em ${out.copies}.` : ""}`, "ok");
  }

  async applyUpdate() {
    if (this.busy) { this.notify("Espere terminar o que está em andamento e reinicie de novo.", "error"); return; }
    try {
      await this.native.applyUpdate();
      this.update = { ...this.update, restarting: true };
    } catch (err) {
      this.notify(err.message, "error");
    }
  }
  toggleSort(col) {
    const s = this.sort;
    this.sort = !s || s.col !== col ? { col, dir: "asc" } : s.dir === "asc" ? { col, dir: "desc" } : null;
  }

  // ---------- a planilha consolidada (como o ConsolidadoPath.xlsx do Fator de Importação) ----------

  async loadPlanilha() {
    const kind = this.kind;
    try {
      const p = await this.native.planilha(kind);
      if (kind !== this.kind) return;
      this.setPlanilha(p);
    } catch (err) { this.notify(err.message, "error"); }
  }

  setPlanilha(p) {
    this.planilha = p && p.path
      ? {
          path: p.path, exists: !!p.exists, rows: p.rows || 0, keys: new Map(Object.entries(p.keys || {})), error: p.error || "",
          sheet: p.sheet || "", headerRow: p.headerRow || 0, header: p.header || [], tables: p.tables || [], sheets: p.sheets || [],
          filled: new Map(Object.entries(p.filled || {})), query: p.query || ""
        }
      : null;
    if (!this.planilha) this.show = "all";
  }

  async choosePlanilha() {
    try {
      const kind = this.kind;
      const p = await this.native.choosePlanilha(kind);
      if (!p || kind !== this.kind) return;
      this.setPlanilha(p);
    } catch (err) {
      this.notify(err.message, "error");
    }
  }

  // Itens que ainda não estão na planilha: o primeiro de cada Sales Doc. + Item, na ordem dos arquivos.
  // O que Gravar faz: os itens que ainda não estão na planilha (rows) e os que já estão mas têm em branco, nas
  // colunas da tabela, uma célula que os arquivos têm (complete: Gravar preenche essas células e não muda as outras).
  pending() {
    const res = this.result, pl = this.planilha;
    if (this.pendKey && this.pendKey[0] === res && this.pendKey[1] === pl) return this.pend;
    const out = { rows: [], set: new Set(), byFile: new Map(), complete: [], over: [] };
    if (res && pl && !pl.error) {
      const seen = new Set();
      const inSheet = new Map();
      pl.header.forEach((h, i) => { const k = CBA.canon(h); if (h && !inSheet.has(k)) inSheet.set(k, i); });
      const at = res.cols.map((c) => (inSheet.has(CBA.canon(c)) ? inSheet.get(CBA.canon(c)) : -1));
      const incomplete = new Set();
      for (const r of res.rows) {
        const k = rowKey(r);
        if (!k) continue;
        if (pl.keys.has(k)) {
          if (incomplete.has(k)) continue;
          // O SAP por cima de uma lista BoQ, ou uma revisão mais nova da lista: o item recebe os valores de agora.
          if (wins(r, pl.keys.get(k))) { incomplete.add(k); out.over.push(r); continue; }
          // Todas as linhas do item contam: qualquer valor que a planilha ainda não tem faz o item ser completado.
          const mask = pl.filled.get(k) || "";
          if (res.cols.some((c, j) => hasValue(CBA.cellValue(r, c)) && !filledAt(mask, at[j]))) { incomplete.add(k); out.complete.push(r); }
          continue;
        }
        if (seen.has(k)) continue;
        seen.add(k);
        out.rows.push(r);
        out.set.add(r);
        out.byFile.set(r.file, (out.byFile.get(r.file) || 0) + 1);
      }
    }
    this.pendKey = [res, pl];
    this.pend = out;
    return out;
  }

  isSaved(r) { return !!(this.planilha && this.planilha.keys.has(rowKey(r))); }

  canWrite() {
    const cols = this.result ? this.result.cols : [];
    if (!cols.includes("Sales Doc.") || !cols.includes("Item")) {
      this.notify("Para gravar na planilha, a lista de colunas (em Ajustes) precisa ter Sales Doc. e Item.", "error");
      return false;
    }
    return this.mode === "folder" && !!this.planilha && !this.planilha.error && !this.busy;
  }

  // O padrão do app: as colunas da lista (as que a planilha ou os arquivos têm), na ordem da lista.
  standardColumns() {
    // As colunas que o app grava nesta aba (todas as lidas, na ordem dos Ajustes, menos as desmarcadas).
    return this.result ? this.result.cols.slice() : [];
  }

  // Em que a planilha escolhida difere do padrão do app: nomes na linha 1, as colunas do app com os nomes do app
  // e na ordem do app, e as que o app não conhece depois delas. Com Incluir características desligado, as
  // características dos arquivos que não estão na lista (gravadas quando estava ligado) saem; colunas escritas à
  // mão, como uma Obs, não são características dos arquivos e ficam.
  layoutDiff() {
    const pl = this.planilha;
    if (!pl || pl.error || !pl.exists || !pl.sheet || !this.result) return null;
    const std = this.standardColumns();
    const stdC = std.map(CBA.canon);
    const head = pl.header.map((h) => String(h).trim());
    const list = (names) => names.slice(0, 3).join(", ") + (names.length > 3 ? "…" : ".");
    const items = [];
    if (pl.headerRow > 1) items.push(`Os nomes das colunas estão na linha ${pl.headerRow}, não na 1 (${plural(pl.headerRow - 1, "linha", "linhas")} acima ${pl.headerRow - 1 === 1 ? "sai" : "saem"}).`);
    const found = [], renamed = [];
    head.forEach((h, i) => {
      const k = h ? stdC.indexOf(CBA.canon(h)) : -1;
      if (k < 0) return;
      found.push({ k, i });
      if (std[k] !== h) renamed.push(`${h} → ${std[k]}`);
    });
    if (renamed.length) items.push(`${plural(renamed.length, "coluna tem", "colunas têm")} outro nome: ${list(renamed)}`);
    const missing = std.filter((c, k) => !found.some((f) => f.k === k));
    if (missing.length) items.push(`${plural(missing.length, "coluna do app falta", "colunas do app faltam")}: ${list(missing)}`);
    if (!found.every((f, j) => j === 0 || f.k > found[j - 1].k)) items.push("As colunas do app estão em outra ordem.");
    const outside = new Set(CBA.columnsOf(this.settings, this.kind).hidden.map(CBA.canon)); // desmarcadas nos Ajustes
    const unknown = head.map((h, i) => (h && stdC.indexOf(CBA.canon(h)) < 0 ? i : -1)).filter((i) => i >= 0);
    const drop = unknown.filter((i) => outside.has(CBA.canon(head[i])));
    const kept = unknown.filter((i) => !outside.has(CBA.canon(head[i])));
    if (drop.length) items.push(`${plural(drop.length, "coluna desmarcada nos Ajustes está", "colunas desmarcadas nos Ajustes estão")} na planilha: ${list(drop.map((i) => head[i]))}`);
    const lastKnown = found.length ? found[found.length - 1].i : -1;
    const middle = kept.filter((i) => i < lastKnown).map((i) => head[i]);
    if (middle.length) items.push(`${plural(middle.length, "coluna que o app não conhece está", "colunas que o app não conhece estão")} no meio das do app: ${list(middle)}`);
    return { items, std, kept: kept.map((i) => head[i]), drop: drop.map((i) => head[i]) };
  }

  backupNote(which) {
    return this.settings.backup
      ? `A versão ${which} fica numa cópia .bak.xlsx.`
      : "Sem cópia de segurança: a mudança vai direto para a planilha (a cópia .bak está desligada em Ajustes).";
  }

  askOrganizar() {
    const d = this.layoutDiff();
    if (!d || !d.items.length) return;
    const pl = this.planilha;
    const some = (names) => names.slice(0, 4).join(", ") + (names.length > 4 ? "…" : "");
    const keep = d.kept.length ? `\n\nAs colunas que o app não conhece (${some(d.kept)}) ficam, depois das do app.` : "";
    const one = d.drop.length === 1;
    const drop = d.drop.length
      ? `\n\n${one ? "Sai da planilha, com os dados dela" : "Saem da planilha, com os dados delas"}, ${plural(d.drop.length, "característica", "características")} fora da lista de colunas (${some(d.drop)}). Para ${one ? "mantê-la" : "mantê-las"}, ligue antes Ajustes > Incluir características fora da lista.`
      : "";
    const tables = pl.tables.length ? ` A tabela ${pl.tables.join(", ")} é refeita com o mesmo nome.` : "";
    this.confirm = {
      title: `Organizar a aba ${pl.sheet} no padrão do app?`,
      text: d.items.map((i) => "• " + i).join("\n") + drop + keep +
        `\n\n${d.drop.length ? "Os outros dados" : "Os dados"} não mudam, só de lugar.${tables} As outras abas não são tocadas. ${this.backupNote("de agora")}` +
        (pl.query ? "\n\n" + this.queryNote() : ""),
      yes: d.drop.length ? `Organizar e tirar ${plural(d.drop.length, "coluna", "colunas")}` : "Organizar",
      run: () => this.organizar()
    };
  }

  async organizar() {
    if (!this.canWrite()) return;
    this.busy = true;
    this.progress = "Organizando a planilha…";
    try {
      const d = this.layoutDiff();
      const out = await this.native.organizar(d.std, d.drop, this.settings.backup, this.kind);
      await this.loadPlanilha();
      const bits = [plural(out.rows, "item", "itens")];
      if (out.renamed) bits.push(plural(out.renamed, "coluna renomeada", "colunas renomeadas"));
      if (out.added.length) bits.push(plural(out.added.length, "coluna nova", "colunas novas"));
      if (out.dropped.length) bits.push(plural(out.dropped.length, "característica fora da lista saiu", "características fora da lista saíram"));
      if (out.kept.length) bits.push(`${out.kept.slice(0, 3).join(", ")}${out.kept.length > 3 ? "…" : ""} no fim`);
      if (out.formulas) bits.push(plural(out.formulas, "fórmula virou valor", "fórmulas viraram valores"));
      this.notify(`Aba ${out.sheet} organizada no padrão do app: ${bits.join(", ")}.${this.unlinkedNote(out)}`, "saved", out.path);
    } catch (err) {
      this.notify(err.message, "error");
    } finally {
      this.busy = false;
      this.progress = "";
    }
  }

  // As linhas que Gravar manda: as dos itens novos, a completar e a atualizar, dos arquivos marcados.
  toWrite() {
    const p = this.pending();
    const keys = new Set(p.rows.concat(p.complete, p.over).filter((r) => this.picks(r.file)).map(rowKey));
    return this.result.rows.filter((r) => keys.has(rowKey(r)));
  }

  // O pedido de gravação: um item por linha, e quais passam por cima (over) ou só completam (keep).
  request(rows, replace) {
    const res = this.result, pl = this.planilha;
    const over = new Set(), keep = new Set();
    for (const r of rows) {
      const k = rowKey(r);
      if (!k || !pl.keys.has(k)) continue;
      const origin = pl.keys.get(k);
      if (keeps(r, origin)) keep.add(k);
      else if (wins(r, origin)) over.add(k); // também no Regravar: o que só a lista tinha fica
    }
    return { columns: res.cols, rows: itemValues(res, rows), replace, over: [...over], keep: [...keep], backup: this.settings.backup };
  }

  // Conferir sem gravar: o programa faz o Gravar numa cópia na memória e devolve a planilha antes e depois, e a tela
  // desenha o painel do Power BI com cada uma (dash.js). Nada é gravado.
  async conferir() {
    if (!this.result || !this.canWrite()) return;
    const rows = this.toWrite();
    this.conference = { loading: true, view: "after" };
    try {
      const out = await this.native.conferir(this.request(rows, false), this.kind);
      if (!this.conference) return; // fechou antes de chegar
      this.conference = { ...out, view: "after", rows: rows.length };
    } catch (err) {
      this.conference = null;
      this.notify(err.message, "error");
    }
  }

  // Painel: os gráficos com a planilha como está, com filtros. Nada é gravado. preset: os filtros com que abre
  // (Ver no gráfico: { files: [nomes] }, só esses arquivos); sem preset, ficam os de antes.
  // A fonte: "lidos" (os arquivos lidos agora, como estão na tabela do app, gravados ou não) ou "planilha" (a planilha
  // gravada, como o Power BI lê).
  async openPainel(preset, source) {
    const pl = this.planilha;
    const filters = preset || (this.painel && this.painel.filters) || {};
    source = source || this.painelSource || "lidos";
    this.painelSource = source;
    if (source === "lidos") {
      if (!this.result) return;
      this.painel = { table: this.resultTable(), source, filters, at: new Date() };
      return;
    }
    if (!pl || pl.error || !pl.exists) {
      this.painel = { source, filters, error: !pl ? "Escolha a planilha desta aba para ver a planilha gravada." : pl.error || "A planilha ainda não existe: ela é criada na primeira gravação." };
      return;
    }
    this.painel = { loading: true, source, filters, table: this.painel && this.painel.source === source ? this.painel.table : null };
    try {
      const table = await this.native.painel(this.kind);
      if (!this.painel) return; // fechou antes de chegar
      this.painel = { table, source, filters, at: new Date() };
    } catch (err) {
      if (this.painel) this.painel = { error: err.message, source, filters };
    }
  }
  setPainelFilters(patch) {
    if (this.painel && this.painel.table) this.painel = { ...this.painel, filters: patch ? { ...this.painel.filters, ...patch } : {} };
  }
  // A tabela do app (as colunas e as linhas de agora) no formato do painel.
  resultTable() {
    const res = this.result;
    if (!res) return null;
    if (this.rtCache && this.rtCache.res === res) return this.rtCache.t;
    const t = { sheet: "", fromResult: true, cols: res.cols.slice(), rows: res.rows.map((r) => res.cols.map((c) => CBA.cellValue(r, c))) };
    this.rtCache = { res, t };
    return t;
  }

  async gravar(confirmed = false) {
    const rows = this.result ? this.toWrite() : [];
    if (!rows.length || !this.canWrite()) return;
    const pl = this.planilha;
    if (pl.query && !confirmed) {
      this.confirm = {
        title: `A aba ${pl.sheet} vem de uma consulta do Power Query`,
        text: this.queryNote() + `\n\n${this.backupNote("de agora")}`,
        yes: "Desligar da consulta e gravar",
        run: () => this.gravar(true)
      };
      return;
    }
    const out = await this.write(rows, false);
    if (!out) return;
    const done = [];
    if (out.added) done.push(plural(out.added, "item novo gravado", "itens novos gravados"));
    if (out.completed) done.push(plural(out.completed, "item completado", "itens completados"));
    if (out.updated) done.push(plural(out.updated, "item atualizado", "itens atualizados"));
    this.notify(`${done.join(" e ") || "Nada a gravar"} em ${baseName(out.path)}.${this.unlinkedNote(out)}${out.backup ? ` A versão anterior ficou em ${baseName(out.backup)}.` : ""}`, "saved", out.path);
  }

  // A tabela da aba é a saída de uma consulta do Power Query: o app e a consulta escreveriam um por cima do outro.
  queryNote() {
    const pl = this.planilha;
    return `A tabela ${pl.query} da aba ${pl.sheet} é preenchida por uma consulta do Power Query. Se o app gravar nela e a consulta for atualizada no Excel, uma desfaz a outra.` +
      "\n\nPor isso o app desliga a tabela da consulta: a consulta continua na pasta de trabalho, mas não escreve mais nessa aba, e os dados dela passam a ser mantidos pelo app.";
  }
  unlinkedNote(out) {
    return (out.unlinked ? ` A tabela ${out.unlinked} foi desligada da consulta do Power Query.` : "") + (out.unfiltered ? " " + out.unfiltered : "");
  }

  // Os arquivos marcados, ou todos (por exemplo depois de pôr colunas novas na lista, para preencher os itens já gravados).
  askRegravar() {
    const rels = this.isAll() ? this.selectable() : this.selection;
    if (!rels.length || !this.planilha) return;
    const saved = this.savedIn(rels);
    const fresh = this.pendingIn(rels);
    const what = this.isAll() && rels.length > 1 ? "todos os arquivos"
      : rels.length === 1 ? this.fileName(rels[0]) : plural(rels.length, "arquivo marcado", "arquivos marcados");
    this.confirm = {
      title: `Regravar ${what}?`,
      text: `${plural(saved, "item que já está na planilha recebe", "itens que já estão na planilha recebem")} os valores de agora` +
        (fresh ? ` e ${plural(fresh, "item novo entra", "itens novos entram")} no fim` : "") +
        `. As outras abas e as colunas escritas à mão não mudam. ${this.backupNote("anterior")}` +
        (this.planilha.query ? "\n\n" + this.queryNote() : ""),
      yes: "Regravar",
      run: () => this.regravar(rels)
    };
  }

  async regravar(rels) {
    if (!this.canWrite()) return;
    const keys = new Set(this.result.rows.filter((r) => rels.includes(r.file)).map(rowKey).filter(Boolean));
    const out = await this.write(this.result.rows.filter((r) => keys.has(rowKey(r))), true);
    const what = rels.length === 1 ? this.fileName(rels[0]) + " regravado" : plural(rels.length, "arquivo regravado", "arquivos regravados");
    if (out) this.notify(`${what}: ${plural(out.updated, "item atualizado", "itens atualizados")}, ${plural(out.added, "novo", "novos")}.${this.unlinkedNote(out)}`, "saved", out.path);
  }

  // ---------- seleção de arquivos (como a seleção múltipla de uma List) ----------

  selectable() { return this.files.filter((f) => !f.temp).map((f) => f.rel); }
  isAll() { return this.selection === null; }
  // Os arquivos que os gráficos (Conferir e Painel) mostram: os marcados na barra lateral da aba aberta, pelo nome
  // (o Arquivo Origem da planilha). Sem pasta aberta: null, todas as linhas da aba.
  chartFiles() {
    if (this.mode !== "folder" || !this.files.length) return null;
    return this.files.filter((f) => !f.temp && this.picks(f.rel)).map((f) => f.name);
  }
  picks(rel) { return this.selection === null || this.selection.includes(rel); }
  setSelection(set) {
    const all = this.selectable();
    const list = all.filter((rel) => set.has(rel));
    this.selection = list.length === all.length && list.length > 0 ? null : list;
  }
  selectOnly(rel) {
    this.anchor = rel === "all" ? null : rel;
    this.selection = rel === "all" ? null : [rel];
  }
  toggle(rel) {
    const set = new Set(this.selection === null ? this.selectable() : this.selection);
    if (set.has(rel)) set.delete(rel); else set.add(rel);
    this.anchor = rel;
    this.setSelection(set);
  }
  selectRange(rel) {
    const all = this.selectable();
    const a = all.indexOf(this.anchor), b = all.indexOf(rel);
    if (a < 0 || b < 0) return this.toggle(rel);
    const set = new Set(this.selection === null ? [] : this.selection);
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) set.add(all[i]);
    this.setSelection(set);
  }
  selectionLabel() {
    if (this.selection === null) return "Todos os arquivos";
    if (this.selection.length === 1) return this.fileName(this.selection[0]);
    if (!this.selection.length) return "Nenhum arquivo marcado";
    return plural(this.selection.length, "arquivo marcado", "arquivos marcados");
  }
  completeIn(rels) { return this.pending().complete.filter((r) => (rels ? rels.includes(r.file) : true)).length; }
  overIn(rels) { return this.pending().over.filter((r) => (rels ? rels.includes(r.file) : true)).length; }
  pendingIn(rels) { const b = this.pending().byFile; return (rels || this.selectable()).reduce((n, rel) => n + (b.get(rel) || 0), 0); }
  savedIn(rels) { return this.result ? this.result.rows.filter((r) => (rels ? rels.includes(r.file) : true) && this.isSaved(r)).length : 0; }

  async write(rows, replace) {
    this.busy = true;
    this.progress = "Gravando na planilha…";
    try {
      const out = await this.native.gravar(this.request(rows, replace), this.kind);
      await this.loadPlanilha();
      return out;
    } catch (err) {
      this.notify(err.message, "error");
      return null;
    } finally {
      this.busy = false;
      this.progress = "";
    }
  }

  // Filtrar: uma linha fica se, em cada coluna filtrada, o valor dela (como a tabela mostra) é um dos marcados.
  // except: a coluna que não conta (a lista de valores do Filtrar mostra os das linhas que os outros filtros deixam).
  applyColFilters(rows, except) {
    const res = this.result, dec = this.settings.decimal;
    const active = Object.entries(this.colFilters).filter(([c]) => c !== except && res.cols.includes(c));
    if (!active.length) return rows;
    const sets = active.map(([c, vals]) => [c, new Set(vals)]);
    return rows.filter((r) => sets.every(([c, set]) => set.has(CBA.displayValue(r, c, dec))));
  }
  // A tabela está filtrada (Filtrar ou a busca): o Excluir oferece as linhas que ela mostra.
  isFiltered() { return Object.keys(this.colFilters).some((c) => this.result && this.result.cols.includes(c)) || !!this.search.trim(); }
  setColFilter(col, values) {
    const next = { ...this.colFilters };
    if (values) next[col] = values; else delete next[col];
    this.colFilters = next;
  }

  // Derivado e memorizado: só recalcula quando resultado, seleção, busca, ordem, filtro ou planilha mudam.
  visibleRows() {
    const res = this.result;
    if (!res) return [];
    const key = [res, this.selection, this.search, this.sort, this.show, this.planilha, this.colFilters];
    if (this.visKey && key.every((v, i) => v === this.visKey[i])) return this.vis;
    let rows = res.rows;
    if (this.selection !== null) { const set = new Set(this.selection); rows = rows.filter((r) => set.has(r.file)); }
    if (this.show === "new") { const set = this.pending().set; rows = rows.filter((r) => set.has(r)); }
    if (this.show === "saved") rows = rows.filter((r) => this.isSaved(r));
    rows = this.applyColFilters(rows);
    const q = fold(this.search.trim());
    if (q) {
      const dec = this.settings.decimal;
      rows = rows.filter((r) => (r.text ??= fold(res.cols.map((c) => CBA.displayValue(r, c, dec)).join("\u0001"))).includes(q));
    }
    if (this.sort) {
      const { col, dir } = this.sort;
      const m = dir === "asc" ? 1 : -1;
      const dec = this.settings.decimal;
      const empty = (v) => v == null || v === "";
      rows = rows.slice().sort((a, b) => {
        const va = CBA.cellValue(a, col), vb = CBA.cellValue(b, col);
        if (empty(va) || empty(vb)) return empty(va) === empty(vb) ? 0 : empty(va) ? 1 : -1;
        const na = typeof va === "number" ? va : CBA.parseNum(va, dec);
        const nb = typeof vb === "number" ? vb : CBA.parseNum(vb, dec);
        if (na != null && nb != null) return (na - nb) * m;
        return collator.compare(String(va), String(vb)) * m;
      });
    }
    this.visKey = key;
    this.vis = rows;
    return rows;
  }

  fileName(rel) { const f = this.files.find((x) => x.rel === rel); return f ? f.name : baseName(rel); }

  async exportFile(kind) {
    if (!this.result || !this.result.rows.length) return;
    const name = `Consolidado_CBA_${today()}.${kind}`;
    try {
      const body = kind === "xlsx"
        ? CBA.exportTable(this.result)
        : new TextEncoder().encode("﻿" + CBA.delimited(this.result, this.settings.decimal, ";"));
      const path = await this.native.exportFile(name, kind, body);
      if (path) this.notify(`${baseName(path)} foi salvo.`, "saved", path);
    } catch (err) {
      this.notify(err.message, "error");
    }
  }

  // Exportar PDF: a tabela como está na tela, ou os gráficos do Painel e do Conferir (as views registram em pdfs).
  async exportPdf(what) {
    try {
      let built;
      if (what === "table") {
        const res = this.result;
        if (!res || !res.rows.length) return;
        const rows = this.visibleRows(), dec = this.settings.decimal;
        const filters = Object.entries(this.colFilters).filter(([c]) => res.cols.includes(c))
          .map(([c, v]) => (v.length === 1 ? `${c}: ${v[0] || "(Em branco)"}` : `${c}: ${v.length} valores`));
        const q = this.search.trim();
        const sub = [this.kind === "boq" ? "Listas BoQ" : "Arquivos do SAP", this.selectionLabel(), plural(rows.length, "linha", "linhas"),
          this.show === "new" ? "só as novas" : this.show === "saved" ? "só as já gravadas" : "", q ? `busca "${q}"` : "",
          filters.length ? "filtros: " + filters.join("; ") : ""].filter(Boolean).join(" · ");
        built = {
          name: `Consolidado_CBA_${this.kind === "boq" ? "BoQ_" : ""}${today()}.pdf`,
          bytes: CBA_PDF.table({ title: "Tabela consolidada", sub, cols: res.cols, numeric: res.cols.map((c) => CBA.NUM_COLS.has(c)),
            rows: rows.map((r) => res.cols.map((c) => CBA.displayValue(r, c, dec))) })
        };
      } else {
        built = await this.pdfs[what]();
      }
      if (!built) return;
      const path = await this.native.exportFile(built.name, "pdf", built.bytes);
      if (path) this.notify(`${baseName(path)} foi salvo.`, "saved", path);
    } catch (err) {
      this.notify(err.user ? err.message : "Não foi possível fazer o PDF: " + (err.message || err), "error");
    }
  }

  async copyTable() {
    if (!this.result || !this.result.rows.length) return;
    const tsv = CBA.delimited(this.result, this.settings.decimal, "\t");
    const done = () => this.notify(`Tabela copiada (${plural(this.result.rows.length, "linha", "linhas")}). Cole no Excel com Ctrl+V.`, "ok");
    try {
      await navigator.clipboard.writeText(tsv);
      done();
    } catch (err) {
      const ta = document.createElement("textarea");
      ta.value = tsv;
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand("copy");
      ta.remove();
      if (ok) done(); else this.notify("Não foi possível copiar. Use Exportar Excel.", "error");
    }
  }

  async openSaved(how) {
    const path = this.toast && this.toast.path;
    if (!path) return;
    try { await (how === "reveal" ? this.native.reveal(path) : this.native.open(path)); }
    catch (err) { this.notify(err.message, "error"); }
  }

  notify(text, kind = "info", path = null) { this.toast = { text, kind, path }; }
}

// ---------- views ----------

function FolderCard(model) {
  const el = $("folder-card");
  model.observe(["mode", "folder", "kind"], () => {
    if (model.mode === "sample") {
      el.innerHTML = `${icon("folder", "sample")}<strong>Exemplo</strong><span class="path">Dados inventados, só para mostrar o resultado.</span>
        <button class="link" type="button" data-action="choose">Escolher pasta…</button>`;
    } else if (model.folder) {
      const parts = model.folder.split(/[\\/]/).filter(Boolean);
      const name = parts.pop() || model.folder;
      const parent = model.folder.slice(0, model.folder.length - name.length).replace(/[\\/]+$/, "");
      el.innerHTML = `${icon("folder")}<strong title="${esc(model.folder)}">${esc(name)}</strong><span class="path" title="${esc(model.folder)}">${esc(parent)}</span>
        <button class="link" type="button" data-action="choose">Trocar pasta…</button>`;
    } else {
      el.innerHTML = `${icon("folder", "tint-gray")}<strong>Nenhuma pasta</strong><span class="path">${KINDS[model.kind].folderHint}</span>
        <button class="link" type="button" data-action="choose">Escolher pasta…</button>`;
    }
  });
}

function PlanilhaCard(model) {
  const el = $("planilha-card");
  const sheetIcon = () => icon("table", "sheet");
  model.observe(["planilha", "result", "settings", "kind"], () => {
    const pl = model.planilha;
    if (!pl) {
      el.innerHTML = `${icon("table", "tint-gray")}<strong>Nenhuma planilha</strong><span class="path">Escolha onde gravar ${model.kind === "boq" ? "as listas BoQ" : "os arquivos do SAP"}. Cada atualização acrescenta só os itens novos.</span>
        <button class="link" type="button" data-action="choose-planilha">Escolher planilha…</button>`;
      return;
    }
    const name = baseName(pl.path);
    const parent = pl.path.slice(0, pl.path.length - name.length).replace(/[\\/]+$/, "");
    const where = pl.sheet && pl.sheet.toLowerCase() !== "consolidado" ? ` · aba ${esc(pl.sheet)}` : "";
    const status = pl.error
      ? `<span class="status err">${esc(pl.error)}</span>`
      : !pl.exists
        ? `<span class="status">Ainda não existe: é criada na primeira gravação.</span>`
        : !pl.sheet
          ? `<span class="status">Nenhuma aba tem Sales Doc. e Item: os dados vão para uma aba Consolidado nova.</span>`
          : `<span class="status">${plural(pl.rows, "item gravado", "itens gravados")}${where}</span>`;
    const diff = model.layoutDiff();
    const organize = diff && diff.items.length
      ? `<span class="status warn">${icon("warn", "tint-orange")}Organizada diferente do app</span>
         <button class="link" type="button" data-action="ask-organizar">Ver diferenças e organizar…</button>`
      : "";
    const query = pl.query
      ? `<span class="status warn" title="Quando o app gravar ou organizar, a tabela é desligada da consulta (pede confirmação antes).">${icon("warn", "tint-orange")}A tabela ${esc(pl.query)} vem de uma consulta do Power Query</span>`
      : "";
    el.innerHTML = `${sheetIcon()}<strong title="${esc(pl.path)}">${esc(name)}</strong><span class="path" title="${esc(pl.path)}">${esc(parent)}</span>${status}${query}${organize}
      <button class="link" type="button" data-action="choose-planilha">Trocar planilha…</button>`;
  });
}

function FileList(model) {
  const el = $("file-list"), q = $("file-q");
  const draw = () => {
    $("file-search").hidden = model.files.length < 2;
    if (!model.files.length) { el.innerHTML = ""; return; }
    const query = fold(q.value.trim());
    const pend = model.pending();
    const badge = (n) => (n ? `<span class="new-badge" title="${plural(n, "item novo", "itens novos")} para gravar">+${fmtInt(n)}</span>` : "");
    const total = model.result ? model.result.rows.length : 0;
    const all = model.isAll();
    let h = row("all", icon("table", "tint-blue"), "Todos os arquivos", "", total ? fmtInt(total) : "", "Todos os arquivos (marca todos)", badge(pend.rows.length), all, null);
    h += '<li class="divider" role="separator"></li>';
    const shown = model.files.filter((f) => !query || fold(f.rel).includes(query));
    for (const f of shown) {
      const dir = f.rel.includes("/") ? f.rel.slice(0, f.rel.lastIndexOf("/") + 1) : "";
      const count = f.status === "ok" || f.status === "warn" ? fmtInt(f.rows) : "";
      const tip = f.rel + (f.note ? " — " + f.note : f.status === "temp" ? " — arquivo temporário, ignorado" : "") + "\nCtrl+clique ou a caixinha marca mais de um.";
      const check = f.temp ? "" : `<input class="pick" type="checkbox" tabindex="-1" data-pick="${esc(f.rel)}" aria-label="Marcar ${esc(f.name)}"${model.picks(f.rel) ? " checked" : ""}>`;
      h += row(f.rel, STATUS_ICON[f.status](), f.name, dir, count, tip, badge(pend.byFile.get(f.rel) || 0), !all && model.picks(f.rel), check);
    }
    if (query && !shown.length) h += `<li class="note">Nenhum arquivo com esse nome.</li>`;
    el.innerHTML = h;
    $("files-count").textContent = all || !model.selection ? "" : `${fmtInt(model.selection.length)} de ${fmtInt(model.selectable().length)}`;
    const can = shown.filter((f) => !f.temp);
    $("file-q-count").textContent = query ? `${fmtInt(shown.length)} de ${fmtInt(model.files.length)}` : "";
    $("file-q-mark").hidden = !query || !can.length;
    $("file-q-mark").textContent = `Marcar só ${can.length === 1 ? "este" : `estes ${fmtInt(can.length)}`}`;
    function row(key, sym, name, dir, count, tip, extra, sel, check) {
      return `<li role="option" aria-selected="${sel}" data-select="${esc(key)}" title="${esc(tip)}">${check || ""}${sym}` +
        `<span class="name">${dir ? `<span class="dim">${esc(dir)}</span>` : ""}${esc(name)}</span>${extra || `<span class="count">${count}</span>`}</li>`;
    }
  };
  model.observe(["files", "selection", "result", "planilha"], draw);
  let typing;
  q.addEventListener("input", () => { clearTimeout(typing); typing = setTimeout(draw, 100); });
  q.addEventListener("keydown", (ev) => { if (ev.key === "Escape" && q.value) { ev.stopPropagation(); q.value = ""; draw(); } });
  $("file-q-mark").addEventListener("click", () => {
    const query = fold(q.value.trim());
    model.setSelection(new Set(model.files.filter((f) => !f.temp && fold(f.rel).includes(query)).map((f) => f.rel)));
  });
  el.setAttribute("aria-multiselectable", "true");
  el.addEventListener("click", (ev) => {
    const box = ev.target.closest("[data-pick]");
    if (box) { model.toggle(box.dataset.pick); return; }
    const li = ev.target.closest("[data-select]");
    if (!li) return;
    const rel = li.dataset.select;
    if (rel !== "all" && (ev.ctrlKey || ev.metaKey)) model.toggle(rel);
    else if (rel !== "all" && ev.shiftKey) model.selectRange(rel);
    else model.selectOnly(rel);
  });
  el.addEventListener("mousedown", (ev) => { if (ev.shiftKey) ev.preventDefault(); }); // sem selecionar texto no Shift+clique
  el.addEventListener("keydown", (ev) => {
    if (ev.key !== "ArrowDown" && ev.key !== "ArrowUp") return;
    ev.preventDefault();
    const keys = ["all", ...model.selectable()];
    const cur = model.isAll() ? "all" : model.anchor || (model.selection[0] ?? "all");
    const i = keys.indexOf(cur) + (ev.key === "ArrowDown" ? 1 : -1);
    if (i >= 0 && i < keys.length) {
      if (ev.shiftKey && keys[i] !== "all") { model.toggle(keys[i]); }
      else model.selectOnly(keys[i]);
    }
    queueMicrotask(() => { const c = el.querySelector(`[data-select="${CSS.escape(model.anchor || "all")}"]`); if (c) c.scrollIntoView({ block: "nearest" }); });
  });
}

function Toolbar(model) {
  model.observe(["selection", "files", "result", "busy", "progress", "updatedAt", "phase", "mode", "planilha"], () => {
    const ready = model.phase === "ready";
    $("title").textContent = !ready ? "Consolidador CBA" : model.selectionLabel();
    const sub = $("subtitle");
    if (model.busy) {
      sub.innerHTML = `<span class="spinner"></span><span>${esc(model.progress)}</span>`;
    } else if (ready && model.result) {
      const r = model.result;
      const t = model.updatedAt;
      const at = t ? ` · atualizado às ${String(t.getHours()).padStart(2, "0")}:${String(t.getMinutes()).padStart(2, "0")}` : "";
      sub.textContent = `${plural(r.fileCount, "arquivo lido", "arquivos lidos")} · ${plural(r.rows.length, "linha", "linhas")}${at}`;
    } else {
      sub.textContent = "";
    }
    const hasRows = !!(ready && model.result && model.result.rows.length);
    // Botão principal: escolher a planilha, gravar os novos, ou nada a fazer.
    const primary = $("primary");
    const n = model.pendingIn(model.isAll() ? null : model.selection);
    const m = model.completeIn(model.isAll() ? null : model.selection);
    const u = model.overIn(model.isAll() ? null : model.selection);
    const pl = model.planilha;
    let label = "Gravar na planilha", action = "gravar", enabled = false, tip = "";
    if (model.mode === "sample") tip = "Os dados de exemplo não são gravados.";
    else if (!pl) { label = "Escolher planilha…"; action = "choose-planilha"; enabled = ready; }
    else if (pl.error) tip = pl.error;
    else if (n || m || u) {
      const rest = [m && `completar ${fmtInt(m)}`, u && `atualizar ${fmtInt(u)}`].filter(Boolean).join(" e ");
      label = n ? `Gravar ${plural(n, "novo", "novos")}${rest ? " e " + rest : ""}`
        : m && u ? `Completar ${fmtInt(m)} e atualizar ${fmtInt(u)}` : m ? `Completar ${plural(m, "item", "itens")}` : `Atualizar ${plural(u, "item", "itens")}`;
      enabled = hasRows;
      tip = (n ? `Acrescenta na planilha os itens ${model.isAll() ? "" : "dos arquivos marcados "}que ainda não estão nela. ` : "") +
        (m ? `Nos ${fmtInt(m)} que já estão com colunas em branco, preenche essas células com o valor dos arquivos; o que já tem valor não muda. ` : "") +
        (u ? `${plural(u, "item veio", "itens vieram")} de uma lista BoQ ${model.kind === "boq" ? "em revisão mais velha" : "e agora estão no SAP"}: ${u === 1 ? "recebe" : "recebem"} os valores de agora (o SAP vale mais que a lista, e a revisão mais nova mais que a velha). ` : "") + "(Ctrl+S)";
    }
    else if (hasRows) { label = "Planilha em dia"; tip = model.isAll() ? "Todos os itens da pasta já estão na planilha." : "Os itens dos arquivos marcados já estão na planilha."; }
    const conf = $("conferir");
    conf.disabled = !hasRows || model.busy || model.mode !== "folder" || !pl || !!pl.error;
    conf.title = model.mode === "sample" ? "Os dados de exemplo não são gravados nem conferidos."
      : !pl ? "Escolha a planilha primeiro." : "Faz tudo o que o Gravar faria, numa cópia na memória, e mostra o painel do Power BI hoje e depois de gravar. A planilha não é tocada.";
    const pb = $("painel-btn");
    pb.disabled = !hasRows && (!pl || !!pl.error || !pl.exists);
    pb.title = "Os gráficos do Power BI com os arquivos lidos (ou com a planilha gravada), com filtros. Nada é gravado.";
    primary.dataset.action = action;
    primary.innerHTML = (label === "Planilha em dia" ? icon("ok") : "") + `<span>${esc(label)}</span>`;
    primary.disabled = !enabled || model.busy;
    primary.title = tip;
    for (const b of document.querySelectorAll('#more-menu [data-action="export"]')) b.disabled = !hasRows;
    $("refresh").disabled = model.busy || model.mode === "none";
    $("search").disabled = !ready;
    for (const b of document.querySelectorAll('#more-menu [data-action="csv"], #more-menu [data-action="copy"], #more-menu [data-action="pdf"]')) b.disabled = !hasRows;
  });
  let typing;
  $("search").addEventListener("input", (ev) => {
    clearTimeout(typing);
    typing = setTimeout(() => { model.search = ev.target.value; }, 120);
  });
}

// Botão direito na tabela: excluir o valor da célula, a linha (o item) ou a coluna, nos arquivos de origem e na
// planilha; com a tabela filtrada, também todas as linhas que ela mostra. No cabeçalho, a coluna.
function ContextMenu(model, lazy) {
  const table = lazy.table;
  const menu = $("ctx-menu");
  const close = () => { menu.hidden = true; };
  const open = (ev, items) => {
    ev.preventDefault();
    menu.innerHTML = items.map((it) => it.note ? `<div class="note">${esc(it.note)}</div>`
      : it.sep ? "<hr>" : `<button type="button" role="menuitem" class="${it.plain ? "" : "danger"}" data-i="${it.i}"${it.off ? ` disabled title="${esc(it.off)}"` : ""}>${esc(it.label)}</button>`).join("");
    menu.hidden = false;
    const w = menu.offsetWidth, h = menu.offsetHeight;
    menu.style.left = Math.min(ev.clientX, window.innerWidth - w - 8) + "px";
    menu.style.top = Math.min(ev.clientY, window.innerHeight - h - 8) + "px";
    menu.onclick = (e) => { const b = e.target.closest("[data-i]"); if (b && !b.disabled) { close(); items.find((x) => String(x.i) === b.dataset.i).run(); } };
    menu.querySelector("button:not(:disabled)")?.focus();
  };
  const blocked = () => (model.mode !== "folder" ? "Os dados de exemplo não têm arquivos para excluir." : model.busy ? "Espere terminar a leitura." : "");
  table.tBodies[0].addEventListener("contextmenu", (ev) => {
    const tr = ev.target.closest("tr[data-i]"), td = ev.target.closest("td[data-c]");
    if (!tr || !td || !model.result) return;
    const i = +tr.dataset.i, c = +td.dataset.c;
    if (!lazy.isSelected(i, c)) lazy.selectCell(i, c, {}); // fora da seleção: seleciona a célula clicada
    const sel = lazy.selected();
    if (!sel.cells.length) return;
    close();
    const stop = blocked();
    const items = [];
    if (sel.cells.length === 1) {
      const { r, col } = sel.cells[0];
      const cellOff = stop || model.canExclude(col) || (CBA.displayValue(r, col, model.settings.decimal) === "" ? "A célula já está em branco." : "");
      items.push({ note: `${model.itemLabel(r)} · ${col}` },
        { i: 1, label: "Excluir o valor desta célula", off: cellOff, run: () => model.askExcluir("cell", [r], col) },
        { i: 2, label: `Excluir a linha (item ${model.itemLabel(r)})`, off: stop, run: () => model.askExcluir("row", [r]) },
        { i: 3, label: `Excluir a coluna ${col}`, off: stop || model.canExclude(col), run: () => model.askExcluir("column", null, col) });
    } else {
      // As células que dá para excluir: com valor e fora das colunas que dizem o item.
      const ok = sel.cells.filter(({ r, col }) => !model.canExclude(col) && CBA.displayValue(r, col, model.settings.decimal) !== "");
      const byCol = new Map();
      for (const { r, col } of ok) { if (!byCol.has(col)) byCol.set(col, []); byCol.get(col).push(r); }
      const cols = sel.cols.filter((col) => !model.canExclude(col));
      items.push({ note: `${plural(sel.cells.length, "célula selecionada", "células selecionadas")} · ${plural(sel.rows.length, "linha", "linhas")} · ${plural(sel.cols.length, "coluna", "colunas")}` },
        { i: 1, label: `Excluir os valores de ${plural(ok.length, "célula", "células")}`, off: stop || (ok.length ? "" : "Nenhuma célula selecionada com valor que dê para excluir."),
          run: () => model.askExcluirOps([...byCol].map(([col, rows]) => ({ what: "cell", col, rows }))) },
        { i: 2, label: sel.rows.length === 1 ? "Excluir a linha selecionada" : `Excluir as ${fmtInt(sel.rows.length)} linhas selecionadas`, off: stop,
          run: () => model.askExcluirOps([{ what: "row", rows: sel.rows }]) },
        { i: 3, label: cols.length === 1 ? `Excluir a coluna ${cols[0]}` : `Excluir as ${fmtInt(cols.length)} colunas selecionadas`,
          off: stop || (cols.length ? "" : "Essas colunas dizem de qual item é a linha."),
          run: () => model.askExcluirOps(cols.map((col) => ({ what: "column", col }))) });
    }
    const shown = model.visibleRows();
    if (model.isFiltered() && shown.length) items.push({ sep: true }, { i: 4, label: `Excluir as ${fmtInt(shown.length)} linhas filtradas`, off: stop, run: () => model.askExcluir("row", shown.slice()) });
    items.push({ sep: true }, { i: 5, plain: true, label: "Copiar (Ctrl+C)", run: () => lazy.copySelection() });
    open(ev, items);
  });
  table.tHead.addEventListener("contextmenu", (ev) => {
    const b = ev.target.closest("[data-col]");
    if (!b || !model.result) return;
    const col = b.dataset.col;
    close();
    open(ev, [{ note: col }, { i: 1, label: `Excluir a coluna ${col}`, off: blocked() || model.canExclude(col), run: () => model.askExcluir("column", null, col) }]);
  });
  document.addEventListener("click", (ev) => { if (!menu.contains(ev.target)) close(); });
  document.addEventListener("keydown", (ev) => { if (ev.key === "Escape" && !menu.hidden) close(); });
  window.addEventListener("blur", close);
  // Rolar a tabela fecha o menu (um ajuste de poucos pixels do próprio clique, não).
  const scroller = table.closest(".table-scroll");
  let at = [0, 0];
  new MutationObserver(() => { if (!menu.hidden) at = [scroller.scrollTop, scroller.scrollLeft]; }).observe(menu, { attributes: true, attributeFilter: ["hidden"] });
  scroller.addEventListener("scroll", () => {
    if (!menu.hidden && (Math.abs(scroller.scrollTop - at[0]) > 8 || Math.abs(scroller.scrollLeft - at[1]) > 8)) close();
  }, { passive: true });
}

function MoreMenu() {
  const btn = $("more");
  const menu = $("more-menu");
  const show = (open) => { menu.hidden = !open; btn.setAttribute("aria-expanded", String(open)); };
  btn.addEventListener("click", (ev) => { ev.stopPropagation(); show(menu.hidden); if (!menu.hidden) menu.querySelector("button:not(:disabled)")?.focus(); });
  document.addEventListener("click", () => show(false));
  document.addEventListener("keydown", (ev) => { if (ev.key === "Escape") show(false); });
}

// Como um Picker .segmented: SAP (a aba Data, com o pivot) ou BoQ (as listas já organizadas).
function KindTabs(model) {
  const el = $("kind-tabs");
  model.observe(["kind", "busy"], () => {
    for (const b of el.querySelectorAll("[data-kind]")) b.setAttribute("aria-checked", String(b.dataset.kind === model.kind));
    const k = KINDS[model.kind];
    $("empty-intro").innerHTML = k.intro;
    $("path-input").placeholder = k.placeholder;
  });
  el.addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-kind]");
    if (b) model.switchKind(b.dataset.kind);
  });
}

function Screens(model) {
  model.observe(["phase", "failure"], () => {
    $("empty").hidden = model.phase !== "empty";
    $("failed").hidden = model.phase !== "failed";
    $("loaded").hidden = model.phase !== "ready";
    $("failure-text").textContent = model.failure;
  });
  model.observe(["mode"], () => { $("sample-banner").hidden = model.mode !== "sample"; });
}

function Stats(model) {
  model.observe(["result", "selection", "planilha"], () => {
    const r = model.result;
    if (!r) { $("stats").innerHTML = ""; return; }
    const all = model.isAll();
    const rows = all ? r.rows.length : r.rows.filter((x) => model.picks(x.file)).length;
    const msgs = all ? r.msgs : r.msgs.filter((m) => m.file && model.picks(m.file));
    const errors = msgs.filter((m) => m.level === "error").length;
    const warns = msgs.filter((m) => m.level === "warn").length;
    const attention = errors + warns;
    const tint = errors ? "tint-red" : warns ? "tint-orange" : "";
    const stat = (label, value, cls = "", note = "") => `<div class="card stat${cls === "tint-blue" ? " hot" : ""}"><span>${label}</span><strong class="${cls}">${value}</strong>${note ? `<small>${note}</small>` : ""}</div>`;
    const one = !all && model.selection.length === 1 ? model.selection[0] : null;
    const file = one ? model.files.find((f) => f.rel === one) : null;
    const SITUATION = { ok: ["Lido", "tint-green"], warn: ["Lido com aviso", "tint-orange"], error: ["Não lido", "tint-red"], temp: ["Ignorado", ""] };
    const [situation, sitTint] = file ? SITUATION[file.status] || ["—", ""] : ["", ""];
    $("stats").innerHTML =
      stat("Linhas", fmtInt(rows)) +
      (() => {
        if (!model.planilha || model.planilha.error) return stat("Novos", "—");
        const n = model.pendingIn(all ? null : model.selection);
        const saved = model.savedIn(all ? null : model.selection);
        const m = model.completeIn(all ? null : model.selection);
        const u = model.overIn(all ? null : model.selection);
        const note = [saved ? `${fmtInt(saved)} já na planilha` : "", m ? `${fmtInt(m)} com colunas em branco` : "", u ? `${fmtInt(u)} para atualizar` : ""].filter(Boolean).join(" · ");
        return stat("Novos para gravar", n ? fmtInt(n) : "Nenhum", n ? "tint-blue" : "", note);
      })() +
      (all ? stat("Arquivos lidos", fmtInt(r.fileCount)) : one ? stat("Situação", situation, sitTint) : stat("Arquivos marcados", `${fmtInt(model.selection.length)} de ${fmtInt(model.selectable().length)}`)) +
      stat(errors ? "Erros e avisos" : "Avisos", attention ? fmtInt(attention) : "Nenhum", tint);
  });
}

function Issues(model) {
  const box = $("issues");
  let lastResult = null;
  model.observe(["result", "selection"], () => {
    const r = model.result;
    const msgs = !r ? [] : model.isAll() ? r.msgs : r.msgs.filter((m) => m.file && model.picks(m.file));
    box.hidden = !msgs.length;
    if (!msgs.length) return;
    const order = { error: 0, warn: 1, info: 2 };
    const sorted = msgs.slice().sort((a, b) => order[a.level] - order[b.level]);
    const errors = msgs.filter((m) => m.level === "error").length;
    const warns = msgs.filter((m) => m.level === "warn").length;
    const parts = [errors && plural(errors, "erro", "erros"), warns && plural(warns, "aviso", "avisos"), !errors && !warns && plural(msgs.length, "observação", "observações")].filter(Boolean);
    $("issues-summary").innerHTML = `${icon(errors ? "error" : warns ? "warn" : "info", errors ? "tint-red" : warns ? "tint-orange" : "tint-blue")}` +
      `<span>Erros e avisos</span><span class="count">${parts.join(" · ")}</span>${icon("chevron", "chev")}`;
    const ICONS = { error: icon("error", "tint-red"), warn: icon("warn", "tint-orange"), info: icon("info", "tint-blue") };
    $("issues-list").innerHTML = sorted.map((m) =>
      `<li>${ICONS[m.level]}<span>${m.file ? `<span class="file">${esc(model.fileName(m.file))}</span>: ` : ""}${esc(m.text)}` +
      `${m.file && (m.level === "error" || /\baba\b/.test(m.text)) && model.mode === "folder" ? ` <button class="link" type="button" data-abas="${esc(m.file)}">Escolher a aba…</button>` : ""}</span></li>`
    ).join("");
    if (r !== lastResult) { box.open = errors > 0 || warns > 0; lastResult = r; }
  });
}

document.addEventListener("click", (ev) => {
  const b = ev.target.closest && ev.target.closest("[data-abas]");
  if (b && window.cbaModel) window.cbaModel.openAbas(b.dataset.abas);
});

// Tabela "lazy", como um LazyVStack: só as linhas visíveis existem no documento.
class LazyTable {
  constructor(model) {
    this.model = model;
    this.scroll = $("table-scroll");
    this.table = $("grid");
    this.rowH = 30;
    this.headH = 34;
    this.rows = [];
    this.range = [-1, -1];
    this.scroll.addEventListener("scroll", () => this.schedule(), { passive: true });
    new ResizeObserver(() => this.schedule(true)).observe(this.scroll);
    this.table.tHead.addEventListener("click", (ev) => {
      const b = ev.target.closest("[data-col]");
      if (b) model.toggleSort(b.dataset.col);
    });
    // Seleção, como no Excel: clique, arrastar, Shift+clique (até a célula), Ctrl+clique (soma ou tira).
    this.sel = new Set();   // "i|c": linha (na ordem da tabela) e coluna
    this.anchor = null;
    let dragging = false;
    const at = (ev) => { const td = ev.target.closest("td[data-c]"), tr = td && td.parentElement; return td && tr.dataset.i ? [+tr.dataset.i, +td.dataset.c] : null; };
    this.table.tBodies[0].addEventListener("mousedown", (ev) => {
      if (ev.button !== 0) return;
      const p = at(ev);
      if (!p) return;
      ev.preventDefault();
      this.selectCell(p[0], p[1], { shift: ev.shiftKey, ctrl: ev.ctrlKey || ev.metaKey });
      dragging = !ev.ctrlKey && !ev.metaKey;
      this.scroll.focus({ preventScroll: true });
    });
    this.table.tBodies[0].addEventListener("mouseover", (ev) => {
      if (!dragging || !(ev.buttons & 1)) { dragging = false; return; }
      const p = at(ev);
      if (p) this.selectCell(p[0], p[1], { shift: true });
    });
    window.addEventListener("mouseup", () => { dragging = false; });
    this.scroll.tabIndex = 0;
    this.scroll.addEventListener("keydown", (ev) => {
      if (!this.sel.size) return;
      if (ev.key === "Escape") { this.clearSelection(); }
      else if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === "c") { ev.preventDefault(); this.copySelection(); }
      else if (ev.key === "Delete") {
        ev.preventDefault();
        const byCol = new Map();
        for (const { r, col } of this.selected().cells) {
          if (model.canExclude(col) || CBA.displayValue(r, col, model.settings.decimal) === "") continue;
          if (!byCol.has(col)) byCol.set(col, []);
          byCol.get(col).push(r);
        }
        if (byCol.size && model.mode === "folder" && !model.busy) model.askExcluirOps([...byCol].map(([col, rows]) => ({ what: "cell", col, rows })));
      }
    });
    model.observe(["result", "selection", "search", "sort", "show", "planilha", "colFilters"], () => this.update());
  }

  update() {
    const m = this.model;
    const res = m.result;
    if (!res) return;
    if (res !== this.res) { this.res = res; this.widths = this.measure(res); }
    this.rows = m.visibleRows();
    this.table.rows_ = this.rows; // para o botão direito achar a linha clicada
    this.scroll.scrollTop = 0;
    this.layout();
    const empty = $("table-empty");
    empty.hidden = this.rows.length > 0;
    if (!this.rows.length) {
      const q = m.search.trim();
      empty.innerHTML = q
        ? `<strong>Nenhum resultado para “${esc(q)}”</strong><span>Confira a grafia ou busque outro termo.</span>`
        : Object.keys(m.colFilters).length
          ? `<strong>Nenhuma linha com esses filtros</strong><span>Mude os valores marcados em Filtrar, ou tire um filtro clicando no ×.</span>`
        : m.selection && !m.selection.length
          ? `<strong>Nenhum arquivo marcado</strong><span>Marque os arquivos na barra lateral, ou clique em Todos os arquivos.</span>`
          : m.show !== "all"
            ? `<strong>Nenhuma linha ${m.show === "new" ? "nova" : "já gravada"}</strong><span>${m.show === "new" ? "Tudo o que está marcado já está na planilha." : "Nada do que está marcado está na planilha ainda."}</span>`
            : !m.isAll()
              ? `<strong>${m.selection.length === 1 ? "Este arquivo não entrou" : "Estes arquivos não entraram"} na tabela</strong><span>O motivo está em Erros e avisos, acima.</span>`
          : `<strong>Nenhuma linha</strong><span>Nenhum arquivo trouxe linhas com "Internal char no." preenchido. Veja os erros e avisos acima.</span>`;
    }
    this.range = [-1, -1];
    this.cols = [-1, -1];
    this.sel = new Set(); // a ordem das linhas mudou: a seleção recomeça
    this.anchor = null;
    this.paint();
  }

  // ---------- seleção ----------
  isSelected(i, c) { return this.sel.has(i + "|" + c); }
  selectCell(i, c, { shift, ctrl }) {
    if (shift && this.anchor) {
      const [i0, c0] = this.anchor;
      if (!ctrl) this.sel = new Set();
      for (let a = Math.min(i0, i); a <= Math.max(i0, i); a++) for (let b = Math.min(c0, c); b <= Math.max(c0, c); b++) this.sel.add(a + "|" + b);
    } else if (ctrl) {
      const k = i + "|" + c;
      if (this.sel.has(k)) this.sel.delete(k); else this.sel.add(k);
      this.anchor = [i, c];
    } else {
      this.sel = new Set([i + "|" + c]);
      this.anchor = [i, c];
    }
    this.markSelection();
  }
  clearSelection() { this.sel = new Set(); this.anchor = null; this.markSelection(); }
  markSelection() {
    for (const td of this.table.tBodies[0].querySelectorAll("td[data-c]")) {
      td.classList.toggle("sel", this.sel.has(td.parentElement.dataset.i + "|" + td.dataset.c));
    }
  }
  // As células selecionadas, na ordem da tabela, e as linhas e colunas que elas tocam.
  selected() {
    const cols = this.res ? this.res.cols : [];
    const cells = [...this.sel].map((k) => k.split("|").map(Number)).filter(([i, c]) => this.rows[i] && cols[c])
      .sort((a, b) => a[0] - b[0] || a[1] - b[1]).map(([i, c]) => ({ i, c, r: this.rows[i], col: cols[c] }));
    const rows = [...new Set(cells.map((x) => x.r))];
    const colIdx = [...new Set(cells.map((x) => x.c))].sort((a, b) => a - b);
    return { cells, rows, cols: colIdx.map((c) => cols[c]) };
  }
  // Ctrl+C: as células selecionadas como texto separado por tabulação, para colar no Excel.
  copySelection() {
    const { cells } = this.selected();
    if (!cells.length) return;
    const dec = this.model.settings.decimal;
    const rowsI = [...new Set(cells.map((x) => x.i))], colsI = [...new Set(cells.map((x) => x.c))].sort((a, b) => a - b);
    const tsv = rowsI.map((i) => colsI.map((c) => (this.sel.has(i + "|" + c) ? CBA.displayValue(this.rows[i], this.res.cols[c], dec) : "")).join("\t")).join("\r\n");
    const done = () => this.model.notify(`${plural(cells.length, "célula copiada", "células copiadas")}. Cole no Excel com Ctrl+V.`, "ok");
    navigator.clipboard.writeText(tsv).then(done, () => {
      const ta = document.createElement("textarea");
      ta.value = tsv;
      document.body.appendChild(ta);
      ta.select();
      if (document.execCommand("copy")) done();
      ta.remove();
    });
  }

  measure(res) {
    const dec = this.model.settings.decimal;
    const sample = res.rows.slice(0, 800);
    return res.cols.map((c) => {
      const code = !CBA.BASE_COLS.includes(c);
      // Arquivo Origem: o nome inteiro do arquivo, de todas as linhas (os nomes das listas BoQ são longos).
      const whole = c === "Arquivo Origem";
      let w = c.length * (code ? 7.4 : 7.1) + 40;
      for (const r of whole ? res.rows : sample) w = Math.max(w, CBA.displayValue(r, c, dec).length * (whole ? 7.6 : 7.2) + 28);
      return Math.round(Math.min(whole ? 900 : 340, Math.max(76, w)));
    });
  }

  // Larguras fixas por coluna: com elas dá para desenhar só as colunas visíveis (como as linhas) e o resto da
  // largura vira uma célula vazia de cada lado. Com as características fora da lista são mais de mil colunas.
  layout() {
    this.left = [0];
    for (const w of this.widths) this.left.push(this.left[this.left.length - 1] + w);
    this.table.style.width = this.left[this.left.length - 1] + "px";
    this.table.querySelector("colgroup").innerHTML = this.widths.map((w) => `<col style="width:${w}px">`).join("");
  }

  visibleCols() {
    const n = this.res.cols.length;
    if (n <= 40) return [0, n];
    const x0 = this.scroll.scrollLeft, x1 = x0 + this.scroll.clientWidth;
    let c0 = 0;
    while (c0 < n && this.left[c0 + 1] <= x0) c0++;
    let c1 = c0;
    while (c1 < n && this.left[c1] < x1) c1++;
    return [Math.max(0, c0 - 3), Math.min(n, c1 + 3)];
  }

  renderHead(c0, c1) {
    const { cols } = this.res;
    const sort = this.model.sort;
    const pad = (k) => (k > 0 ? `<th class="hsp" colspan="${k}" aria-hidden="true"></th>` : "");
    this.table.tHead.innerHTML = "<tr>" + pad(c0) + cols.slice(c0, c1).map((c) => {
      const cls = [/^[A-Z0-9]+(_[A-Z0-9]+)+$/.test(c) ? "code" : "", CBA.NUM_COLS.has(c) ? "n" : ""].join(" ").trim();
      const s = sort && sort.col === c ? icon(sort.dir === "asc" ? "up" : "down") : "";
      const aria = sort && sort.col === c ? (sort.dir === "asc" ? "ascending" : "descending") : "none";
      return `<th scope="col" aria-sort="${aria}"${cls ? ` class="${cls}"` : ""}><button type="button" data-col="${esc(c)}" title="Ordenar por ${esc(c)}">${esc(c)}${s}</button></th>`;
    }).join("") + pad(cols.length - c1) + "</tr>";
  }

  schedule(force) {
    if (force) { this.range = [-1, -1]; this.cols = [-1, -1]; }
    if (this.raf) return;
    this.raf = requestAnimationFrame(() => { this.raf = 0; this.paint(); });
  }

  paint() {
    if (!this.res) return;
    const n = this.rows.length;
    const cols = this.res.cols;
    const top = Math.max(0, this.scroll.scrollTop - this.headH);
    const start = Math.max(0, Math.floor(top / this.rowH) - 10);
    const end = Math.min(n, start + Math.ceil(this.scroll.clientHeight / this.rowH) + 20);
    const [c0, c1] = this.visibleCols();
    if (start === this.range[0] && end === this.range[1] && c0 === this.cols[0] && c1 === this.cols[1]) return;
    if (c0 !== this.cols[0] || c1 !== this.cols[1]) this.renderHead(c0, c1);
    this.range = [start, end];
    this.cols = [c0, c1];
    const shown = cols.slice(c0, c1);
    const lead = c0 > 0 ? `<td class="hsp" colspan="${c0}"></td>` : "";
    const tail = c1 < cols.length ? `<td class="hsp" colspan="${cols.length - c1}"></td>` : "";
    const dec = this.model.settings.decimal;
    const pend = this.model.pending().set;
    const spacer = (rows) => `<tr class="spacer" aria-hidden="true"><td colspan="${cols.length}" style="height:${rows * this.rowH}px"></td></tr>`;
    let h = start ? spacer(start) : "";
    for (let i = start; i < end; i++) {
      const r = this.rows[i];
      const cls = [i % 2 ? "alt" : "", pend.has(r) ? "new" : ""].join(" ").trim();
      h += `<tr data-i="${i}"${cls ? ` class="${cls}"` : ""}${pend.has(r) ? ' title="Novo: ainda não está na planilha"' : ""}>` + lead + shown.map((c, k) => {
        const t = CBA.displayValue(r, c, dec);
        const n = CBA.NUM_COLS.has(c);
        const cls = [n ? "n" : "", this.sel.has(i + "|" + (c0 + k)) ? "sel" : ""].join(" ").trim();
        return `<td data-c="${c0 + k}"${cls ? ` class="${cls}"` : ""}${t.length > 36 ? ` title="${esc(t)}"` : ""}>${esc(t)}</td>`;
      }).join("") + tail + "</tr>";
    }
    if (end < n) h += spacer(n - end);
    this.table.tBodies[0].innerHTML = h;
  }
}

function SettingsSheet(model) {
  const back = $("settings");
  const sheetInput = $("opt-sheet");
  let lastFocus = null;
  model.observe(["settingsOpen", "settings"], () => {
    const s = model.settings;
    if (document.activeElement !== sheetInput) sheetInput.value = s.sheet;
    $("opt-backup").checked = s.backup;
    $("opt-autoupdate").checked = s.autoUpdate !== false;
    document.documentElement.dataset.theme = s.theme;
    for (const b of document.querySelectorAll("#opt-theme [data-theme-choice]")) b.setAttribute("aria-checked", String(b.dataset.themeChoice === s.theme));
    for (const b of document.querySelectorAll("#opt-decimal [data-decimal]")) b.setAttribute("aria-checked", String(b.dataset.decimal === s.decimal));
    for (const b of document.querySelectorAll("#opt-repeated [data-repeated]")) b.setAttribute("aria-checked", String(b.dataset.repeated === s.repeated));
    const open = model.settingsOpen;
    if (open && back.hidden) { lastFocus = document.activeElement; back.hidden = false; picker.open(model.kind); $("col-search").focus(); }
    if (!open && !back.hidden) { back.hidden = true; if (lastFocus) lastFocus.focus(); }
  });
  sheetInput.addEventListener("change", () => model.updateSettings({ sheet: sheetInput.value.trim() || "Data" }));
  const picker = ColumnPicker(model);
  $("opt-backup").addEventListener("change", (ev) => model.updateSettings({ backup: ev.target.checked }));
  $("opt-autoupdate").addEventListener("change", (ev) => model.updateSettings({ autoUpdate: ev.target.checked }));
  $("opt-theme").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-theme-choice]");
    if (b) model.updateSettings({ theme: b.dataset.themeChoice });
  });
  $("opt-decimal").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-decimal]");
    if (b) model.updateSettings({ decimal: b.dataset.decimal });
  });
  $("opt-repeated").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-repeated]");
    if (b) model.updateSettings({ repeated: b.dataset.repeated });
  });
  back.addEventListener("click", (ev) => { if (ev.target === back) model.settingsOpen = false; });
}

// Ajustes > Colunas de cada processo: todas as colunas que os arquivos da aba trazem (no SAP as colunas da aba Data e
// cada característica; nas listas BoQ cada coluna da linha com SAP POS Number, com o nome da lista), todas marcadas de começo. Desmarcar
// tira a coluna do consolidado; as setas mudam a ordem. O SAP e as listas BoQ têm cada um a sua lista.
function ColumnPicker(model) {
  const list = $("col-list"), search = $("col-search");
  let kind = "sap", query = "";
  const keys = () => (kind === "boq" ? ["boqColumns", "boqHidden"] : ["columns", "hidden"]);
  const own = () => CBA.columnsOf(model.settings, kind);
  // Todas as colunas lidas, na ordem dos Ajustes (com as desmarcadas no lugar delas).
  const all = () => CBA.arrange(model.available[kind] || [], own().order, []);
  const isOff = (c) => own().hidden.some((h) => CBA.canon(h) === CBA.canon(c));
  const saveOrder = (cols) => {
    const rest = own().order.filter((c) => !cols.some((x) => CBA.canon(x) === CBA.canon(c)));
    model.updateSettings({ [keys()[0]]: CBA.cleanColumns([...cols, ...rest]) });
  };
  const saveHidden = (cols) => model.updateSettings({ [keys()[1]]: CBA.cleanColumns(cols.filter((c) => !CBA.KEY_COLS.includes(c))) });
  const arrow = (d) => `<svg viewBox="0 0 20 20" aria-hidden="true">${d === "up" ? ICON.up : ICON.down}</svg>`;
  const isCode = (c) => /^[A-Z0-9]+(_[A-Z0-9]+)+$/.test(c);
  function draw() {
    const cols = all();
    for (const b of document.querySelectorAll("#cols-kind [data-cols-kind]")) b.setAttribute("aria-checked", String(b.dataset.colsKind === kind));
    const q = fold(query.trim());
    const shown = cols.map((c, i) => [c, i]).filter(([c]) => !q || fold(c).includes(q));
    const item = (c, i) => {
      const key = CBA.KEY_COLS.includes(c), on = key || !isOff(c);
      return `<li class="${on ? "" : "off"}"><label><input type="checkbox" data-col="${esc(c)}"${on ? " checked" : ""}${key ? ' disabled title="Necessária para gravar na planilha sem repetir itens"' : ""}>` +
        `<span class="name${isCode(c) ? " code" : ""}" title="${esc(c)}">${esc(c)}</span>${key ? '<span class="hint">sempre</span>' : ""}` +
        `${c === (kind === "boq" ? "Qty of Modules" : "Order Quantity") ? '<span class="hint">os gráficos somam esta coluna</span>' : ""}</label>` +
        `<button class="move" type="button" data-move="-1" data-at="${i}" aria-label="Subir ${esc(c)}"${i === 0 ? " disabled" : ""}>${arrow("up")}</button>` +
        `<button class="move" type="button" data-move="1" data-at="${i}" aria-label="Descer ${esc(c)}"${i === cols.length - 1 ? " disabled" : ""}>${arrow("down")}</button></li>`;
    };
    const LIMIT = 400;
    const label = kind === "boq" ? "Listas BoQ" : "Arquivos do SAP";
    let h = shown.length
      ? shown.slice(0, LIMIT).map(([c, i]) => item(c, i)).join("")
      : `<li class="note">${cols.length ? "Nenhuma coluna com esse nome." : `Abra a aba ${label} para ver as colunas que os arquivos dela trazem.`}</li>`;
    if (shown.length > LIMIT) h += `<li class="note">e mais ${fmtInt(shown.length - LIMIT)}: use a busca.</li>`;
    const top = list.scrollTop;
    list.innerHTML = h;
    list.scrollTop = top;
    const on = cols.filter((c) => CBA.KEY_COLS.includes(c) || !isOff(c)).length;
    $("col-count").textContent = cols.length ? `${fmtInt(on)} marcadas de ${fmtInt(cols.length)}` : "";
    $("col-mark").textContent = q ? "Marcar as que aparecem" : "Marcar todas";
    $("col-unmark").textContent = q ? "Desmarcar as que aparecem" : "Desmarcar todas";
    $("col-mark").hidden = $("col-unmark").hidden = !cols.length;
    $("col-footer").textContent = kind === "boq"
      ? "Todas as colunas das listas BoQ (a linha com SAP POS Number), com o nome que têm na lista, mais Sales Doc. (SU Order No), Item (SAP POS Number), Created On (Order Date) e Arquivo Origem. Desmarque as que não vão para o consolidado; as setas mudam a ordem."
      : "Todas as colunas da aba Data dos arquivos do SAP e cada característica que eles trazem. Desmarque as que não vão para o consolidado; as setas mudam a ordem.";
  }
  // As colunas adicionadas pela célula, da aba escolhida: tirar uma e adicionar outra.
  function drawAdded() {
    const defs = model.addedCols(kind);
    $("added-list").innerHTML = defs.length
      ? defs.map((d, i) => `<li><span class="name" title="${esc(d.name)}">${esc(d.name)}</span>` +
        `<span class="hint">${colLetter(d.col)}${d.row + 1} para baixo · ${esc(addedWhere(d))}</span>` +
        `<button class="link" type="button" data-remove-added="${i}" aria-label="Tirar a coluna ${esc(d.name)}">Tirar</button></li>`).join("")
      : `<li class="note">Nenhuma.</li>`;
    const here = kind === model.kind;
    $("added-new").disabled = !here;
    $("added-new").title = here ? "" : `Abra a aba ${kind === "boq" ? "Listas BoQ" : "Arquivos do SAP"} para escolher a célula num arquivo dela.`;
  }
  model.observe(["settings", "available", "settingsOpen"], () => { if (model.settingsOpen) { draw(); drawAdded(); } });
  $("added-list").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-remove-added]");
    if (b) model.removeAddedCol(kind, +b.dataset.removeAdded);
  });
  $("added-new").addEventListener("click", () => model.openAddCol());
  list.addEventListener("change", (ev) => {
    const box = ev.target.closest("[data-col]");
    if (!box) return;
    const c = box.dataset.col, hidden = own().hidden.filter((h) => CBA.canon(h) !== CBA.canon(c));
    saveHidden(box.checked ? hidden : [...hidden, c]);
  });
  list.addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-move]");
    if (!b || b.disabled) return;
    const cols = all().slice(), i = +b.dataset.at, j = i + +b.dataset.move;
    if (j < 0 || j >= cols.length) return;
    [cols[i], cols[j]] = [cols[j], cols[i]];
    saveOrder(cols);
  });
  $("cols-kind").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-cols-kind]");
    if (b) { kind = b.dataset.colsKind; query = ""; search.value = ""; list.scrollTop = 0; draw(); drawAdded(); }
  });
  let typingSearch;
  search.addEventListener("input", () => { clearTimeout(typingSearch); typingSearch = setTimeout(() => { query = search.value; draw(); }, 120); });
  const visible = () => [...list.querySelectorAll("input[data-col]")].map((x) => x.dataset.col);
  $("col-mark").addEventListener("click", () => {
    const show = new Set(visible().map(CBA.canon));
    saveHidden(own().hidden.filter((h) => !show.has(CBA.canon(h))));
  });
  $("col-unmark").addEventListener("click", () => saveHidden([...own().hidden, ...visible().filter((c) => !isOff(c))]));
  $("col-default").addEventListener("click", () => {
    const d = CBA.defaultSettings();
    model.updateSettings({ [keys()[0]]: d[keys()[0]], [keys()[1]]: [] });
  });
  return { open(k) { kind = k; query = ""; search.value = ""; list.scrollTop = 0; draw(); drawAdded(); } };
}

// Aba lida de cada arquivo: as regras automáticas (valem para todos os arquivos da aba do app, na ordem; a primeira
// que acha uma aba decide) e, embaixo, cada arquivo com a aba que foi lida e um seletor para escolher outra; marcando
// vários arquivos, a mesma aba em todos de uma vez. Sugestões prontas a partir das abas que os arquivos têm.
const RULE_KINDS = [["comeca", "O nome da aba começa com", true], ["nome", "A aba se chama", true], ["contem", "O nome da aba contém", true],
  ["termina", "O nome da aba termina com", true], ["coluna", "A aba tem a coluna", true], ["protegida", "É a aba protegida (cadeado)", false],
  ["primeira", "É a primeira aba", false], ["ultima", "É a última aba", false]];
function ruleText(r) {
  const k = RULE_KINDS.find((x) => x[0] === r.kind);
  return k ? (k[2] ? `${k[1]} “${r.text}”` : k[1]) : r.kind;
}
// A regra serve em quantos arquivos (pelos nomes das abas; "coluna" e "protegida" só o programa sabe).
// A regra acha aba entre estes nomes? null quando só o programa sabe (coluna, protegida).
function ruleMatches(r, names) {
  const t = fold(String(r.text || "").trim());
  switch (r.kind) {
    case "nome": return names.some((n) => fold(n.trim()) === t);
    case "contem": return names.some((n) => fold(n).includes(t));
    case "comeca": return names.some((n) => fold(n.trim()).startsWith(t));
    case "termina": return names.some((n) => fold(n.trim()).endsWith(t));
    case "primeira": case "ultima": return names.length > 0;
    default: return null;
  }
}
function ruleHits(r, files) {
  const known = files.filter((f) => f.sheets && f.sheets.length);
  const hits = known.map((f) => ruleMatches(r, f.sheets));
  return hits.includes(null) ? null : [hits.filter(Boolean).length, known.length];
}
function SheetsView(model) {
  const back = $("abas"), list = $("abas-files"), q = $("abas-q"), kindSel = $("abas-rule-kind"), textIn = $("abas-rule-text");
  let marked = new Set(), lastFocus = null, missRule = null; // missRule: só os arquivos em que essa regra não acha aba
  const files = () => model.files.filter((f) => !f.temp);
  kindSel.innerHTML = RULE_KINDS.map(([k, label]) => `<option value="${k}">${label}</option>`).join("");
  const why = (f) => {
    const w = f.sheetWhy || "";
    if (f.status === "error") return { text: f.note || "Não foi lido", err: true };
    if (!f.sheetRead) return { text: f.status === "reading" || f.status === "pending" ? "Lendo…" : "" };
    if (w === "escolhida") return { text: "escolhida à mão" };
    if (/^regra/.test(w)) return { text: "pela " + w.replace(/:.*/, "") };
    return { text: { protegida: "a protegida (cadeado)", agrupada: "a BoQ_Grouped mais nova", BoQ: "a aba BoQ" }[w] || "padrão do app" };
  };
  function draw() {
    if (back.hidden) return;
    const all = files(), picks = model.sheetPicks(), rules = model.sheetRules();
    $("abas-title").textContent = `Aba lida de cada arquivo · ${model.kind === "boq" ? "Listas BoQ" : "Arquivos do SAP"}`;
    $("abas-default").textContent = model.kind === "boq"
      ? "a aba protegida (com cadeado); senão a BoQ_Grouped mais nova; senão a aba BoQ."
      : `a aba "${model.settings.sheet}" (Ajustes > Planilha) ou, sem ela, a primeira com Sales Doc., Item e Internal char no.`;
    // regras
    $("abas-rules").innerHTML = rules.length ? rules.map((r, i) => {
      const h = ruleHits(r, all);
      return `<li><span class="num">${i + 1}</span><span class="txt">${esc(ruleText(r))}</span>` +
        `<span class="hits">${h ? `acha aba em ${fmtInt(h[0])} de ${fmtInt(h[1])} arquivos` : ""}</span>` +
        (h && h[0] < h[1] ? `<button class="link" type="button" data-rule-miss="${i}">Ver os ${fmtInt(h[1] - h[0])} sem</button>` : "") +
        `<button class="move" type="button" data-rule-move="-1" data-at="${i}" aria-label="Subir a regra"${i === 0 ? " disabled" : ""}><svg viewBox="0 0 20 20" aria-hidden="true">${ICON.up}</svg></button>` +
        `<button class="move" type="button" data-rule-move="1" data-at="${i}" aria-label="Descer a regra"${i === rules.length - 1 ? " disabled" : ""}><svg viewBox="0 0 20 20" aria-hidden="true">${ICON.down}</svg></button>` +
        `<button class="link" type="button" data-rule-del="${i}">Tirar</button></li>`;
    }).join("") : `<li class="note">Nenhuma regra: vale o padrão do app.</li>`;
    textIn.hidden = !RULE_KINDS.find((k) => k[0] === kindSel.value)[2];
    // sugestões: as abas que mais arquivos têm, e o começo comum dos nomes (BoQ_Grouped_02072026 145339 -> BoQ_Grouped)
    const count = new Map(), prefix = new Map();
    for (const f of all) {
      for (const n of new Set(f.sheets || [])) count.set(n, (count.get(n) || 0) + 1);
      for (const p of new Set((f.sheets || []).map((n) => n.replace(/[\d\s_\-.]+$/, "")).filter((p) => p.length >= 3))) prefix.set(p, (prefix.get(p) || 0) + 1);
    }
    const sug = [];
    for (const [p, n] of [...prefix].sort((a, b) => b[1] - a[1]).slice(0, 4))
      if (![...count.keys()].every((k) => k === p)) sug.push({ kind: "comeca", text: p, n });
    for (const [name, n] of [...count].sort((a, b) => b[1] - a[1]).slice(0, 6)) sug.push({ kind: "nome", text: name, n });
    const has = (r) => rules.some((x) => x.kind === r.kind && fold(x.text || "") === fold(r.text || ""));
    $("abas-suggest").innerHTML = sug.filter((r) => !has(r)).slice(0, 8).map((r) =>
      `<button class="chip-btn" type="button" data-sug="${esc(JSON.stringify({ kind: r.kind, text: r.text }))}">${r.kind === "comeca" ? "Começa com" : "Se chama"} “${esc(r.text)}” <span>${fmtInt(r.n)} arq.</span></button>`).join("");
    $("abas-suggest-row").hidden = !$("abas-suggest").innerHTML;
    // arquivos
    const query = fold(q.value.trim());
    if (missRule != null && !rules[missRule]) missRule = null;
    const miss = missRule != null ? rules[missRule] : null;
    const shown = all.filter((f) => (!query || fold(f.rel).includes(query) || fold(f.sheetRead || "").includes(query)) &&
      (!miss || ((f.sheets || []).length > 0 && ruleMatches(miss, f.sheets) === false)));
    $("abas-miss").hidden = !miss;
    if (miss) $("abas-miss-text").textContent = `${plural(shown.length, "arquivo em que", "arquivos em que")} a regra ${missRule + 1} (${ruleText(miss)}) não acha aba:`;
    marked = new Set([...marked].filter((rel) => all.some((f) => f.rel === rel)));
    list.innerHTML = shown.length ? shown.map((f) => {
      const pick = picks[f.rel] || "", w = why(f), names = f.sheets || [];
      const opts = `<option value=""${pick ? "" : " selected"}>Automático${!pick && f.sheetRead ? ` (lê “${esc(f.sheetRead)}”)` : ""}</option>` +
        names.map((n) => `<option value="${esc(n)}"${n === pick ? " selected" : ""}>${esc(n)}</option>`).join("") +
        (pick && !names.includes(pick) ? `<option value="${esc(pick)}" selected>${esc(pick)} (não existe mais)</option>` : "");
      return `<li class="${pick ? "picked" : ""}"><input type="checkbox" data-mark="${esc(f.rel)}"${marked.has(f.rel) ? " checked" : ""} aria-label="Marcar ${esc(f.rel)}">` +
        `<span class="name" title="${esc(f.rel)}">${esc(f.rel)}</span>` +
        `<select data-sheet-pick="${esc(f.rel)}"${names.length || pick ? "" : " disabled"} aria-label="Aba de ${esc(f.rel)}">${opts}</select>` +
        `<span class="why${w.err ? " err" : ""}" title="${esc(w.text)}">${esc(w.text)}</span></li>`;
    }).join("") : `<li class="note">Nenhum arquivo com esse nome.</li>`;
    $("abas-count").textContent = query ? `${fmtInt(shown.length)} de ${fmtInt(all.length)} arquivos` : `${fmtInt(all.length)} arquivos`;
    // marcados: a aba em comum
    const sel = all.filter((f) => marked.has(f.rel));
    const union = new Map();
    for (const f of sel) for (const n of new Set(f.sheets || [])) union.set(n, (union.get(n) || 0) + 1);
    $("abas-bulk-sheet").innerHTML = [...union].sort((a, b) => b[1] - a[1]).map(([n, k]) => `<option value="${esc(n)}">${esc(n)} (em ${fmtInt(k)} de ${fmtInt(sel.length)})</option>`).join("");
    $("abas-sel-count").textContent = sel.length ? `${plural(sel.length, "arquivo marcado", "arquivos marcados")}:` : "Marque arquivos para escolher a mesma aba em todos.";
    $("abas-bulk-sheet").disabled = $("abas-bulk-apply").disabled = !union.size;
    $("abas-bulk-auto").disabled = !sel.length;
    $("abas-picked").textContent = Object.keys(picks).length ? `${plural(Object.keys(picks).length, "arquivo com a aba escolhida à mão", "arquivos com a aba escolhida à mão")}.` : "";
  }
  model.observe(["abas"], () => {
    const open = !!model.abas;
    if (open && back.hidden) {
      lastFocus = document.activeElement;
      back.hidden = false;
      marked = new Set();
      missRule = null;
      q.value = model.abas.query || "";
      draw();
      (model.abas.query ? list.querySelector("select") : q)?.focus();
    }
    if (!open && !back.hidden) { back.hidden = true; if (lastFocus && document.contains(lastFocus)) lastFocus.focus(); }
  });
  model.observe(["files", "settings", "result", "busy"], draw);
  q.addEventListener("input", draw);
  kindSel.addEventListener("change", () => { textIn.hidden = !RULE_KINDS.find((k) => k[0] === kindSel.value)[2]; if (!textIn.hidden) textIn.focus(); });
  const addRule = (r) => {
    if (RULE_KINDS.find((k) => k[0] === r.kind)[2] && !String(r.text || "").trim()) { textIn.focus(); return; }
    model.setSheetRules([...model.sheetRules(), { kind: r.kind, ...(r.text ? { text: String(r.text).trim() } : {}) }]);
    textIn.value = "";
  };
  $("abas-rule-add").addEventListener("click", () => addRule({ kind: kindSel.value, text: textIn.value }));
  textIn.addEventListener("keydown", (ev) => { if (ev.key === "Enter") addRule({ kind: kindSel.value, text: textIn.value }); });
  $("abas-suggest").addEventListener("click", (ev) => { const b = ev.target.closest("[data-sug]"); if (b) addRule(JSON.parse(b.dataset.sug)); });
  $("abas-rules").addEventListener("click", (ev) => {
    const mb = ev.target.closest("[data-rule-miss]");
    if (mb) { missRule = +mb.dataset.ruleMiss; q.value = ""; draw(); return; }
    const rules = model.sheetRules().slice();
    const d = ev.target.closest("[data-rule-del]");
    if (d) { rules.splice(+d.dataset.ruleDel, 1); model.setSheetRules(rules); return; }
    const m = ev.target.closest("[data-rule-move]");
    if (m && !m.disabled) { const i = +m.dataset.at, j = i + +m.dataset.ruleMove; [rules[i], rules[j]] = [rules[j], rules[i]]; model.setSheetRules(rules); }
  });
  list.addEventListener("change", (ev) => {
    const s = ev.target.closest("[data-sheet-pick]");
    if (s) { model.setSheetPick([s.dataset.sheetPick], s.value); return; }
    const m = ev.target.closest("[data-mark]");
    if (m) { if (m.checked) marked.add(m.dataset.mark); else marked.delete(m.dataset.mark); draw(); }
  });
  const shownRels = () => [...list.querySelectorAll("[data-mark]")].map((x) => x.dataset.mark);
  $("abas-mark-all").addEventListener("click", () => { for (const r of shownRels()) marked.add(r); draw(); });
  $("abas-mark-none").addEventListener("click", () => { marked = new Set(); draw(); });
  $("abas-bulk-apply").addEventListener("click", () => {
    const sheet = $("abas-bulk-sheet").value;
    const rels = files().filter((f) => marked.has(f.rel) && (f.sheets || []).includes(sheet)).map((f) => f.rel);
    if (sheet && rels.length) { model.setSheetPick(rels, sheet); model.notify(`A aba “${sheet}” vai ser lida em ${plural(rels.length, "arquivo", "arquivos")}.`, "ok"); }
  });
  $("abas-bulk-auto").addEventListener("click", () => { model.setSheetPick([...marked], ""); });
  $("abas-clear").addEventListener("click", () => model.setSheetPick(Object.keys(model.sheetPicks()), ""));
  $("abas-miss-off").addEventListener("click", () => { missRule = null; draw(); });
  $("abas-miss-copy").addEventListener("click", () => {
    const names = shownRels();
    const done = () => model.notify(`${plural(names.length, "nome copiado", "nomes copiados")}. Cole com Ctrl+V.`, "ok");
    navigator.clipboard.writeText(names.join("\r\n")).then(done, () => model.notify("Não foi possível copiar.", "error"));
  });
  back.addEventListener("click", (ev) => { if (ev.target === back) model.abas = null; });
}

// Onde a coluna adicionada é lida, em palavras.
function addedWhere(d) {
  if (d.scope === "arquivo") return `só em ${d.file || "um arquivo"} (aba "${d.sheet}")`;
  if (d.sheetMode === "lida") return "em todos os arquivos, na aba que o app lê de cada um";
  if (d.sheetMode === "posicao") return `em todos os arquivos, na ${(d.index || 0) + 1}ª aba de cada um`;
  return `em todos os arquivos, na aba "${d.sheet}"`;
}

// A letra da coluna do Excel (0 = A, 26 = AA).
function colLetter(n) {
  let s = "";
  for (n += 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

// Adicionar coluna, em 3 passos: 1. o arquivo (com busca) e a aba dele; 2. a primeira célula, clicando na aba inteira
// (todas as linhas e colunas, como no Excel), buscando um texto ou indo a um endereço (Q5), ou com as setas; 3. o nome:
// com algo escrito na célula, pergunta se quer mudar (senão fica o da célula); vazia, pede um. Os dados são tudo o que
// está abaixo da célula, e a coluna vale para todos os arquivos da aba (a mesma aba e célula).
function AddColumnView(model) {
  const back = $("addcol"), grid = $("addcol-grid"), sizer = $("addcol-sizer"), layer = $("addcol-layer"), nameIn = $("addcol-name");
  const fileQ = $("addcol-file-q"), fileList = $("addcol-files"), sheetSel = $("addcol-sheet"), cellQ = $("addcol-cell-q"), hits = $("addcol-hits");
  const CW = 132, RH = 26, HW = 56, HH = 26; // largura da coluna, altura da linha, cabeçalhos
  let data = null, width = 0, sel = null, rename = false, token = 0, lastFocus = null, fileRel = "", frame = 0, scope = "todos", sheetMode = "nome";
  const files = () => model.files.filter((f) => !f.temp && f.status !== "error");
  const textOf = (v) => (v == null ? "" : typeof v === "number" ? CBA.fmtNum(v, model.settings.decimal) : String(v));
  const cell = (r, c) => textOf((data.rows[r] || [])[c]);
  const kindLabel = () => (model.kind === "boq" ? "Listas BoQ" : "Arquivos do SAP");

  // ---- passo 1: o arquivo e a aba ----
  function drawFiles() {
    const q = fold(fileQ.value.trim()), all = files();
    const shown = all.filter((f) => !q || fold(f.rel).includes(q));
    fileList.innerHTML = shown.length
      ? shown.map((f) => `<li><button type="button" data-file="${esc(f.rel)}" aria-pressed="${f.rel === fileRel}" title="${esc(f.rel)}">${esc(f.rel)}</button></li>`).join("")
      : `<li class="note">Nenhum arquivo com esse nome.</li>`;
    $("addcol-file-count").textContent = q ? `${fmtInt(shown.length)} de ${fmtInt(all.length)} arquivos` : `${fmtInt(all.length)} arquivos`;
  }
  async function load(rel, sheet) {
    const f = files().find((x) => x.rel === rel);
    if (!f) return;
    fileRel = rel;
    drawFiles();
    const my = ++token;
    data = null; sel = null; width = 0;
    layer.innerHTML = "";
    sizer.style.width = sizer.style.height = "0px";
    $("addcol-size").textContent = `Lendo ${f.name}…`;
    hits.innerHTML = ""; hits.hidden = true;
    step();
    let r;
    try { r = await model.native.cells(f.id, model.kind, sheet, f.sheetRead || model.settings.sheet); }
    catch (err) { r = { problem: err.message }; }
    if (my !== token) return;
    if (r.problem) { $("addcol-size").textContent = r.problem; sheetSel.innerHTML = ""; return; }
    data = { ...r, file: f };
    // A aba que o app lê deste arquivo: nos outros arquivos, a que ele lê de cada um; outra: a que tem esse nome.
    sheetMode = f.sheetRead && r.sheet === f.sheetRead ? "lida" : "nome";
    width = Math.max(0, ...data.rows.map((x) => x.length));
    sheetSel.innerHTML = r.sheets.map((n) => `<option value="${esc(n)}"${n === r.sheet ? " selected" : ""}>${esc(n)}</option>`).join("");
    $("addcol-sheet-note").textContent = r.sheets.length > 1 ? `${r.sheets.length} abas neste arquivo` : "1 aba";
    sizer.style.width = HW + Math.max(1, width) * CW + "px";
    sizer.style.height = HH + Math.max(1, data.rows.length) * RH + "px";
    grid.scrollTop = grid.scrollLeft = 0;
    $("addcol-size").textContent = data.rows.length
      ? `Aba "${data.sheet}": ${fmtInt(data.rows.length)} linhas × ${fmtInt(width)} colunas (A até ${colLetter(Math.max(0, width - 1))}).` +
        (data.truncated ? ` Só as primeiras ${fmtInt(data.rows.length)} linhas aparecem aqui; a coluna adicionada lê todas.` : "")
      : `A aba "${data.sheet}" está vazia.`;
    render();
    search();
  }

  // ---- passo 2: a aba inteira, desenhando só o pedaço que está à vista ----
  function render() {
    frame = 0;
    if (!data) return;
    const st = grid.scrollTop, sl = grid.scrollLeft, vw = grid.clientWidth, vh = grid.clientHeight, n = data.rows.length;
    const r0 = Math.max(0, Math.floor((st - HH) / RH) - 2), r1 = Math.min(n, Math.ceil((st + vh) / RH) + 2);
    const c0 = Math.max(0, Math.floor((sl - HW) / CW) - 1), c1 = Math.min(width, Math.ceil((sl + vw) / CW) + 1);
    let h = "";
    for (let r = r0; r < r1; r++) {
      for (let c = c0; c < c1; c++) {
        const t = cell(r, c);
        const cls = sel && c === sel.c ? (r === sel.r ? " pick" : r > sel.r ? " below" : "") : "";
        h += `<div class="vc${cls}${t ? "" : " empty"}" data-r="${r}" data-c="${c}" style="left:${HW + c * CW}px;top:${HH + r * RH}px" title="${esc(colLetter(c) + (r + 1) + (t ? ": " + t : ""))}">${esc(t)}</div>`;
      }
    }
    for (let c = c0; c < c1; c++) h += `<div class="vh colh${sel && sel.c === c ? " on" : ""}" style="left:${HW + c * CW}px;top:${st}px">${colLetter(c)}</div>`;
    for (let r = r0; r < r1; r++) h += `<div class="vh rowh${sel && sel.r === r ? " on" : ""}" style="left:${sl}px;top:${HH + r * RH}px">${r + 1}</div>`;
    h += `<div class="vh corner" style="left:${sl}px;top:${st}px"></div>`;
    layer.innerHTML = h;
  }
  const later = () => { if (!frame) frame = requestAnimationFrame(render); };
  grid.addEventListener("scroll", later);
  window.addEventListener("resize", () => { if (!back.hidden) later(); });
  // Leva a célula para dentro da área à vista.
  function reveal(r, c) {
    const top = HH + r * RH, left = HW + c * CW;
    if (top - HH < grid.scrollTop) grid.scrollTop = top - HH - RH;
    else if (top + RH > grid.scrollTop + grid.clientHeight) grid.scrollTop = top + RH * 3 - grid.clientHeight;
    if (left - HW < grid.scrollLeft) grid.scrollLeft = left - HW;
    else if (left + CW > grid.scrollLeft + grid.clientWidth) grid.scrollLeft = left + CW - grid.clientWidth;
  }
  function choose(r, c, scroll) {
    if (!data || r < 0 || c < 0 || r >= Math.max(1, data.rows.length) || c >= Math.max(1, width)) return;
    sel = { r, c };
    rename = false; nameIn.value = "";
    if (scroll) reveal(r, c);
    render();
    step();
  }
  layer.addEventListener("click", (ev) => {
    const d = ev.target.closest(".vc");
    if (d) { choose(+d.dataset.r, +d.dataset.c); grid.focus({ preventScroll: true }); }
  });
  grid.addEventListener("keydown", (ev) => {
    if (!data) return;
    const move = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[ev.key];
    if (move) { ev.preventDefault(); const s = sel || { r: 0, c: 0 }; choose(Math.max(0, s.r + move[0]), Math.max(0, s.c + move[1]), true); }
    else if (ev.key === "Enter") { ev.preventDefault(); ok(); }
  });
  // Buscar na aba: um texto (as células que têm) ou um endereço como Q5.
  const ADDR = /^\s*([A-Za-z]{1,3})\s*(\d+)\s*$/;
  const colOf = (letters) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  let typing;
  function search() {
    const raw = cellQ.value.trim();
    if (!data || !raw) { hits.innerHTML = ""; hits.hidden = true; return; }
    const out = [];
    const m = ADDR.exec(raw);
    if (m) out.push(`<li><button type="button" data-go="${+m[2] - 1},${colOf(m[1])}"><b>Ir para ${esc(m[1].toUpperCase() + m[2])}</b>${esc(cell(+m[2] - 1, colOf(m[1])) ? " · " + cell(+m[2] - 1, colOf(m[1])) : "")}</button></li>`);
    const q = fold(raw), LIMIT = 200;
    let found = 0;
    outer: for (let r = 0; r < data.rows.length; r++) {
      const row = data.rows[r];
      for (let c = 0; c < row.length; c++) {
        if (row[c] == null) continue;
        const t = textOf(row[c]);
        if (!fold(t).includes(q)) continue;
        if (++found > LIMIT) break outer;
        out.push(`<li><button type="button" data-go="${r},${c}"><b>${colLetter(c)}${r + 1}</b><span>${esc(t.length > 80 ? t.slice(0, 80) + "…" : t)}</span></button></li>`);
      }
    }
    if (found > LIMIT) out.push(`<li class="note">Mais de ${LIMIT} células com esse texto: escreva mais para achar.</li>`);
    if (!out.length) out.push(`<li class="note">Nenhuma célula com esse texto nesta aba.</li>`);
    hits.innerHTML = out.join("");
    hits.hidden = false;
  }
  cellQ.addEventListener("input", () => { clearTimeout(typing); typing = setTimeout(search, 160); });
  cellQ.addEventListener("keydown", (ev) => { if (ev.key === "Enter") { ev.preventDefault(); const b = hits.querySelector("[data-go]"); if (b) b.click(); } });
  hits.addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-go]");
    if (!b) return;
    const [r, c] = b.dataset.go.split(",").map(Number);
    choose(r, c, true);
    for (const x of hits.querySelectorAll("[data-go]")) x.setAttribute("aria-pressed", String(x === b));
  });

  // ---- passo 3: o nome e o que entra ----
  function step() {
    const box = $("addcol-step");
    for (const [i, on] of [[1, !!data], [2, !!sel], [3, !!sel && !!nameNow()]].entries())
      document.querySelector(`#addcol-steps [data-step="${on[0]}"]`).classList.toggle("done", on[1]);
    $("addcol-err").textContent = "";
    box.hidden = !sel;
    $("addcol-pickhint").hidden = !!sel;
    if (!sel) { $("addcol-ok").disabled = true; return; }
    const v = cell(sel.r, sel.c).trim(), addr = colLetter(sel.c) + (sel.r + 1);
    $("addcol-q").textContent = v ? `A célula ${addr} tem “${v}”. Quer mudar o nome?` : `A célula ${addr} está vazia. Dê um nome para a coluna:`;
    $("addcol-rename").hidden = !v;
    for (const b of document.querySelectorAll("#addcol-rename [data-rename]")) b.setAttribute("aria-checked", String((b.dataset.rename === "1") === rename));
    $("addcol-rename-keep").textContent = v ? `Não, manter “${v.length > 40 ? v.slice(0, 40) + "…" : v}”` : "";
    const ask = !v || rename;
    nameIn.hidden = !ask;
    if (ask && !nameIn.value) nameIn.value = v;
    // Os dados: tudo abaixo da célula; uma amostra deste arquivo.
    const vals = [];
    let count = 0, last = -1;
    for (let r = sel.r + 1; r < data.rows.length; r++) {
      const t = cell(r, sel.c).trim();
      if (!t) continue;
      count++; last = r;
      if (vals.length < 8) vals.push([r, t]);
    }
    const col = colLetter(sel.c);
    $("addcol-data").innerHTML = count
      ? `Os dados vão de <b>${col}${sel.r + 2}</b> até o fim da coluna: neste arquivo, ${plural(count, "valor", "valores")} (até ${col}${last + 1}).`
      : `Abaixo de ${addr} não há nada neste arquivo. Os outros arquivos da aba podem ter.`;
    $("addcol-sample").innerHTML = vals.map(([r, t]) => `<li><b>${col}${r + 1}</b><span>${esc(t.length > 60 ? t.slice(0, 60) + "…" : t)}</span></li>`).join("") +
      (count > vals.length ? `<li class="note">e mais ${fmtInt(count - vals.length)}</li>` : "");
    // Onde mais: em todos os arquivos (a mesma célula; a aba pelo nome, a lida de cada um ou a da mesma posição) ou só neste.
    const all = files(), index = data.sheets.indexOf(data.sheet);
    const byName = all.filter((f) => (f.sheets || []).some((n) => n.trim().toLowerCase() === data.sheet.trim().toLowerCase())).length;
    const byPos = all.filter((f) => (f.sheets || []).length > index).length;
    for (const b of document.querySelectorAll("#addcol-scope [data-scope]")) b.setAttribute("aria-checked", String(b.dataset.scope === scope));
    $("addcol-scope-all").textContent = `Em todos os ${fmtInt(all.length)} arquivos, na mesma célula (${addr})`;
    $("addcol-scope-one").textContent = `Só em ${data.file.name}`;
    $("addcol-mode").hidden = scope !== "todos";
    $("addcol-mode").innerHTML = [
      ["lida", `A aba que o app lê de cada arquivo`, ""],
      ["nome", `A aba que se chama “${data.sheet}”`, `${fmtInt(byName)} de ${fmtInt(all.length)} arquivos têm`],
      ["posicao", `A ${index + 1}ª aba de cada arquivo`, `${fmtInt(byPos)} de ${fmtInt(all.length)} arquivos têm`]
    ].map(([m, label, note]) => `<label class="viz-check"><input type="radio" name="addcol-mode" value="${m}"${m === sheetMode ? " checked" : ""}>${esc(label)}` +
      `${note ? `<span class="addcol-note"> · ${esc(note)}</span>` : ""}</label>`).join("");
    $("addcol-where").textContent = `${scope === "todos" ? `Nos outros arquivos, a mesma célula ${addr} ${sheetMode === "lida" ? "na aba que o app lê de cada um" : sheetMode === "posicao" ? `na ${index + 1}ª aba` : `na aba “${data.sheet}”`}` : "Os outros arquivos ficam com a coluna em branco"}. ` +
      `Cada valor vai para o item da mesma linha (${model.kind === "boq" ? "SAP POS Number" : "Sales Doc. e Item"}).`;
    $("addcol-ok").disabled = !nameNow();
  }
  const nameNow = () => {
    if (!sel || !data) return "";
    const v = cell(sel.r, sel.c).trim();
    return !v || rename ? nameIn.value.trim() : v;
  };
  model.observe(["addCol"], () => {
    const open = !!model.addCol;
    if (open && back.hidden) {
      lastFocus = document.activeElement;
      back.hidden = false;
      const list = files();
      const first = (model.selection && model.selection[0]) || model.anchor || (list[0] && list[0].rel);
      $("addcol-title").textContent = `Adicionar coluna · ${kindLabel()}`;
      fileQ.value = ""; cellQ.value = ""; sel = null; rename = false; nameIn.value = ""; scope = "todos";
      load(first, "");
      fileQ.focus();
    }
    if (!open && !back.hidden) { back.hidden = true; token++; if (lastFocus && document.contains(lastFocus)) lastFocus.focus(); }
  });
  fileQ.addEventListener("input", drawFiles);
  fileQ.addEventListener("keydown", (ev) => { if (ev.key === "Enter") { ev.preventDefault(); const b = fileList.querySelector("[data-file]"); if (b) b.click(); } });
  fileList.addEventListener("click", (ev) => { const b = ev.target.closest("[data-file]"); if (b) load(b.dataset.file, sheetSel.value); });
  sheetSel.addEventListener("change", () => load(fileRel, sheetSel.value));
  $("addcol-rename").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-rename]");
    if (!b) return;
    rename = b.dataset.rename === "1";
    step();
    if (rename) { nameIn.focus(); nameIn.select(); }
  });
  nameIn.addEventListener("input", () => { $("addcol-ok").disabled = !nameIn.value.trim(); $("addcol-err").textContent = ""; document.querySelector('#addcol-steps [data-step="3"]').classList.toggle("done", !!nameIn.value.trim()); });
  function ok() {
    if (!sel || !data || $("addcol-ok").disabled) return;
    $("addcol-err").textContent = model.saveAddedCol({ name: nameNow(), sheet: data.sheet, col: sel.c, row: sel.r, scope, file: data.file.rel,
      sheetMode, index: data.sheets.indexOf(data.sheet) });
  }
  $("addcol-ok").addEventListener("click", ok);
  $("addcol-scope").addEventListener("click", (ev) => { const b = ev.target.closest("[data-scope]"); if (b) { scope = b.dataset.scope; step(); } });
  $("addcol-mode").addEventListener("change", (ev) => { if (ev.target.name === "addcol-mode") { sheetMode = ev.target.value; step(); } });
  nameIn.addEventListener("keydown", (ev) => { if (ev.key === "Enter") ok(); });
  back.addEventListener("click", (ev) => { if (ev.target === back) model.addCol = null; });
}

// Em cima da tabela: Todas / Novas / Já gravadas, para conferir antes de gravar, e Regravar o arquivo aberto.
function TableBar(model) {
  model.observe(["planilha", "show", "selection", "result", "mode"], () => {
    const pl = model.planilha;
    const withPlanilha = !!pl && !pl.error && model.mode === "folder";
    $("table-bar").hidden = !model.result;
    $("show-filter").hidden = !withPlanilha;
    for (const b of document.querySelectorAll("#show-filter [data-show]")) b.setAttribute("aria-checked", String(b.dataset.show === model.show));
    const rels = model.isAll() ? model.selectable() : model.selection;
    $("regravar").hidden = !withPlanilha || !rels.length || model.savedIn(rels) === 0;
    $("regravar").textContent = model.isAll() && rels.length > 1 ? "Regravar todos os arquivos na planilha…"
      : rels.length > 1 ? `Regravar os ${fmtInt(rels.length)} arquivos marcados na planilha…` : "Regravar este arquivo na planilha…";
  });
  $("show-filter").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-show]");
    if (b) model.show = b.dataset.show;
  });
  ColumnFilter(model);
}

// Ver no gráfico, ao lado do Filtrar: escolhe os arquivos e abre o Painel só com eles. Começa marcado com os arquivos
// das linhas selecionadas na tabela; sem seleção, os das linhas filtradas; sem filtro, os marcados na barra lateral.
function ChartPick(model, lazy) {
  const wrap = $("chart-pick"), btn = $("chart-btn"), pop = $("chart-pop"), search = $("chart-search"), list = $("chart-values");
  let files = [], kept = new Set(), query = "";
  const fit = () => { if (!pop.hidden) pop.style.maxHeight = Math.max(220, window.innerHeight - pop.getBoundingClientRect().top - 12) + "px"; };
  window.addEventListener("resize", fit);
  const nameOf = (r) => String(r["Arquivo Origem"] ?? "");
  // Os arquivos da tabela desta aba, com quantas linhas cada um tem.
  function collect() {
    const res = model.result, count = new Map();
    if (res) for (const r of res.rows) { const n = nameOf(r); if (n) count.set(n, (count.get(n) || 0) + 1); }
    files = [...count.entries()].sort((a, b) => collator.compare(a[0], b[0]));
  }
  function preset() {
    const sel = lazy.selected().rows;
    if (sel.length) return [new Set(sel.map(nameOf)), `os arquivos das ${plural(sel.length, "linha selecionada", "linhas selecionadas")} na tabela`];
    if (model.isFiltered()) return [new Set(model.visibleRows().map(nameOf)), "os arquivos das linhas filtradas"];
    if (!model.isAll()) {
      const marked = new Set(model.selection);
      return [new Set(model.result.rows.filter((r) => marked.has(r.file)).map(nameOf)), "os arquivos marcados na barra lateral"];
    }
    return [new Set(files.map(([n]) => n)), "todos os arquivos da tabela"];
  }
  let why = "";
  function draw() {
    const q = fold(query.trim());
    const shown = files.filter(([n]) => !q || fold(n).includes(q));
    list.innerHTML = shown.length
      ? shown.map(([n, k]) => `<li><label><input type="checkbox" data-file="${esc(n)}"${kept.has(n) ? " checked" : ""}>` +
        `<span class="v" title="${esc(n)}">${esc(n)}</span><span class="n">${plural(k, "linha", "linhas")}</span></label></li>`).join("")
      : `<li class="note">${files.length ? "Nenhum arquivo com esse texto." : "A tabela não tem arquivos."}</li>`;
    const on = files.filter(([n]) => kept.has(n)).length;
    $("chart-count").textContent = `${fmtInt(on)} de ${fmtInt(files.length)} marcados`;
    $("chart-all").textContent = q ? "Marcar os que aparecem" : "Marcar todos";
    $("chart-none").textContent = q ? "Desmarcar os que aparecem" : "Desmarcar todos";
    $("chart-ok").disabled = !on;
    $("chart-note").textContent = `Começou com ${why}. O Painel mostra os arquivos lidos agora (gravados ou não); em cima dá para trocar para a planilha gravada.`;
  }
  const show = (open) => {
    pop.hidden = !open;
    btn.setAttribute("aria-expanded", String(open));
    if (!open) return;
    $("filter-pop").hidden = true; // um de cada vez
    $("filter-btn").setAttribute("aria-expanded", "false");
    collect();
    [kept, why] = preset();
    query = ""; search.value = "";
    draw(); fit(); search.focus();
  };
  const visible = () => [...list.querySelectorAll("input[data-file]")].map((x) => x.dataset.file);
  btn.addEventListener("click", (ev) => { ev.stopPropagation(); show(pop.hidden); });
  $("filter-btn").addEventListener("click", () => { if (!pop.hidden) show(false); });
  pop.addEventListener("click", (ev) => ev.stopPropagation());
  document.addEventListener("click", () => { if (!pop.hidden) show(false); });
  document.addEventListener("keydown", (ev) => { if (ev.key === "Escape" && !pop.hidden) { show(false); btn.focus(); } });
  let typing;
  search.addEventListener("input", () => { clearTimeout(typing); typing = setTimeout(() => { query = search.value; draw(); }, 100); });
  list.addEventListener("change", (ev) => {
    const box = ev.target.closest("[data-file]");
    if (!box) return;
    if (box.checked) kept.add(box.dataset.file); else kept.delete(box.dataset.file);
    draw();
  });
  $("chart-all").addEventListener("click", () => { for (const n of visible()) kept.add(n); draw(); });
  $("chart-none").addEventListener("click", () => { for (const n of visible()) kept.delete(n); draw(); });
  $("chart-ok").addEventListener("click", () => {
    const pick = files.map(([n]) => n).filter((n) => kept.has(n));
    if (!pick.length) return;
    show(false);
    model.openPainel({ files: pick });
  });
  model.observe(["result", "planilha", "mode", "busy"], () => {
    const pl = model.planilha;
    wrap.hidden = !model.result || !model.result.rows.length;
    btn.disabled = !pl || !!pl.error || !pl.exists || model.busy;
    btn.title = btn.disabled && !model.busy ? "Escolha a planilha desta aba para ver os gráficos"
      : "Abrir o Painel com os gráficos só dos arquivos que você escolher";
    if (btn.disabled && !pop.hidden) show(false);
  });
}

// Com Filtrar ou a busca ativos: Excluir as N linhas filtradas, ao lado do Filtrar.
function FilteredDelete(model) {
  const b = $("filtered-delete");
  model.observe(["result", "selection", "search", "show", "colFilters", "planilha", "mode", "busy"], () => {
    const n = model.result && model.isFiltered() ? model.visibleRows().length : 0;
    b.hidden = !n || model.mode !== "folder";
    b.textContent = `Excluir as ${fmtInt(n)} linhas filtradas…`;
    b.disabled = model.busy;
  });
  b.addEventListener("click", () => model.askExcluir("row", model.visibleRows().slice()));
}

// Filtrar, como o filtro do Excel: escolhe a coluna, busca entre os valores dela e marca os que ficam na tabela.
// Os filtros ativos ficam ao lado do botão (clicar abre de novo; × tira).
function ColumnFilter(model) {
  const btn = $("filter-btn"), pop = $("filter-pop"), colSel = $("filter-col"), search = $("filter-search"), list = $("filter-values");
  const BLANK = "(Em branco)";
  let col = null, query = "", values = [];
  const LIMIT = 500;
  // A caixa cabe na janela: a lista de valores encolhe e rola, e o OK fica em cima, sempre à vista.
  const fit = () => { if (!pop.hidden) pop.style.maxHeight = Math.max(220, window.innerHeight - pop.getBoundingClientRect().top - 12) + "px"; };
  window.addEventListener("resize", fit);
  const show = (open) => {
    pop.hidden = !open;
    btn.setAttribute("aria-expanded", String(open));
    if (open) { fill(); fit(); search.focus(); }
  };
  // Os valores da coluna nas linhas que a tabela mostraria sem o filtro dela (arquivos marcados, Todas/Novas/Já
  // gravadas e os outros filtros), com quantas linhas cada um tem.
  function collect() {
    const res = model.result;
    if (!res || !col) { values = []; return; }
    let rows = res.rows;
    if (model.selection !== null) { const set = new Set(model.selection); rows = rows.filter((r) => set.has(r.file)); }
    if (model.show === "new") { const set = model.pending().set; rows = rows.filter((r) => set.has(r)); }
    if (model.show === "saved") rows = rows.filter((r) => model.isSaved(r));
    rows = model.applyColFilters(rows, col);
    const dec = model.settings.decimal, count = new Map();
    for (const r of rows) { const v = CBA.displayValue(r, col, dec); count.set(v, (count.get(v) || 0) + 1); }
    values = [...count.entries()].sort((a, b) => (a[0] === "" ? 1 : b[0] === "" ? -1 : collator.compare(a[0], b[0])));
  }
  function fill() {
    const res = model.result;
    if (!res) return;
    if (!col || !res.cols.includes(col)) col = Object.keys(model.colFilters).find((c) => res.cols.includes(c)) || res.cols[0];
    colSel.innerHTML = res.cols.map((c) => `<option value="${esc(c)}"${c === col ? " selected" : ""}>${esc(c)}${model.colFilters[c] ? "  (filtrada)" : ""}</option>`).join("");
    collect();
    draw();
  }
  function draw() {
    const kept = model.colFilters[col] ? new Set(model.colFilters[col]) : null;
    const q = fold(query.trim());
    const shown = values.filter(([v]) => !q || fold(v || BLANK).includes(q));
    list.innerHTML = shown.length
      ? shown.slice(0, LIMIT).map(([v, n]) => `<li><label><input type="checkbox" data-value="${esc(v)}"${!kept || kept.has(v) ? " checked" : ""}>` +
        `<span class="v" title="${esc(v || BLANK)}">${esc(v || BLANK)}</span><span class="n">${fmtInt(n)}</span></label></li>`).join("") +
        (shown.length > LIMIT ? `<li class="note">e mais ${fmtInt(shown.length - LIMIT)}: refine a busca.</li>` : "")
      : `<li class="note">${values.length ? "Nenhum valor com esse texto." : "A coluna não tem valores nas linhas da tabela."}</li>`;
    const on = kept ? values.filter(([v]) => kept.has(v)).length : values.length;
    $("filter-count").textContent = `${fmtInt(on)} de ${fmtInt(values.length)} marcados`;
    $("filter-all").textContent = q ? "Marcar os que aparecem" : "Marcar todos";
    $("filter-none").textContent = q ? "Desmarcar os que aparecem" : "Desmarcar todos";
    $("filter-clear").disabled = !kept;
  }
  // Grava o que fica marcado; todos marcados = sem filtro nessa coluna.
  const save = (kept) => model.setColFilter(col, kept.size === values.length && values.every(([v]) => kept.has(v)) ? null : [...kept]);
  const current = () => new Set(model.colFilters[col] || values.map(([v]) => v));
  const visible = () => [...list.querySelectorAll("input[data-value]")].map((x) => x.dataset.value);

  btn.addEventListener("click", (ev) => { ev.stopPropagation(); show(pop.hidden); });
  pop.addEventListener("click", (ev) => ev.stopPropagation());
  document.addEventListener("click", () => { if (!pop.hidden) show(false); });
  document.addEventListener("keydown", (ev) => { if (ev.key === "Escape" && !pop.hidden) { show(false); btn.focus(); } });
  colSel.addEventListener("change", () => { col = colSel.value; query = ""; search.value = ""; collect(); draw(); });
  let typing;
  search.addEventListener("input", () => { clearTimeout(typing); typing = setTimeout(() => { query = search.value; draw(); }, 100); });
  list.addEventListener("change", (ev) => {
    const box = ev.target.closest("[data-value]");
    if (!box) return;
    const kept = current();
    if (box.checked) kept.add(box.dataset.value); else kept.delete(box.dataset.value);
    save(kept);
  });
  $("filter-all").addEventListener("click", () => { const kept = current(); for (const v of visible()) kept.add(v); save(kept); });
  $("filter-none").addEventListener("click", () => { const kept = current(); for (const v of visible()) kept.delete(v); save(kept); });
  $("filter-clear").addEventListener("click", () => model.setColFilter(col, null));
  $("filter-ok").addEventListener("click", () => { show(false); btn.focus(); });

  model.observe(["colFilters", "result", "selection", "show", "planilha"], () => {
    const res = model.result;
    const active = res ? Object.entries(model.colFilters).filter(([c]) => res.cols.includes(c)) : [];
    btn.classList.toggle("on", active.length > 0);
    btn.querySelector("span").textContent = active.length ? `Filtrar (${active.length})` : "Filtrar";
    $("filter-chips").innerHTML = active.map(([c, vals]) => {
      const label = vals.length === 1 ? `${c}: ${vals[0] || BLANK}` : `${c}: ${fmtInt(vals.length)} valores`;
      return `<span class="chip"><button class="open" type="button" data-chip="${esc(c)}" title="Mudar o filtro de ${esc(c)}">${esc(label)}</button>` +
        `<button class="x" type="button" data-unchip="${esc(c)}" aria-label="Tirar o filtro de ${esc(c)}">×</button></span>`;
    }).join("");
    if (!pop.hidden) { collect(); draw(); }
  });
  $("filter-chips").addEventListener("click", (ev) => {
    const x = ev.target.closest("[data-unchip]");
    if (x) { model.setColFilter(x.dataset.unchip, null); return; }
    const o = ev.target.closest("[data-chip]");
    if (o) { ev.stopPropagation(); col = o.dataset.chip; query = ""; search.value = ""; show(true); }
  });
}

// Os gráficos do Power BI numa grade, cada um desenhado no tamanho que tem na tela (o texto fica legível, como no
// Power BI); clicar num abre o painel Visualizações do lado, para escolher a coluna e o tipo de gráfico.
// opts.table() é a tabela a desenhar (ou null); opts.badge(id), o que o título mostra à direita (o que muda ao gravar).
function Board(model, grid, pane, opts) {
  let VIS = new Map(), builtKind = null;
  const board = grid.closest(".board");
  let active = null;
  const cards = new Map();
  const ro = new ResizeObserver((entries) => {
    for (const e of entries) {
      const id = e.target.parentElement.dataset.visual, key = `${Math.round(e.contentRect.width)}x${Math.round(e.contentRect.height)}`;
      if (e.target.dataset.size !== key) { e.target.dataset.size = key; draw(id); }
    }
  });
  // Os gráficos da aba aberta: os da List1 no SAP, os da tabela Consolidado (o .pbix novo) nas listas BoQ.
  function build() {
    const list = CBA_DASH.visualsOf(model.kind);
    builtKind = model.kind;
    VIS = new Map(list.map((v) => [v.id, v]));
    active = null;
    pane.hidden = true;
    ro.disconnect();
    cards.clear();
    grid.innerHTML = list.map((v) =>
      `<div class="pbi-card${v.rows ? " tall" : ""}" role="button" tabindex="0" data-visual="${v.id}" aria-pressed="false"` +
      ` style="--span:${v.span};--rows:${v.rows || 1};--ratio:${v.w} / ${v.h - CBA_DASH.TITLE_H}">` +
      `<div class="pbi-title"><span class="t">${esc(v.title)}</span></div><div class="pbi-box"></div></div>`).join("");
    for (const card of grid.children) {
      const c = { card, box: card.querySelector(".pbi-box"), title: card.querySelector(".pbi-title") };
      cards.set(card.dataset.visual, c);
      ro.observe(c.box);
    }
  }
  build();
  const picks = () => model.visualPicks();

  // A tabela do gráfico, com as colunas da aba nos Ajustes (marcadas e adicionadas) para o painel Visualizações.
  const tableNow = () => {
    const t = opts.table();
    if (t && model.result && model.result.kind === model.kind) t.fieldCols = model.result.cols;
    return t;
  };
  function draw(id) {
    const c = cards.get(id), vis = VIS.get(id), table = tableNow();
    const w = c.box.clientWidth, h = c.box.clientHeight;
    if (!table) { c.box.innerHTML = ""; c.box.dataset.size = ""; return; }
    if (!w || !h) return; // escondido: desenha quando aparecer
    // Abaixo do tamanho do .pbix o gráfico encolhe até 80 % do texto; menor que isso, o desenho se ajeita ao espaço.
    const scale = Math.max(0.8, Math.min(1, w / vis.w));
    const out = CBA_DASH.visual(table, vis, picks()[id], w / scale, h / scale);
    c.box.innerHTML = out.svg;
    const badge = opts.badge(id);
    c.title.innerHTML = `<span class="t" title="${esc(out.title)}">${esc(out.title)}</span>${badge ? `<span class="delta">${esc(badge)}</span>` : ""}`;
    c.card.classList.toggle("changed", !!badge);
    c.card.setAttribute("aria-label", `${out.title}${badge ? `, muda ao gravar: ${badge}` : ""}. Clique para escolher a coluna e o tipo de gráfico.`);
  }
  const drawAll = () => { if (builtKind !== model.kind) build(); for (const id of cards.keys()) draw(id); renderPane(); };

  function select(id) {
    active = active === id ? null : id;
    for (const [k, c] of cards) { c.card.classList.toggle("active", k === active); c.card.setAttribute("aria-pressed", String(k === active)); }
    renderPane();
    if (active) pane.querySelector("button, input")?.focus({ preventScroll: true });
  }
  grid.addEventListener("click", (ev) => { const c = ev.target.closest("[data-visual]"); if (c) select(c.dataset.visual); });
  grid.addEventListener("keydown", (ev) => {
    const c = ev.target.closest("[data-visual]");
    if (c && (ev.key === "Enter" || ev.key === " ")) { ev.preventDefault(); select(c.dataset.visual); }
  });

  function renderPane() {
    pane.hidden = !active;
    if (!active) return;
    const table = tableNow();
    const vis = VIS.get(active), pick = picks()[active], e = CBA_DASH.effective(vis, pick, table);
    const typeName = (CBA_DASH.TYPES.find((t) => t[0] === e.type) || [, "Barra"])[1];
    let h = `<div class="viz-head"><div><h2>Visualizações</h2><p>${esc(e.title)} · ${esc(typeName)}</p></div>` +
      `<button class="btn icon small" type="button" data-pane="close" aria-label="Fechar o painel Visualizações" title="Fechar (Esc)"><svg class="sym" viewBox="0 0 14 14" aria-hidden="true"><path d="M2 2l10 10M12 2 2 12" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" fill="none"/></svg></button></div>`;
    if (vis.measure) {
      // Total Length: a coluna somada (qualquer uma da planilha da aba) e se divide por 1000 (mm -> metros).
      const L = CBA_DASH.lengthOf(table, pick), cols = table ? table.cols : [];
      const boq = model.kind === "boq";
      h += `<div class="viz-section"><label class="viz-select"><span class="h">Coluna somada no Total Length</span><select data-len-col>` +
        (boq ? "" : `<option value=""${L.formula ? " selected" : ""}>AT_MCP2_MOD_LEN_M × CC_VBAP_KWMENG ÷ 1000 (padrão)</option>`) +
        (boq && !L.col ? `<option value="" selected>Escolha uma coluna</option>` : "") +
        cols.map((c) => `<option value="${esc(c)}"${c === L.col ? " selected" : ""}>${esc(c)}</option>`).join("") + `</select></label>` +
        `<label class="viz-check"><input type="checkbox" data-len-div${L.col && L.div ? " checked" : ""}${L.col ? "" : " disabled"}>Dividir a soma por 1000 (mm → metros)</label>` +
        `<p>${L.formula ? "Linha por linha, AT_MCP2_MOD_LEN_M × CC_VBAP_KWMENG ÷ 1000, somado." : L.col ? `A soma da coluna ${esc(L.col)}${L.div ? " ÷ 1000" : ""}, em todas as linhas do gráfico.` : "Escolha a coluna que o gráfico soma."}</p></div>`;
      if (pick && (pick.col || typeof pick.div1000 === "boolean")) h += `<div class="viz-section"><button class="btn" type="button" data-pane="reset">Voltar ao padrão</button></div>`;
      pane.innerHTML = h;
      return;
    }
    h += `<div class="viz-section"><span class="h">Tipo de gráfico</span><div class="viz-types">` +
      CBA_DASH.TYPES.map(([id, label]) => `<button type="button" data-type="${id}" aria-pressed="${id === e.type}">${label}</button>`).join("") + `</div></div>`;
    const base = CBA_DASH.effective(vis, null, table).col;
    h += `<fieldset class="viz-section viz-fields"><legend class="h">Eixo: a coluna que o gráfico mostra</legend>` +
      CBA_DASH.fieldsOf(table).map(([code, label]) => `<label class="${code === e.col ? "on" : ""}"><input type="radio" name="col-${pane.id}" data-col="${esc(code)}"${code === e.col ? " checked" : ""}>` +
        `<span class="n">${esc(label)}${code === base ? " ·  padrão" : ""}${table && !table.cols.includes(code) ? '<span class="viz-miss"> · ainda não está na planilha</span>' : ""}</span>` +
        `${label !== code ? `<code title="${esc(code)}">${esc(code)}</code>` : ""}</label>`).join("") + `</fieldset>`;
    h += `<div class="viz-section"><span class="h">Filtro do visual</span>` + (e.own
      ? `<p>${esc(CBA_DASH.filterText(vis))}</p>`
      : `<label class="viz-check"><input type="checkbox" data-blank${e.blank ? " checked" : ""}>Mostrar (Em branco)</label>`) + `</div>`;
    const qc = CBA_DASH.qtyColOf(table);
    const want = model.kind === "boq" ? "Qty of Modules" : "Order Quantity";
    h += `<div class="viz-section"><span class="h">Valores</span><span class="viz-value">${qc ? `Soma de ${esc(qc)}` : "Quantidade de linhas"}</span>` +
      (qc !== want ? `<p class="viz-warn">A planilha não tem a coluna ${want}${qc ? `: o gráfico soma ${esc(qc)}` : ": cada linha conta 1"}. Para somar ${want}, deixe ela marcada em Ajustes > Colunas e grave.</p>` : "") + `</div>`;
    if (e.changed) h += `<div class="viz-section"><button class="btn" type="button" data-pane="reset">Voltar ao gráfico do Power BI</button></div>`;
    pane.innerHTML = h;
  }
  pane.addEventListener("click", (ev) => {
    const t = ev.target.closest("[data-type]");
    if (t && active) return model.pickVisual(active, { type: t.dataset.type });
    const b = ev.target.closest("[data-pane]");
    if (b && b.dataset.pane === "close" && active) { const id = active; select(id); cards.get(id).card.focus(); }
    else if (b && b.dataset.pane === "reset" && active) model.pickVisual(active, null);
  });
  pane.addEventListener("change", (ev) => {
    if (!active) return;
    if (ev.target.dataset.col) model.pickVisual(active, { col: ev.target.dataset.col });
    else if (ev.target.hasAttribute("data-blank")) model.pickVisual(active, { blank: ev.target.checked });
    else if (ev.target.hasAttribute("data-len-col")) model.pickVisual(active, { col: ev.target.value || null, div1000: null });
    else if (ev.target.hasAttribute("data-len-div")) model.pickVisual(active, { div1000: ev.target.checked });
  });

  return {
    drawAll,
    busy(text) { board.classList.toggle("busy", !!text); board.dataset.busy = text || ""; },
    light(id) { for (const [k, c] of cards) c.card.classList.toggle("lit", k === id); },
    show(id) { const c = cards.get(id); if (c) { c.card.scrollIntoView({ block: "nearest", behavior: "smooth" }); if (active !== id) select(id); } },
    // Esc fecha primeiro o painel Visualizações; devolve se havia algo para fechar.
    closePane() { if (!active) return false; const id = active; select(id); cards.get(id).card.focus(); return true; },
    reset() { if (active) select(active); }
  };
}

const num = (n) => Number(n).toLocaleString("pt-BR", { maximumFractionDigits: 3 }); // sem arredondar, até 3 casas
const signed = (d, measure) => (d > 0 ? "+" : d < 0 ? "−" : "") + num(Math.abs(d), measure);
const ARROW = '<svg class="arrow" viewBox="0 0 14 10" aria-hidden="true"><path d="M1 5h11M8 1l4 4-4 4" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>';
const boards = {};

// Conferir sem gravar: os gráficos com a planilha de hoje ou com a de depois de gravar, os totais de antes e depois e,
// embaixo, o que muda em cada gráfico. Passar o mouse num item destaca o gráfico; clicar leva até ele.
function ConferenciaView(model) {
  const view = $("conferencia"), side = $("dash-changes");
  let deltas = new Map();
  // Só as linhas da aba aberta: numa planilha com as duas juntas, os gráficos do SAP e os das listas não se misturam.
  let mine = null;
  const tables = (c) => {
    if (!mine || mine.c !== c) {
      const files = model.chartFiles(); // só os Excel lidos (marcados) nesta aba
      mine = { c, before: CBA_DASH.ofFiles(CBA_DASH.ofKind(c.before, model.kind), files), after: CBA_DASH.ofFiles(CBA_DASH.ofKind(c.after, model.kind), files) };
    }
    return mine;
  };
  const board = boards.conf = Board(model, $("dash-page"), $("dash-pane"), {
    table: () => { const c = model.conference; return c && !c.loading ? tables(c)[c.view === "after" ? "after" : "before"] : null; },
    badge: (id) => deltas.get(id) || ""
  });
  let lastFocus = null;
  model.observe(["conference", "settings"], () => {
    const c = model.conference;
    if (c && view.hidden) { lastFocus = document.activeElement; view.querySelector(".page-scroll").scrollTop = 0; }
    view.hidden = !c;
    if (!c) { board.reset(); if (lastFocus && document.contains(lastFocus)) lastFocus.focus(); lastFocus = null; return; }
    for (const b of document.querySelectorAll("#dash-view [data-view]")) {
      b.setAttribute("aria-checked", String(b.dataset.view === c.view));
      b.disabled = !!c.loading;
    }
    $("dash-gravar").disabled = !!c.loading || !c.rows;
    $("dash-panel-title").textContent = c.view === "after" ? "Painel do Power BI depois de gravar" : "Painel do Power BI hoje";
    board.busy(c.loading ? "Conferindo: fazendo o Gravar numa cópia na memória…" : "");
    if (c.loading) {
      $("dash-sub").textContent = "Nada é gravado: o Gravar é feito numa cópia na memória.";
      $("dash-totals").innerHTML = "";
      side.innerHTML = "";
      deltas = new Map();
      board.drawAll();
      return;
    }
    const r = c.result;
    const what = [r.added && `<b>${plural(r.added, "item novo", "itens novos")}</b>`, r.completed && `<b>${fmtInt(r.completed)} a completar</b>`,
      r.updated && `<b>${fmtInt(r.updated)} a atualizar</b>`].filter(Boolean).join(", ");
    $("dash-sub").innerHTML = `Nada foi gravado. Gravar faria: ${what || "nada (a planilha já está em dia)"}${c.after.sheet ? ` na aba ${esc(c.after.sheet)}` : ""}. A planilha e a cópia .bak não foram tocadas.`;
    const t = tables(c);
    const changes = CBA_DASH.compare(t.before, t.after, model.visualPicks()).filter((g) => g.changes.length);
    deltas = new Map(changes.map((g) => [g.id, signed(g.after - g.before, g.measure)]));
    const tb = CBA_DASH.totals(t.before, model.visualPicks()), ta = CBA_DASH.totals(t.after, model.visualPicks());
    const card = (label, b, a, measure, hot) => {
      const d = a - b;
      return `<div class="card total${hot && d ? " hot" : ""}"><div class="label">${label}</div><div class="values"><span class="was">${num(b, measure)}</span>${ARROW}` +
        `<span class="now">${num(a, measure)}</span><span class="delta${d < 0 ? " down" : d ? "" : " same"}">${d ? signed(d, measure) : "igual"}</span></div></div>`;
    };
    $("dash-totals").innerHTML = card(model.kind === "boq" ? "Linhas das listas BoQ na planilha" : "Linhas do SAP na planilha", tb.rows, ta.rows, null, true) + card(model.kind === "boq" ? "Qty of Modules (todas as linhas)" : "Order Quantity (todas as linhas)", tb.qty, ta.qty) +
      card("Total Length (m)", tb.length, ta.length, "lenght") + card("Itens completados", 0, r.completed || 0) +
      card(model.kind === "boq" ? "Itens atualizados (revisão nova da lista)" : "Itens atualizados", 0, r.updated || 0);
    board.drawAll();
    let h = `<h2>O que muda</h2>`;
    if (!changes.length) h += `<p>Nenhum gráfico muda: o painel depois de gravar é igual ao de hoje.</p>`;
    for (const g of changes) {
      const items = g.changes.slice(0, 8).map((x) => {
        const cat = g.measure === "lenght" ? "Total" : x.cat == null ? "(Em branco)" : String(x.cat);
        const d = x.after - x.before;
        return `<li><span class="cat" title="${esc(cat)}">${esc(cat)}</span><span class="num">${num(x.before, g.measure)} → ${num(x.after, g.measure)}</span><span class="d${d < 0 ? " down" : ""}">${signed(d, g.measure)}</span></li>`;
      }).join("");
      const more = g.changes.length > 8 ? `<li class="more">e mais ${fmtInt(g.changes.length - 8)}</li>` : "";
      h += `<div class="card change" data-lit="${g.id}" title="Mostrar o gráfico"><strong>${esc(g.title)}</strong><ul>${items}${more}</ul></div>`;
    }
    if (changes.length) h += `<p>Os outros gráficos ficam iguais depois de gravar.</p>`;
    side.innerHTML = h;
  });
  $("dash-view").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-view]");
    if (b && model.conference && !model.conference.loading) model.conference = { ...model.conference, view: b.dataset.view };
  });
  model.pdfs.conferir = async () => {
    const c = model.conference;
    if (!c || c.loading) return null;
    const t = tables(c);
    const changes = CBA_DASH.compare(t.before, t.after, model.visualPicks()).filter((g) => g.changes.length);
    const kpis = [...$("dash-totals").querySelectorAll(".total")].map((el) => [el.querySelector(".label").textContent,
      el.querySelector(".now").textContent, `antes: ${el.querySelector(".was").textContent} · ${el.querySelector(".delta").textContent}`]);
    const body = [];
    for (const g of changes) for (const x of g.changes) {
      const cat = g.measure === "lenght" ? "Total" : x.cat == null ? "(Em branco)" : String(x.cat);
      body.push([g.title, cat, num(x.before), num(x.after), signed(x.after - x.before)]);
    }
    return {
      name: `Conferir_sem_gravar_${today()}.pdf`,
      bytes: await CBA_PDF.board({ title: `Conferir sem gravar · ${c.view === "after" ? "depois de gravar" : "planilha hoje"}`,
        sub: $("dash-sub").textContent, kpis, grid: $("dash-page"),
        extra: { title: "O que muda ao gravar", head: ["Gráfico", "Categoria", "Hoje", "Depois de gravar", "Diferença"], body } })
    };
  };
  side.addEventListener("mouseover", (ev) => { const g = ev.target.closest("[data-lit]"); board.light(g ? g.dataset.lit : null); });
  side.addEventListener("mouseleave", () => board.light(null));
  side.addEventListener("click", (ev) => { const g = ev.target.closest("[data-lit]"); if (g) board.show(g.dataset.lit); });
}

// Painel: os gráficos do Power BI com a planilha de hoje, sem gravar nada, com filtros de período, arquivo e SOrg.
function PainelView(model) {
  const view = $("painel");
  let table = null, filtered = null, options = null;
  const board = boards.painel = Board(model, $("painel-page"), $("painel-pane"), { table: () => filtered, badge: () => "" });
  const opt = (v, label, sel) => `<option value="${esc(v)}"${v === sel ? " selected" : ""}>${esc(label)}</option>`;
  let lastFocus = null;
  model.observe(["painel", "settings", "planilha", "result"], () => {
    let p = model.painel;
    // Com os arquivos lidos, a tabela acompanha a leitura (um arquivo novo, um ajuste).
    if (p && p.source === "lidos" && model.result && p.table !== model.resultTable()) { model.painel = { ...p, table: model.resultTable() }; return; }
    if (p && view.hidden) { lastFocus = document.activeElement; view.querySelector(".page-scroll").scrollTop = 0; }
    for (const b of document.querySelectorAll("#f-source [data-source]")) b.setAttribute("aria-checked", String(!!p && b.dataset.source === (p.source || "lidos")));
    view.hidden = !p;
    if (!p) { board.reset(); filtered = null; if (lastFocus && document.contains(lastFocus)) lastFocus.focus(); lastFocus = null; return; }
    board.busy(p.loading ? "Lendo a planilha…" : "");
    const f = p.filters || {};
    if (p.error) {
      table = filtered = null;
      $("painel-sub").textContent = p.error;
      $("painel-kpis").innerHTML = "";
      $("painel-note").textContent = "";
      board.drawAll();
      return;
    }
    if (!p.table) return;
    // Os arquivos: os escolhidos em Ver no gráfico ou, sem escolha, os Excel lidos (marcados) nesta aba.
    const scope = f.files || model.chartFiles();
    const scopeKey = scope ? scope.join("\n") : null;
    if (!table || p.table !== table.src || table.scope !== scopeKey) {
      // Os arquivos lidos já são só desta aba; a planilha pode ter as duas juntas (até a 1.14).
      const mine = p.table.fromResult ? CBA_DASH.ofKind(p.table, model.kind, true) : CBA_DASH.ofKind(p.table, model.kind);
      table = CBA_DASH.ofFiles(mine, scope);
      table.src = p.table;
      table.scope = scopeKey;
      const inSheet = new Set(CBA_DASH.valuesOf(mine, "Arquivo Origem").map((x) => String(x).toLowerCase()));
      table.missing = f.files ? f.files.filter((x) => !inSheet.has(String(x).toLowerCase())) : [];
      options = { months: CBA_DASH.valuesOf(table, "Created On"), files: CBA_DASH.valuesOf(table, "Arquivo Origem"), sorgs: CBA_DASH.valuesOf(table, "SOrg.") };
    }
    $("f-month").innerHTML = opt("", options.months.length > 1 ? `Todos (${CBA_DASH.monthLabel(options.months[0])} – ${CBA_DASH.monthLabel(options.months[options.months.length - 1])})` : "Todos", f.month || "") +
      options.months.map((m) => opt(m, CBA_DASH.monthLabel(m), f.month)).join("");
    $("f-file").innerHTML = (f.files
      ? opt("", `Os escolhidos em Ver no gráfico (${plural(options.files.length, "arquivo", "arquivos")})`, f.file || "")
      : opt("", `Todos (${plural(options.files.length, "arquivo", "arquivos")})`, f.file || "")) +
      options.files.map((x) => opt(x, x, f.file)).join("") +
      (f.files ? opt("*all", "Todos os arquivos da aba", "") : "");
    $("f-sorg").innerHTML = opt("", "Todas", f.sorg || "") + options.sorgs.map((x) => opt(x, x, f.sorg)).join("");
    $("f-clear").hidden = !(f.month || f.file || f.sorg || f.files);
    filtered = CBA_DASH.filterTable(table, f);
    const pl = model.planilha;
    const range = CBA_DASH.dateRange(filtered);
    const lidos = p.source === "lidos" || p.table.fromResult;
    $("painel-sub").textContent = [lidos ? `Os arquivos lidos agora (${plural(CBA_DASH.valuesOf(table, "Arquivo Origem").length, "arquivo", "arquivos")}, gravados ou não)`
      : `${table.sheet ? `Aba ${table.sheet} de ` : ""}${pl ? baseName(pl.path) : "a planilha"}`,
      plural(filtered.rows.length, "linha", "linhas") + (filtered.rows.length !== table.rows.length ? ` de ${fmtInt(table.rows.length)}` : ""),
      f.files ? `${plural(f.files.length, "arquivo escolhido", "arquivos escolhidos")} em Ver no gráfico` +
        (table.missing.length ? ` (${table.missing.length === 1 ? "1 ainda não está" : `${table.missing.length} ainda não estão`} na planilha: grave para ver)` : "")
      : model.chartFiles() ? `${plural(model.chartFiles().length, "arquivo marcado", "arquivos marcados")} na aba ${model.kind === "boq" ? "Listas BoQ" : "Arquivos do SAP"}` : "",
      range ? `Created On de ${range[0]} a ${range[1]}` : "", "clique num gráfico para escolher a coluna"].filter(Boolean).join(" · ");
    const k = CBA_DASH.kpis(filtered, model.visualPicks());
    const kpi = (label, v, hot, m) => `<div class="card total${hot ? " hot" : ""}"><div class="label">${label}</div><div class="values"><span class="now">${num(v, m)}</span></div></div>`;
    $("painel-kpis").innerHTML = kpi(model.kind === "boq" ? "Módulos (17 materiais AT)" : "Módulos (18 materiais AT)", k.modules, true) + kpi("Voltage RD 24 V", k.voltage) +
      kpi("Sensores (P+F e SICK)", k.sensors) + kpi("Total Length (m)", k.length, false, "lenght");
    $("painel-note").textContent = `Números ${lidos ? "dos arquivos lidos agora" : `da ${table.sheet ? `aba ${table.sheet}` : "planilha"}`}, com as cores e os filtros de cada gráfico do relatório${model.kind === "boq" ? " (KPI_GHG - 2026, tabela Consolidado)" : ""}. Uma coluna escolhida no painel Visualizações com muitos valores mostra os ${15} maiores e "Outros".`;
    board.drawAll();
  });
  model.pdfs.painel = async () => {
    if (!filtered) return null;
    const f = (model.painel && model.painel.filters) || {};
    const fl = [f.month && `Período ${CBA_DASH.monthLabel(f.month)}`, f.file ? `Arquivo ${f.file}` : f.files && `Arquivos ${f.files.join(", ")}`,
      f.sorg && `SOrg. ${f.sorg}`].filter(Boolean).join(" · ");
    const kpis = [...$("painel-kpis").querySelectorAll(".total")].map((el) => [el.querySelector(".label").textContent, el.querySelector(".now").textContent]);
    return {
      name: `Painel_${model.kind === "boq" ? "BoQ" : "SAP"}_${today()}.pdf`,
      bytes: await CBA_PDF.board({ title: "DASHBOARD - TECHNICAL FIGURES MCP 2026", sub: $("painel-sub").textContent.replace(" · clique num gráfico para escolher a coluna", "") + (fl ? " · Filtros: " + fl : ""),
        kpis, grid: $("painel-page") })
    };
  };
  $("painel-filters").addEventListener("change", (ev) => {
    const key = { "f-month": "month", "f-file": "file", "f-sorg": "sorg" }[ev.target.id];
    if (key === "file" && ev.target.value === "*all") model.setPainelFilters({ file: "", files: null }); // volta para todos os da aba
    else if (key) model.setPainelFilters({ [key]: ev.target.value });
  });
  $("painel-filters").addEventListener("submit", (ev) => ev.preventDefault());
  $("f-clear").addEventListener("click", () => model.setPainelFilters(null));
  $("f-source").addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-source]");
    if (b && model.painel && b.dataset.source !== (model.painel.source || "lidos")) model.openPainel(model.painel.filters, b.dataset.source);
  });
}

// A faixa da versão nova: aparece quando o programa já baixou e conferiu a atualização.
function UpdateBar(model) {
  const el = $("update-bar");
  model.observe(["update"], () => {
    const u = model.update;
    el.hidden = !u || !u.ready;
    if (el.hidden) return;
    el.innerHTML = u.restarting
      ? `<span><span class="spinner"></span> Reiniciando na versão ${esc(u.latest)}…</span>`
      : `<span><b>A versão ${esc(u.latest)} do app foi baixada.</b> Reinicie para usar; se não reiniciar, ela entra sozinha na próxima vez que o app abrir.</span>
         <button class="btn small prominent" type="button" data-action="apply-update">Reiniciar agora</button>`;
  });
}

// Como um .alert do SwiftUI: pergunta antes de uma ação que muda a planilha.
function ConfirmAlert(model) {
  const back = $("confirm");
  model.observe(["confirm"], () => {
    const c = model.confirm;
    back.hidden = !c;
    if (!c) return;
    $("confirm-title").textContent = c.title;
    $("confirm-text").textContent = c.text;
    $("confirm-yes").textContent = c.yes;
    $("confirm-no").textContent = c.no || "Cancelar";
    $("confirm-yes").focus();
  });
  back.addEventListener("click", (ev) => { if (ev.target === back) model.confirm = null; });
}

function Toast(model) {
  const el = $("toast");
  let timer;
  model.observe(["toast"], () => {
    clearTimeout(timer);
    const t = model.toast;
    el.hidden = !t;
    if (!t) return;
    const sym = t.kind === "error" ? icon("error", "tint-red") : t.kind === "saved" || t.kind === "ok" ? icon("ok", "tint-green") : icon("info", "tint-blue");
    const acts = t.kind === "saved"
      ? `<span class="acts"><button class="btn small prominent" type="button" data-action="open-saved">Abrir no Excel</button><button class="btn small" type="button" data-action="reveal-saved">Mostrar na pasta</button></span>`
      : "";
    el.innerHTML = `${sym}<span>${esc(t.text)}</span>${acts}`;
    timer = setTimeout(() => { model.toast = null; }, t.kind === "error" ? 14000 : 9000);
  });
}

// ---------- montagem ----------

function mount(model) {
  KindTabs(model);
  FolderCard(model);
  FileList(model);
  Toolbar(model);
  MoreMenu();
  Screens(model);
  Stats(model);
  Issues(model);
  const lazy = new LazyTable(model);
  ContextMenu(model, lazy);
  FilteredDelete(model);
  ChartPick(model, lazy);
  SettingsSheet(model);
  PlanilhaCard(model);
  TableBar(model);
  ConfirmAlert(model);
  ConferenciaView(model);
  PainelView(model);
  AddColumnView(model);
  SheetsView(model);
  UpdateBar(model);
  Toast(model);

  const actions = {
    choose: () => model.chooseFolder(),
    sample: () => model.showSample(),
    refresh: () => model.refresh(),
    export: () => model.exportFile("xlsx"),
    gravar: () => model.gravar(),
    "choose-planilha": () => model.choosePlanilha(),
    "ask-regravar": () => model.askRegravar(),
    "ask-organizar": () => model.askOrganizar(),
    "confirm-yes": () => { const c = model.confirm; model.confirm = null; if (c) c.run(); },
    "confirm-no": () => { const c = model.confirm; model.confirm = null; if (c && c.runNo) c.runNo(); },
    conferir: () => model.conferir(),
    "apply-update": () => model.applyUpdate(),
    "close-conferencia": () => { model.conference = null; },
    painel: () => model.openPainel(),
    "painel-refresh": () => model.openPainel(),
    "close-painel": () => { model.painel = null; },
    "conferencia-gravar": () => { model.conference = null; model.gravar(); },
    csv: () => model.exportFile("csv"),
    pdf: () => model.exportPdf("table"),
    "painel-pdf": () => model.exportPdf("painel"),
    "conferir-pdf": () => model.exportPdf("conferir"),
    copy: () => model.copyTable(),
    settings: () => { model.settingsOpen = true; },
    "add-column": () => model.openAddCol(),
    abas: () => model.openAbas(),
    "close-abas": () => { model.abas = null; },
    "close-addcol": () => { model.addCol = null; },
    "close-settings": () => { model.settingsOpen = false; },
    "reset-settings": () => model.resetSettings(),
    "open-saved": () => model.openSaved("open"),
    "reveal-saved": () => model.openSaved("reveal")
  };
  document.addEventListener("click", (ev) => {
    const el = ev.target.closest("[data-action]");
    if (el && !el.disabled && actions[el.dataset.action]) actions[el.dataset.action]();
  });

  document.addEventListener("keydown", (ev) => {
    const k = ev.key.toLowerCase();
    if (ev.key === "F5" || (ev.ctrlKey && k === "r")) { ev.preventDefault(); if (!model.busy && model.mode !== "none") model.refresh(); }
    else if (ev.ctrlKey && k === "f") { ev.preventDefault(); $("search").focus(); $("search").select(); }
    else if (ev.ctrlKey && k === "e") { ev.preventDefault(); if (model.result && model.result.rows.length) model.exportFile("xlsx"); }
    else if (ev.ctrlKey && k === "s") { ev.preventDefault(); if (!$("primary").disabled && $("primary").dataset.action === "gravar") model.gravar(); }
    else if (ev.key === "Escape" && model.confirm) model.confirm = null;
    else if (ev.key === "Escape" && model.addCol) model.addCol = null;
    else if (ev.key === "Escape" && model.abas) model.abas = null;
    else if (ev.key === "Escape" && model.conference) { if (!boards.conf.closePane()) model.conference = null; }
    else if (ev.key === "Escape" && model.painel) { if (!boards.painel.closePane()) model.painel = null; }
    else if (ev.ctrlKey && k === ",") { ev.preventDefault(); model.settingsOpen = true; }
    else if (ev.key === "Escape" && model.settingsOpen) model.settingsOpen = false;
    else if (ev.ctrlKey && (k === "p" || k === "u")) ev.preventDefault();
  });
  $("path-form").addEventListener("submit", (ev) => {
    ev.preventDefault();
    const path = $("path-input").value.trim().replace(/^"(.*)"$/, "$1"); // o "Copiar como caminho" do Explorer vem com aspas
    if (path) model.openFolder(path);
  });
  // Arquivos soltos na janela não podem trocar a tela.
  window.addEventListener("dragover", (ev) => ev.preventDefault());
  window.addEventListener("drop", (ev) => ev.preventDefault());
}

const token = document.querySelector('meta[name="token"]').content;
const native = new NativeBridge(token);
const model = new AppModel(native);
mount(model);
model.start();
native.ping();
setInterval(() => native.ping(), 10000);
window.cbaModel = model; // para os testes
})();
