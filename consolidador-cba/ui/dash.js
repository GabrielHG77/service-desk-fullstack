// O painel do Power BI "KPI GHG - 2026" (DASHBOARD - TECHNICAL FIGURES MCP 2026), refeito para o Conferir sem gravar.
// Tirado do próprio .pbix: a página de 1280 × 720, cada visual na mesma posição e ordem, com o mesmo campo, filtro,
// cor e rótulo; e os tipos que a consulta do Power BI dá a cada coluna da tabela List1 (o passo "Tipo Alterado").
// Os filtros e as segmentações que apontam para tabelas que não existem mais no modelo (CBA, Sales Orders) não
// filtram nada no Power BI e ficam de fora; as segmentações ficam escondidas atrás dos gráficos, então não entram.
// Sem tela: aggregate e compare rodam no Node (testes); render desenha em SVG.
(function (root) {
"use strict";

const PAGE = { width: 1280, height: 720 };
const YELLOW = "#FFDD00";
// theme(id, pct) do Power BI: 0 branco, 1 preto, 2 em diante as cores do tema CY26SU05; pct > 0 clareia, < 0 escurece.
const THEME = ["#FFFFFF", "#000000", "#118DFF", "#12239E", "#E66C37", "#6B007B", "#E044A7", "#744EC2", "#D9B300", "#D64550"];
const DATA_COLORS = ["#118DFF", "#12239E", "#E66C37", "#6B007B", "#E044A7", "#744EC2", "#D9B300", "#D64550", "#197278", "#1AAB40"];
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

// Os visuais, na ordem da página (z é a ordem de cima: o maior fica por cima onde dois se sobrepõem).
const VISUALS = [
  { id: "data", type: "text", x: 0, y: 0, w: 122, h: 44, z: 7000, text: "today", style: "font: 700 14pt 'Segoe UI', sans-serif" },
  { id: "titulo", type: "text", x: 193, y: 0, w: 993, h: 67, z: 18000, text: "DASHBOARD - TECHNICAL FIGURES MCP 2026", style: "font: 700 32pt Arial, sans-serif" },
  { id: "bf", type: "pie", title: "BF", col: "AT_MCP2_BTF_LEN_M", x: 0, y: 90, w: 300, h: 178, z: 11000, pct: 0, exclude: [NULL],
    colors: [[N(420), YELLOW], [N(620), theme(1)], [N(1020), theme(1, .2)], [N(540), theme(1, .4)], [N(720), theme(1, .6)], [N(840), theme(0, -.5)], [N(1220), theme(0, -.1)]] },
  { id: "pitch", type: "donut", title: "Pitch", col: "AT_MCP2_PIT_M", x: 266, y: 90, w: 315, h: 178, z: 9000, pct: 1, exclude: [S("120"), NULL],
    colors: [[S("90"), YELLOW], [S("60"), theme(1)]] },
  { id: "cards", type: "pie", title: "Control Cards", col: "AT_MCP2_CTR_CRD_TYP", x: 567, y: 90, w: 297, h: 178, z: 8000, pct: 1, include: [S("DC"), S("MC2"), S("NA")],
    colors: [[S("MC2"), YELLOW], [S("NA"), theme(1)], [S("DC"), theme(0, -.5)]] },
  { id: "gear-moto", type: "pie", title: "Power Gear Moto", col: "AT_MCP2_MOT_POW_M", x: 807, y: 91, w: 293, h: 177, z: 17000, pct: 1, include: [S("1,1"), S("2,2")],
    colors: [[S("1,1"), YELLOW], [S("2,2"), theme(1)]] },
  { id: "drum-moto", type: "pie", title: "Power Drum Moto", col: "AT_MCP2_PIT_M", x: 1093, y: 91, w: 186, h: 177, z: 16000, pct: 1, include: [NULL],
    colors: [[NULL, theme(0)]], labels: false },
  { id: "curve", type: "donut", title: "Curve Angle", col: "AT_MCP2_FKT_ANG", x: 0, y: 268, w: 408, h: 183, z: 12000, pct: 1, exclude: [NULL],
    colors: [[N(30), YELLOW], [N(60), theme(1)], [N(90), theme(1, .2)], [N(15), theme(1, .4)], [N(45), theme(0, -.1)]] },
  { id: "gear-ratio", type: "donut", title: "Gear Ratio RD", col: "AT_MCP2_GEA_01_RAT", x: 358, y: 268, w: 417, h: 183, z: 10000, pct: 1, exclude: [NULL],
    colors: [[N(18), YELLOW], [N(13), theme(1)], [N(21), theme(1, .2)], [N(49), theme(1, .4)], [N(78), theme(0, -.5)], [N(42), theme(1, .6)], [N(30), theme(0, -.1)]] },
  { id: "power-rd", type: "donut", title: "Power RD", col: "AT_MCP2_RD_POW_M", x: 760, y: 268, w: 265, h: 183, z: 15000, pct: 1, include: [N(35), N(50)],
    colors: [[N(35), YELLOW], [N(50), theme(1)]] },
  { id: "voltage", type: "pie", title: "Voltage RD", col: "AT_MCP2_RD_VOT", x: 1025, y: 268, w: 255, h: 183, z: 10500, pct: 0, include: [N(24)],
    colors: [[N(24), YELLOW]] },
  { id: "materiais", type: "column", title: "Module Quantity", col: "CC_VBAP_MATNR", x: 0, y: 451, w: 743, h: 269, z: 3000, include: MATERIALS.map(S) },
  { id: "interface", type: "treemap", title: "Interface", col: "AT_MCP2_RD_INT_TYP", x: 736, y: 451, w: 257, h: 137, z: 6000, include: [S("AI"), S("BI"), S("NA")],
    colors: [[S("AI"), YELLOW], [S("NA"), theme(1)], [S("BI"), theme(1, .6)]] },
  { id: "sensor", type: "funnel", title: "Sensor Type", col: "AT_MCP2_SEN_SPLR_01", x: 991, y: 451, w: 289, h: 131, z: 5000, include: [S("SICK"), S("P+F")] },
  { id: "correia", type: "column", title: "Module Quantity", col: "AT_MCP2_BLT_TYP", x: 734, y: 588, w: 258, h: 132, z: 14000, include: [S("SMOOTH"), S("LONGITUDINAL GROOVE")] },
  { id: "length", type: "bar", title: "Total Length (meters)", measure: "lenght", x: 991, y: 588, w: 288, h: 132, z: 4000 }
];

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
function modelValue(col, v) {
  if (v == null || v === "") return null;
  if (INT_COLS.has(col)) return toInt(v);
  return typeof v === "number" ? ptText(v) : String(v);
}

const keyOf = (v) => (v == null ? "∅" : typeof v === "number" ? "n:" + v : "s:" + v);
const litKey = (l) => (l.null ? "∅" : "n" in l ? "n:" + l.n : "s:" + l.s);
const catText = (v) => (v == null ? "(Em branco)" : String(v));

// Soma de Order Quantity por categoria do visual, com os filtros dele, da maior para a menor (como no .pbix).
// O visual de Length soma a coluna calculada do Power BI: AT_MCP2_MOD_LEN_M × CC_VBAP_KWMENG ÷ 1000.
function aggregate(table, vis) {
  const at = new Map(table.cols.map((c, i) => [c, i]));
  const get = (r, c) => (at.has(c) ? r[at.get(c)] : null);
  if (vis.measure === "lenght") {
    let sum = null;
    for (const r of table.rows) {
      const len = ptNum(modelValue("AT_MCP2_MOD_LEN_M", get(r, "AT_MCP2_MOD_LEN_M")));
      const q = modelValue("CC_VBAP_KWMENG", get(r, "CC_VBAP_KWMENG"));
      if (len == null || q == null) continue;
      sum = (sum || 0) + (len * q) / 1000;
    }
    return sum == null ? [] : [{ key: "total", cat: null, value: sum }];
  }
  const inc = vis.include && new Set(vis.include.map(litKey));
  const exc = vis.exclude && new Set(vis.exclude.map(litKey));
  const sums = new Map();
  for (const r of table.rows) {
    const cat = modelValue(vis.col, get(r, vis.col));
    const k = keyOf(cat);
    if ((inc && !inc.has(k)) || (exc && exc.has(k))) continue;
    const q = modelValue("Order Quantity", get(r, "Order Quantity"));
    if (q == null) continue; // Sum ignora o vazio, e uma categoria só com vazios não aparece
    const prev = sums.get(k);
    if (prev) prev.value += q; else sums.set(k, { key: k, cat, value: q });
  }
  return [...sums.values()].filter((d) => d.value !== 0).sort((a, b) => b.value - a.value || String(a.cat).localeCompare(String(b.cat)));
}

// Linhas, soma de Order Quantity e o Length do painel, da tabela inteira.
function totals(table) {
  const qi = table.cols.indexOf("Order Quantity");
  let qty = 0;
  for (const r of table.rows) qty += (qi >= 0 && modelValue("Order Quantity", r[qi])) || 0;
  const len = aggregate(table, VISUALS.find((v) => v.measure === "lenght"));
  return { rows: table.rows.length, qty, length: len.length ? len[0].value : 0 };
}

function colorFor(vis, d, i) {
  for (const [lit, color] of vis.colors || []) if (litKey(lit) === d.key) return color;
  return vis.colors ? DATA_COLORS[i % DATA_COLORS.length] : YELLOW;
}

// O que muda em cada visual de antes para depois: categorias com outro valor, as que aparecem e as que somem.
function compare(before, after) {
  const out = [];
  for (const vis of VISUALS) {
    if (vis.type === "text") continue;
    const b = new Map(aggregate(before, vis).map((d) => [d.key, d]));
    const a = new Map(aggregate(after, vis).map((d) => [d.key, d]));
    const keys = [...new Set([...a.keys(), ...b.keys()])];
    const changes = [];
    for (const k of keys) {
      const x = b.get(k), y = a.get(k);
      const vb = x ? x.value : 0, va = y ? y.value : 0;
      if (Math.abs(va - vb) > 1e-9) changes.push({ cat: (y || x).cat, before: vb, after: va });
    }
    changes.sort((p, q) => Math.abs(q.after - q.before) - Math.abs(p.after - p.before));
    const total = (m) => [...m.values()].reduce((s, d) => s + d.value, 0);
    out.push({ id: vis.id, title: vis.title, measure: vis.measure, before: total(b), after: total(a), changes });
  }
  return out;
}

// ---------- desenho ----------

const fmtInt = (n) => Math.round(n).toLocaleString("pt-BR");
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

function frame(vis, inner) {
  const title = vis.title ? `<div class="pbi-title">${escX(vis.title)}</div>` : "";
  return `<div class="pbi-visual pbi-${vis.type}" data-visual="${vis.id}" style="left:${vis.x}px;top:${vis.y}px;width:${vis.w}px;height:${vis.h}px;z-index:${vis.z / 100}">${title}${inner}</div>`;
}

// Pizza e rosca: começam às 12 horas, no sentido do relógio, com o rótulo de fora "categoria valor (percentual)".
function pie(vis, data, w, h) {
  const total = data.reduce((s, d) => s + d.value, 0);
  if (!total) return "";
  const labels = vis.labels !== false;
  const texts = data.map((d) => `${catText(d.cat)} ${fmtInt(d.value)} (${fmtPct(d.value / total, vis.pct)})`);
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
  r = Math.max(22, r);
  const inner = vis.type === "donut" ? r * 0.5 : 0;
  let a0 = 0;
  let paths = "";
  const marks = [];
  data.forEach((d, i) => {
    const sweep = (d.value / total) * Math.PI * 2;
    const a1 = a0 + sweep;
    const color = colorFor(vis, d, i);
    const tip = escX(texts[i]);
    if (sweep >= Math.PI * 2 - 1e-9) {
      paths += `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${color}" stroke="#fff" stroke-width="1"><title>${tip}</title></circle>`;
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
      paths += `<path d="${dpath}" fill="${color}" stroke="#fff" stroke-width="1"><title>${tip}</title></path>`;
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

function columns(vis, data, w, h) {
  if (!data.length) return "";
  const cats = data.map((d) => catText(d.cat));
  // Nome que não cabe embaixo da coluna: quebra em linhas nos espaços; se ainda não couber, fica inclinado.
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
  for (const v of t) s += `<line x1="${left}" x2="${w - 4}" y1="${y(v)}" y2="${y(v)}" stroke="#e6e6e6"/><text x="${left - 5}" y="${y(v) + 3.5}" text-anchor="end" fill="#605E5C" style="${LABEL}">${axisText(v, top)}</text>`;
  const bw = Math.min(slot * 0.72, slot - 2);
  data.forEach((d, i) => {
    const x = left + slot * i + (slot - bw) / 2;
    const cat = cats[i];
    s += `<rect x="${x.toFixed(1)}" y="${y(d.value).toFixed(1)}" width="${bw.toFixed(1)}" height="${(y(0) - y(d.value)).toFixed(1)}" fill="${YELLOW}"><title>${escX(cat)}: ${fmtInt(d.value)}</title></rect>`;
    s += `<text x="${(x + bw / 2).toFixed(1)}" y="${(y(d.value) - 3).toFixed(1)}" text-anchor="middle" fill="${BLACK}" style="${LABEL}">${fmtInt(d.value)}</text>`;
    const cx = x + bw / 2, cy = y(0) + 12;
    s += rotate
      ? `<text transform="translate(${cx.toFixed(1)},${(cy - 4).toFixed(1)}) rotate(-45)" text-anchor="end" fill="#605E5C" style="${LABEL}">${escX(clip(cat, 10.67, bottom * 1.35))}</text>`
      : wrapped[i].map((line, k) => `<text x="${cx.toFixed(1)}" y="${(cy + 12 * k).toFixed(1)}" text-anchor="middle" fill="#605E5C" style="${LABEL}">${escX(clip(line, 10.67, slot))}</text>`).join("");
  });
  return s;
}

// Uma barra só: o total de Length, com o eixo de valores embaixo.
function bar(vis, data, w, h) {
  const v = data.length ? data[0].value : 0;
  const t = ticks(v * 1.12, w);
  const top = t[t.length - 1] || 1;
  const left = 8, right = w - 14, y0 = 10, y1 = h - 22;
  const x = (val) => left + (right - left) * (val / top);
  let s = "";
  for (const tv of t) s += `<line x1="${x(tv)}" x2="${x(tv)}" y1="${y0}" y2="${y1}" stroke="#e6e6e6"/><text x="${x(tv)}" y="${y1 + 14}" text-anchor="middle" fill="#605E5C" style="${LABEL}">${fmtInt(tv)}</text>`;
  if (!data.length) return s;
  const bh = (y1 - y0) * 0.62, by = y0 + (y1 - y0 - bh) / 2;
  s += `<rect x="${left}" y="${by}" width="${Math.max(0, x(v) - left).toFixed(1)}" height="${bh}" fill="${YELLOW}"><title>Length: ${fmtInt(v)}</title></rect>`;
  s += `<text x="${(x(v) + 4).toFixed(1)}" y="${(by + bh / 2 + 3.5).toFixed(1)}" fill="${BLACK}" style="${LABEL}">${fmtInt(v)}</text>`;
  return s;
}

// Treemap "squarified": retângulos o mais perto possível de quadrados, o maior no canto de cima à esquerda.
function treemap(vis, data, w, h) {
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
    const fill = colorFor(vis, r.d, r.i);
    const ink = ["#000000", "#333333", "#666666"].includes(fill.toUpperCase()) ? "#FFFFFF" : BLACK;
    s += `<rect x="${r.x.toFixed(1)}" y="${r.y.toFixed(1)}" width="${r.w.toFixed(1)}" height="${r.h.toFixed(1)}" fill="${fill}" stroke="#fff" stroke-width="1"><title>${escX(catText(r.d.cat))}: ${fmtInt(r.d.value)}</title></rect>`;
    if (r.w > 16 && r.h > 14) s += `<text x="${(r.x + 4).toFixed(1)}" y="${(r.y + 13).toFixed(1)}" fill="${ink}" style="${LABEL}">${escX(clip(catText(r.d.cat), 10.67, r.w - 6))}</text>`;
    if (r.w > 16 && r.h > 28) s += `<text x="${(r.x + 4).toFixed(1)}" y="${(r.y + 26).toFixed(1)}" fill="${ink}" style="${LABEL}">${escX(clip(fmtInt(r.d.value), 10.67, r.w - 6))}</text>`;
  }
  return s;
}

// Funil: uma barra por categoria, centrada e proporcional à maior, com o nome à esquerda e o valor no meio.
function funnel(vis, data, w, h) {
  if (!data.length) return "";
  const max = data[0].value;
  const left = Math.min(w * 0.4, Math.max(...data.map((d) => textWidth(catText(d.cat), 13.33))) + 10);
  const pw = w - left - 6;
  const rowH = Math.min(36, (h - 6) / data.length);
  let s = "";
  data.forEach((d, i) => {
    const bw = Math.max(2, (pw * d.value) / max);
    const x = left + (pw - bw) / 2, y = 3 + rowH * i, bh = rowH * 0.8;
    s += `<text x="${left - 6}" y="${(y + bh / 2 + 4.5).toFixed(1)}" text-anchor="end" fill="#605E5C" style="font-family:'Segoe UI',sans-serif;font-size:13.33px">${escX(clip(catText(d.cat), 13.33, left - 8))}</text>`;
    s += `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" fill="${YELLOW}"><title>${escX(catText(d.cat))}: ${fmtInt(d.value)}</title></rect>`;
    s += `<text x="${(left + pw / 2).toFixed(1)}" y="${(y + bh / 2 + 3.5).toFixed(1)}" text-anchor="middle" fill="${BLACK}" style="${LABEL}">${fmtInt(d.value)}</text>`;
  });
  return s;
}

const DRAW = { pie, donut: pie, column: columns, bar, treemap, funnel };

// A página inteira, como HTML (1280 × 720; quem mostra escala para caber).
function render(table, opt = {}) {
  let html = "";
  for (const vis of VISUALS) {
    if (vis.type === "text") {
      const text = vis.text === "today" ? (opt.date || new Date().toLocaleDateString("pt-BR")) : vis.text;
      html += `<div class="pbi-visual pbi-text" data-visual="${vis.id}" style="left:${vis.x}px;top:${vis.y}px;width:${vis.w}px;height:${vis.h}px;z-index:${vis.z / 100};${vis.style}">${escX(text)}</div>`;
      continue;
    }
    const w = vis.w, h = vis.h - TITLE_H;
    const body = DRAW[vis.type](vis, aggregate(table, vis), w, h);
    html += frame(vis, `<svg class="pbi-plot" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" role="img" aria-label="${escX(vis.title)}">${body}</svg>`);
  }
  return html;
}

const api = { PAGE, VISUALS, theme, modelValue, aggregate, compare, totals, render, fmtInt };
root.CBA_DASH = api;
if (typeof module === "object" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
