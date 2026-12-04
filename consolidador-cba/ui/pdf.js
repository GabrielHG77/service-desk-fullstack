// Exportar PDF: a tabela (como ela está na tela: arquivos marcados, filtros, busca e ordem) e os gráficos do Painel e do
// Conferir sem gravar (como aparecem na tela, cada gráfico no mesmo lugar). Feito com a jsPDF e a jspdf-autotable
// (MIT, ver LICENSE-jspdf.txt e LICENSE-jspdf-autotable.txt), que vão dentro do programa.
(function (root) {
"use strict";

const YELLOW = [255, 221, 0];
const INK = [23, 23, 23];
const GRAY = [91, 88, 82];
const LIGHT = [247, 246, 242];
const LINE = [227, 225, 218];
// A fonte padrão do PDF (Helvetica) escreve o português (WinAnsi); setas e outros símbolos viram o equivalente.
const safe = (s) => String(s ?? "").replace(/→/g, "->").replace(/[‐-―]/g, "-").replace(/[“”]/g, '"').replace(/[‘’]/g, "'").replace(/…/g, "...");

function doc(format) {
  const { jsPDF } = root.jspdf;
  return new jsPDF({ orientation: "landscape", unit: "pt", format, compress: true });
}

// Cabeçalho de cada página: a faixa preta com o nome do app, o título e a linha de baixo; e o rodapé com a página.
function header(pdf, title, sub) {
  const w = pdf.internal.pageSize.getWidth();
  pdf.setFillColor(...INK);
  pdf.rect(0, 0, w, 34, "F");
  pdf.setFillColor(...YELLOW);
  pdf.roundedRect(24, 9, 16, 16, 3, 3, "F");
  pdf.setDrawColor(...INK);
  pdf.setLineWidth(1.6);
  pdf.line(28, 14, 36, 14); pdf.line(28, 17.5, 36, 17.5); pdf.line(28, 21, 33, 21);
  pdf.setTextColor(255, 255, 255);
  pdf.setFont("helvetica", "bold");
  pdf.setFontSize(11);
  pdf.text("Consolidador CBA", 48, 21.5);
  pdf.setFont("helvetica", "normal");
  pdf.setFontSize(8);
  pdf.text(safe(new Date().toLocaleString("pt-BR")), w - 24, 21.5, { align: "right" });
  pdf.setTextColor(...INK);
  pdf.setFont("helvetica", "bold");
  pdf.setFontSize(15);
  pdf.text(safe(title), 24, 58);
  pdf.setFont("helvetica", "normal");
  pdf.setFontSize(8.5);
  pdf.setTextColor(...GRAY);
  const lines = pdf.splitTextToSize(safe(sub), w - 48);
  pdf.text(lines, 24, 72);
  return 72 + lines.length * 10 + 6;
}
function footers(pdf) {
  const n = pdf.getNumberOfPages();
  for (let i = 1; i <= n; i++) {
    pdf.setPage(i);
    const w = pdf.internal.pageSize.getWidth(), h = pdf.internal.pageSize.getHeight();
    pdf.setFont("helvetica", "normal");
    pdf.setFontSize(7.5);
    pdf.setTextColor(...GRAY);
    pdf.text(`Página ${i} de ${n}`, w - 24, h - 14, { align: "right" });
  }
}

// A tabela: paisagem (A3 quando tem muitas colunas); colunas que não cabem continuam na página seguinte, repetindo
// Sales Doc. e Item, como numa impressão do Excel.
function table({ title, sub, cols, rows, numeric }) {
  const pdf = doc(cols.length > 14 ? "a3" : "a4");
  const top = header(pdf, title, sub);
  const repeat = ["Sales Doc.", "Item"].map((c) => cols.indexOf(c)).filter((i) => i >= 0);
  const columnStyles = {};
  cols.forEach((c, i) => {
    if (numeric[i]) columnStyles[i] = { halign: "right" };
    if (c === "Arquivo Origem") columnStyles[i] = { ...(columnStyles[i] || {}), cellWidth: 150 };
  });
  pdf.autoTable({
    head: [cols.map(safe)],
    body: rows.map((r) => r.map(safe)),
    startY: top,
    margin: { left: 24, right: 24, top: 44, bottom: 30 },
    theme: "grid",
    horizontalPageBreak: true,
    horizontalPageBreakRepeat: repeat.length ? repeat : null,
    styles: { font: "helvetica", fontSize: 7, cellPadding: 3, textColor: INK, lineColor: LINE, lineWidth: 0.4, overflow: "linebreak", minCellWidth: 34 },
    headStyles: { fillColor: YELLOW, textColor: INK, fontStyle: "bold", fontSize: 7 },
    alternateRowStyles: { fillColor: LIGHT },
    columnStyles,
    didDrawPage: (data) => { if (data.pageNumber > 1) header(pdf, title, sub); }
  });
  footers(pdf);
  return new Uint8Array(pdf.output("arraybuffer"));
}

// Um gráfico (o SVG da tela) como imagem, no dobro do tamanho para ficar nítido no PDF.
function svgImage(svg, w, h) {
  return new Promise((resolve, reject) => {
    const copy = svg.cloneNode(true);
    copy.setAttribute("width", w);
    copy.setAttribute("height", h);
    copy.setAttribute("xmlns", "http://www.w3.org/2000/svg");
    const src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(new XMLSerializer().serializeToString(copy));
    const img = new Image();
    img.onload = () => {
      const c = document.createElement("canvas");
      c.width = Math.max(1, Math.round(w * 2));
      c.height = Math.max(1, Math.round(h * 2));
      const g = c.getContext("2d");
      g.fillStyle = "#ffffff";
      g.fillRect(0, 0, c.width, c.height);
      g.drawImage(img, 0, 0, c.width, c.height);
      resolve(c.toDataURL("image/png"));
    };
    img.onerror = () => reject(new Error("Não foi possível desenhar um dos gráficos no PDF."));
    img.src = src;
  });
}

// Os gráficos: cada um no mesmo lugar e tamanho relativo da tela, com a faixa preta do título, numa página A4
// deitada; em cima, os números (kpis: [[rótulo, valor]]). extra: uma tabela depois dos gráficos ({ title, head, body }).
async function board({ title, sub, kpis, grid, extra }) {
  const pdf = doc("a4");
  const W = pdf.internal.pageSize.getWidth(), H = pdf.internal.pageSize.getHeight();
  let y = header(pdf, title, sub);
  if (kpis && kpis.length) {
    const gap = 8, kw = (W - 48 - gap * (kpis.length - 1)) / kpis.length;
    const tallK = kpis.some((k) => k[2]);
    kpis.forEach(([label, value, note], i) => {
      const x = 24 + i * (kw + gap);
      pdf.setFillColor(255, 255, 255);
      pdf.setDrawColor(...LINE);
      pdf.setLineWidth(0.6);
      const kh = tallK ? 50 : 40;
      pdf.roundedRect(x, y, kw, kh, 4, 4, "FD");
      if (i === 0) { pdf.setFillColor(...YELLOW); pdf.rect(x + 0.5, y + kh - 3, kw - 1, 3, "F"); }
      pdf.setFont("helvetica", "normal");
      pdf.setFontSize(7.5);
      pdf.setTextColor(...GRAY);
      pdf.text(pdf.splitTextToSize(safe(label), kw - 16)[0], x + 8, y + 13);
      pdf.setFont("helvetica", "bold");
      let size = 13;
      pdf.setFontSize(size);
      while (size > 8 && pdf.getTextWidth(safe(value)) > kw - 16) pdf.setFontSize(--size);
      pdf.setTextColor(...INK);
      pdf.text(safe(value), x + 8, y + 31);
      if (note) {
        pdf.setFont("helvetica", "normal");
        pdf.setFontSize(7);
        pdf.setTextColor(...GRAY);
        pdf.text(pdf.splitTextToSize(safe(note), kw - 16)[0], x + 8, y + 42);
      }
    });
    y += kpis.some((k) => k[2]) ? 60 : 50;
  }
  const g = grid.getBoundingClientRect();
  const cards = [...grid.querySelectorAll(".pbi-card")].map((card) => ({ card, r: card.getBoundingClientRect() }));
  const tall = Math.max(...cards.map((c) => c.r.bottom - g.top), 1);
  const s = Math.min((W - 48) / g.width, (H - y - 28) / tall);
  const x0 = 24 + ((W - 48) - g.width * s) / 2;
  for (const { card, r } of cards) {
    const x = x0 + (r.left - g.left) * s, top = y + (r.top - g.top) * s, w = r.width * s;
    const titleEl = card.querySelector(".pbi-title"), box = card.querySelector(".pbi-box"), svg = box && box.querySelector("svg");
    const th = titleEl.getBoundingClientRect().height * s;
    pdf.setFillColor(0, 0, 0);
    pdf.rect(x, top, w, th, "F");
    pdf.setTextColor(255, 255, 255);
    pdf.setFont("helvetica", "bold");
    pdf.setFontSize(Math.max(6, Math.min(10, th * 0.62)));
    const t = titleEl.querySelector(".t"), d = titleEl.querySelector(".delta");
    const label = safe(t ? t.textContent : "") + (d ? `  (${safe(d.textContent)})` : "");
    pdf.text(pdf.splitTextToSize(label, w - 8)[0], x + w / 2, top + th * 0.68, { align: "center" });
    const b = box.getBoundingClientRect();
    const bx = x0 + (b.left - g.left) * s, by = y + (b.top - g.top) * s, bw = b.width * s, bh = b.height * s;
    pdf.setDrawColor(...(card.classList.contains("changed") ? INK : LINE));
    pdf.setLineWidth(card.classList.contains("changed") ? 1 : 0.5);
    pdf.rect(x, top, w, th + bh, "S");
    if (svg && b.width && b.height) pdf.addImage(await svgImage(svg, b.width, b.height), "PNG", bx, by, bw, bh);
  }
  if (extra && extra.body.length) {
    pdf.addPage();
    const t2 = header(pdf, extra.title, sub);
    pdf.autoTable({
      head: [extra.head.map(safe)], body: extra.body.map((r) => r.map(safe)), startY: t2,
      margin: { left: 24, right: 24, top: 44, bottom: 30 }, theme: "grid",
      styles: { font: "helvetica", fontSize: 8, cellPadding: 3, textColor: INK, lineColor: LINE, lineWidth: 0.4 },
      headStyles: { fillColor: YELLOW, textColor: INK, fontStyle: "bold" }, alternateRowStyles: { fillColor: LIGHT },
      columnStyles: { 2: { halign: "right" }, 3: { halign: "right" }, 4: { halign: "right" } },
      didDrawPage: (data) => { if (data.pageNumber > 1) header(pdf, extra.title, sub); }
    });
  }
  footers(pdf);
  return new Uint8Array(pdf.output("arraybuffer"));
}

root.CBA_PDF = { table, board };
})(window);
