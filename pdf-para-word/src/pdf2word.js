// PDF -> Word (.docx) fiel ao layout, 100% no navegador.
// Motor: PDF.js extrai texto/posições/fontes/cores/imagens; a reconstrução
// (colunas, linhas, parágrafos, títulos, tabelas, listas, cabeçalho/rodapé)
// gera um DOCX editável com a biblioteca `docx`.

const $ = (id) => document.getElementById(id);
const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
const median = (arr) => { if (!arr.length) return 0; const s = [...arr].sort((x, y) => x - y); const m = Math.floor(s.length / 2); return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; };
const yieldFrame = () => new Promise((r) => setTimeout(r, 0));
const PT2TWIP = 20; // 1pt = 20 twips (dxa)
const twips = (pt) => Math.round(pt * PT2TWIP);

const state = {
  file: null, libsReady: false, busy: false,
  pdfjs: null, docx: null, libsPromise: null,
  lastBlob: null, lastStats: null,
};
window.__pdf2word = state; // gancho de teste/debug

function el(id) { return $(id); }
function setConvertEnabled() {
  const btn = el('convertBtn');
  if (!state.file) { btn.disabled = true; btn.textContent = 'Selecione um PDF para começar'; return; }
  if (state.busy) { btn.disabled = true; btn.textContent = 'Convertendo…'; return; }
  if (!state.libsReady) { btn.disabled = true; btn.textContent = 'Carregando ferramentas…'; return; }
  btn.disabled = false;
  btn.textContent = 'Converter para Word ⬇';
}
function showError(msg) {
  const b = el('errorBoxEl');
  b.style.display = 'block';
  b.textContent = msg;
}
function hideError() { el('errorBoxEl').style.display = 'none'; }
function logLine(s) {
  const l = el('logEl');
  l.textContent += (l.textContent ? '\n' : '') + s;
  l.scrollTop = l.scrollHeight;
}
function setProgress(pct, text) {
  el('progressCtn').style.display = 'block';
  el('progressBarEl').style.width = clamp(Math.round(pct), 0, 100) + '%';
  if (text) el('progressTextEl').textContent = text;
}

/* ---------------- carregamento das bibliotecas ---------------- */
async function loadLibs() {
  if (state.libsPromise) return state.libsPromise;
  state.libsPromise = (async () => {
    const pdfjs = await import('https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs');
    try {
      const wr = await fetch('https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs');
      const wt = await wr.text();
      pdfjs.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([wt], { type: 'text/javascript' }));
    } catch (e) { /* sem worker dedicado o PDF.js cai para a thread principal */ }
    const docx = await import('https://esm.sh/docx@9.5.1');
    state.pdfjs = pdfjs; state.docx = docx; state.libsReady = true;
    el('libsStatusEl').innerHTML = '✅ Ferramentas prontas — pode converter.';
    setConvertEnabled();
    return { pdfjs, docx };
  })();
  state.libsPromise.catch((e) => {
    state.libsPromise = null;
    el('libsStatusEl').textContent = '⚠️ Não consegui carregar as bibliotecas (verifique sua internet e recarregue a página).';
    console.error('loadLibs', e);
  });
  return state.libsPromise;
}

/* ---------------- utilidades de texto/fonte ---------------- */
function cleanStr(s) {
  return String(s == null ? '' : s)
    .replace(/­/g, '')            // soft hyphen
    .replace(/ /g, ' ')          // nbsp
    .replace(/[\t\r\n]+/g, ' ')
    .replace(/ {2,}/g, ' ');
}
function normKey(s) {
  return cleanStr(s).toLowerCase().replace(/\d+/g, '#').trim();
}
function fontDisplayName(info) {
  if (!info || !info.name) return '';
  let n = String(info.name).replace(/^[A-Z]{6}\+/, ''); // remove prefixo de subset
  return n;
}
function fontFamilyOf(info) {
  const raw = fontDisplayName(info);
  const low = raw.toLowerCase();
  if (/times/.test(low)) return 'Times New Roman';
  if (/georgia/.test(low)) return 'Georgia';
  if (/garamond/.test(low)) return 'Garamond';
  if (/cambria/.test(low)) return 'Cambria';
  if (/courier|consolas|mono/.test(low)) return 'Courier New';
  if (/calibri/.test(low)) return 'Calibri';
  if (/helvetica|arial/.test(low)) return 'Arial';
  if (/verdana/.test(low)) return 'Verdana';
  if (/tahoma/.test(low)) return 'Tahoma';
  // nome limpo com cara de família real (ex.: "Poppins", "OpenSans", "Nunito-Bold")
  const cleaned = raw
    .replace(/[-_ ]?(bold|italic|oblique|mt|psmt|regular|medium|light|semibold|black|heavy|roman|ps)(mt)?$/i, '')
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .replace(/[^A-Za-zÀ-ÿ -]/g, '')
    .trim();
  if (cleaned.length >= 3 && cleaned.length <= 28 && /[A-Za-z]/.test(cleaned) && !/^(font|subset|g_d)/i.test(cleaned)) return cleaned;
  return 'Calibri';
}
function isBoldInfo(info) {
  if (!info) return false;
  const n = fontDisplayName(info).toLowerCase();
  return !!info.bold || !!info.black || /bold|black|heavy|semibold|demibold|extra.?bold/.test(n);
}
function isItalicInfo(info) {
  if (!info) return false;
  const n = fontDisplayName(info).toLowerCase();
  return !!info.italic || /italic|oblique/.test(n);
}
function hexCol(r, g, b) {
  const c = (v) => clamp(Math.round(v), 0, 255).toString(16).padStart(2, '0').toUpperCase();
  return c(r) + c(g) + c(b);
}

/* ---------------- PDF de exemplo (para testar) ---------------- */
function escWinAnsi(s) {
  const special = { '•': '\\225', '—': '\\227', '–': '\\226', '“': '\\223', '”': '\\224' };
  let out = '';
  for (const ch of String(s)) {
    if (special[ch]) { out += special[ch]; continue; }
    const code = ch.codePointAt(0);
    if (ch === '\\') out += '\\\\';
    else if (ch === '(') out += '\\(';
    else if (ch === ')') out += '\\)';
    else if (code >= 32 && code <= 126) out += ch;
    else if (code <= 255) out += '\\' + code.toString(8).padStart(3, '0');
    else out += '?';
  }
  return out;
}
function buildSimplePdf(pages) {
  // pages: [{w,h,stream}] — stream já com prefixo de op marcado pelo chamador
  const objs = [];
  const add = (s) => { objs.push(s); return objs.length; };
  const f1 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  const f2 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
  const f3 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /WinAnsiEncoding >>');
  const f4 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Times-Italic /Encoding /WinAnsiEncoding >>');
  const f5 = add('<< /Type /Font /Subtype /Type1 /BaseFont /Times-Bold /Encoding /WinAnsiEncoding >>');
  const pageNums = [];
  for (const pg of pages) {
    const cid = objs.length + 1;
    add(pg.stream);
    add(`<< /Type /Page /Parent 0 /MediaBox [0 0 ${pg.w} ${pg.h}] /Contents ${cid} 0 R /Resources << /Font << /F1 ${f1} 0 R /F2 ${f2} 0 R /F3 ${f3} 0 R /F4 ${f4} 0 R /F5 ${f5} 0 R >> >> >>`);
    pageNums.push(objs.length);
  }
  const pagesId = objs.length + 1;
  pageNums.forEach((pid, i) => {
    const pg = pages[i];
    objs[pid - 1] = `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${pg.w} ${pg.h}] /Contents ${pid - 1} 0 R /Resources << /Font << /F1 ${f1} 0 R /F2 ${f2} 0 R /F3 ${f3} 0 R /F4 ${f4} 0 R /F5 ${f5} 0 R >> >> >>`;
  });
  add(`<< /Type /Pages /Kids [${pageNums.map((n) => n + ' 0 R').join(' ')}] /Count ${pages.length} >>`);
  add(`<< /Type /Catalog /Pages ${pagesId} 0 R >>`);
  let out = '%PDF-1.4\n';
  const offsets = [0];
  objs.forEach((body, i) => {
    offsets.push(out.length);
    let content = body;
    if (body.startsWith('STREAM:')) {
      const s = body.slice(7);
      content = `<< /Length ${s.length} >>\nstream\n${s}\nendstream`;
    }
    out += `${i + 1} 0 obj\n${content}\nendobj\n`;
  });
  const xref = out.length;
  out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objs.length; i++) out += String(offsets[i]).padStart(10, '0') + ' 00000 n \n';
  out += `trailer\n<< /Size ${objs.length + 1} /Root ${objs.length} 0 R >>\nstartxref\n${xref}\n%%EOF`;
  const arr = new Uint8Array(out.length);
  for (let i = 0; i < out.length; i++) arr[i] = out.charCodeAt(i) & 255;
  return arr;
}
function txtOp(font, size, x, y, s, color) {
  const col = color ? `${color} ` : '';
  return `${col}BT /${font} ${size} Tf 1 0 0 1 ${x} ${y} Tm (${escWinAnsi(s)}) Tj ET`;
}
function makeSamplePdf() {
  const W = 595, H = 842;
  const header = txtOp('F1', 8, 72, 800, 'RELATÓRIO ANUAL — DOCUMENTO DE EXEMPLO', '0.45 g');
  const p1 = [
    txtOp('F2', 24, 72, 762, 'Relatório Anual de Exemplo'),
    txtOp('F4', 13, 72, 738, 'Resultados, tabelas e textos em duas colunas'),
    txtOp('F2', 13, 72, 704, 'Visão geral', '0.75 0.15 0.12 rg'),
    txtOp('F3', 11.5, 72, 684, 'Este parágrafo foi escrito em três linhas para demonstrar como o'),
    txtOp('F3', 11.5, 72, 668, 'conversor junta as linhas quebradas do PDF em um único parágrafo'),
    txtOp('F3', 11.5, 72, 652, 'de texto no Word, sem perder nenhuma palavra do conteúdo.'),
    txtOp('F3', 11.5, 72, 626, 'O lucro cresceu '),
    txtOp('F5', 11.5, 158, 626, '12% no trimestre'),
    txtOp('F3', 11.5, 255, 626, ' em relação ao ano anterior.'),
    txtOp('F3', 11.5, 84, 600, '• Vendas aumentaram em todas as regiões do país'),
    txtOp('F3', 11.5, 84, 582, '• Custos operacionais caíram 4% no período'),
    txtOp('F3', 11.5, 84, 564, '• Nova filial será inaugurada no próximo semestre'),
    // tabela
    txtOp('F2', 11, 72, 528, 'Produto'),
    txtOp('F2', 11, 270, 528, 'Quantidade'),
    txtOp('F2', 11, 400, 528, 'Preço'),
    txtOp('F3', 11, 72, 508, 'Cadernos pautados'),
    txtOp('F3', 11, 270, 508, '1.250'),
    txtOp('F3', 11, 400, 508, 'R$ 18,90'),
    txtOp('F3', 11, 72, 490, 'Canetas esferográficas'),
    txtOp('F3', 11, 270, 490, '3.400'),
    txtOp('F3', 11, 400, 490, 'R$ 2,50'),
    txtOp('F3', 11, 72, 472, 'Pastas suspensas'),
    txtOp('F3', 11, 270, 472, '680'),
    txtOp('F3', 11, 400, 472, 'R$ 9,75'),
    txtOp('F3', 11.5, 72, 444, 'A tabela acima deve aparecer como tabela de verdade no Word,'),
    txtOp('F3', 11.5, 72, 428, 'com cada valor na sua própria célula.'),
    txtOp('F1', 8, 290, 36, '1', '0.45 g'),
  ];
  const left = [
    'Na primeira coluna, o texto ocupa apenas', 'o lado esquerdo da página, como aconte-',
    'ce em revistas e artigos acadêmicos. O', 'conversor precisa perceber a coluna e ler',
    'todo o bloco antes de passar para a', 'direita, senão as frases saem misturadas.',
  ];
  const right = [
    'Na segunda coluna, o texto continua de', 'forma independente, com margem própria e',
    'alinhamento normal. O cabeçalho repetido', 'no topo e o número no rodapé serão',
    'recolhidos para o cabeçalho/rodapé do', 'Word, e não ficam no meio do documento.',
  ];
  const p2 = [txtOp('F2', 20, 72, 762, 'Texto em duas colunas')];
  left.forEach((s, i) => p2.push(txtOp('F3', 11, 72, 728 - i * 15, s)));
  right.forEach((s, i) => p2.push(txtOp('F3', 11, 320, 728 - i * 15, s)));
  p2.push(txtOp('F2', 12, 72, 610, 'Conclusão do exemplo'));
  p2.push(txtOp('F3', 11.5, 72, 588, 'Se você chegou até aqui, o PDF de exemplo foi gerado e convertido'));
  p2.push(txtOp('F3', 11.5, 72, 572, 'pelo próprio navegador, sem nenhum arquivo sair da sua máquina.'));
  p2.push(txtOp('F1', 8, 290, 36, '2', '0.45 g'));

  const bytes = buildSimplePdf([
    { w: W, h: H, stream: 'STREAM:' + [header, ...p1].join('\n') },
    { w: W, h: H, stream: 'STREAM:' + [header, ...p2].join('\n') },
  ]);
  return new File([bytes], 'exemplo-relatorio.pdf', { type: 'application/pdf' });
}

/* ---------------- extração do PDF ---------------- */
function resolveFont(page, fontName) {
  return new Promise((resolve) => {
    let done = false;
    const finish = (v) => { if (!done) { done = true; resolve(v); } };
    try {
      const r = page.commonObjs.get(fontName, (f) => finish(f));
      if (r && typeof r === 'object') finish(r);
    } catch (e) { finish(null); }
    setTimeout(() => finish(null), 2500);
  });
}
function extractColors(ops, OPS) {
  if (!ops || !OPS) return [];
  const seq = [];
  let cur = { r: 0, g: 0, b: 0 };
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i]; const a = ops.argsArray[i];
    if (fn === OPS.setFillRGBColor && a) {
      const r = a[0] !== undefined ? a[0] : a['0'], g = a[1] !== undefined ? a[1] : a['1'], b = a[2] !== undefined ? a[2] : a['2'];
      if (r !== undefined) cur = { r, g, b };
    } else if (fn === OPS.setFillGray && a) {
      const g = Array.isArray(a) ? a[0] : a['0'];
      const v = g <= 1 ? g * 255 : g;
      cur = { r: v, g: v, b: v };
    } else if (fn === OPS.setFillCMYKColor && a) {
      const c = a[0], m = a[1], y = a[2], k = a[3];
      cur = { r: 255 * (1 - c) * (1 - k), g: 255 * (1 - m) * (1 - k), b: 255 * (1 - y) * (1 - k) };
    } else if (fn === OPS.showText || fn === OPS.showSpacedText) {
      seq.push(hexCol(cur.r, cur.g, cur.b));
    }
  }
  return seq;
}
function matApply(m, x, y) { return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]; }
function matMultiply(A, B) { // A ∘ B (aplica B, depois A)
  return [
    A[0] * B[0] + A[2] * B[1], A[1] * B[0] + A[3] * B[1],
    A[0] * B[2] + A[2] * B[3], A[1] * B[2] + A[3] * B[3],
    A[0] * B[4] + A[2] * B[5] + A[4], A[1] * B[4] + A[3] * B[5] + A[5],
  ];
}
async function imageObjToBlob(img) {
  if (!img) return null;
  const w = img.width, h = img.height;
  if (!w || !h || w > 9000 || h > 9000) return null;
  try {
    if (img.data && img.data.length >= 2 && img.data[0] === 0xFF && img.data[1] === 0xD8) {
      return new Blob([img.data], { type: 'image/jpeg' });
    }
    const canvas = document.createElement('canvas');
    canvas.width = w; canvas.height = h;
    const ctx = canvas.getContext('2d');
    if (img.bitmap && typeof ImageBitmap !== 'undefined' && img.bitmap instanceof ImageBitmap) {
      ctx.drawImage(img.bitmap, 0, 0);
    } else if (img.data) {
      const data = img.data;
      const px = w * h;
      const rgba = new Uint8ClampedArray(px * 4);
      const bpp = data.length / px;
      if (Math.abs(bpp - 4) < 0.01) {
        rgba.set(data.length === px * 4 ? data : data.slice(0, px * 4));
      } else if (Math.abs(bpp - 3) < 0.01) {
        for (let i = 0, j = 0; i < px; i++, j += 3) { rgba[i * 4] = data[j]; rgba[i * 4 + 1] = data[j + 1]; rgba[i * 4 + 2] = data[j + 2]; rgba[i * 4 + 3] = 255; }
      } else if (Math.abs(bpp - 1) < 0.01) {
        for (let i = 0; i < px; i++) { const v = data[i]; rgba[i * 4] = v; rgba[i * 4 + 1] = v; rgba[i * 4 + 2] = v; rgba[i * 4 + 3] = 255; }
      } else if (Math.abs(bpp - 2) < 0.01) {
        for (let i = 0, j = 0; i < px; i++, j += 2) { const v = data[j]; rgba[i * 4] = v; rgba[i * 4 + 1] = v; rgba[i * 4 + 2] = v; rgba[i * 4 + 3] = data[j + 1]; }
      } else return null;
      ctx.putImageData(new ImageData(rgba, w, h), 0, 0);
    } else return null;
    return await new Promise((res) => canvas.toBlob(res, 'image/jpeg', 0.88));
  } catch (e) { return null; }
}
function objsGet(page, name) {
  return new Promise((resolve) => {
    let done = false;
    const finish = (v) => { if (!done) { done = true; resolve(v); } };
    try {
      const r = page.objs.get(name, (o) => finish(o));
      if (r && typeof r === 'object') finish(r);
    } catch (e) { finish(null); }
    setTimeout(() => finish(null), 2500);
  });
}
async function extractImages(page, ops, OPS, pageH, pageW) {
  const out = [];
  if (!ops || !OPS) return out;
  let cur = [1, 0, 0, 1, 0, 0];
  const stack = [];
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i]; const a = ops.argsArray[i];
    if (fn === OPS.save) stack.push([...cur]);
    else if (fn === OPS.restore) { if (stack.length) cur = stack.pop(); }
    else if (fn === OPS.transform && Array.isArray(a) && a.length === 6) cur = matMultiply(a, cur);
    else if (fn === OPS.paintImageXObject || fn === OPS.paintJpegXObject || fn === OPS.paintInlineImageXObject) {
      try {
        const corners = [[0, 0], [1, 0], [0, 1], [1, 1]].map(([x, y]) => matApply(cur, x, y));
        const xs = corners.map((c) => c[0]), ys = corners.map((c) => c[1]);
        const x0 = Math.min(...xs), x1 = Math.max(...xs);
        const yTop = pageH - Math.max(...ys), yBot = pageH - Math.min(...ys);
        const wPt = x1 - x0, hPt = yBot - yTop;
        if (wPt < 14 || hPt < 14) continue;                       // decorativo miúdo
        if (wPt * hPt > 0.92 * pageW * pageH) continue;          // fundo/página escaneada
        let blob = null;
        if (fn === OPS.paintInlineImageXObject) blob = await imageObjToBlob(a && a[0]);
        else if (a && typeof a[0] === 'string') { const o = await objsGet(page, a[0]); blob = await imageObjToBlob(o); }
        if (blob) out.push({ x: x0, y: yTop, w: wPt, h: hPt, blob });
      } catch (e) { /* imagem quebrada não derruba a conversão */ }
    }
  }
  out.sort((p, q) => p.y - q.y || p.x - q.x);
  return out;
}
async function renderPageImage(page, pageW, pageH, targetLongEdge) {
  try {
    const scale = clamp(targetLongEdge / Math.max(pageW, pageH), 0.5, 3);
    const vp = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    const blob = await new Promise((res) => canvas.toBlob(res, 'image/jpeg', 0.86));
    return { blob, wPt: pageW, hPt: pageH, pxW: canvas.width, pxH: canvas.height };
  } catch (e) { return null; }
}
async function extractPage(doc, pageNumber, opts, mode) {
  const page = await doc.getPage(pageNumber);
  const vp = page.getViewport({ scale: 1 });
  const pageW = vp.width, pageH = vp.height;
  let ops = null;
  try { ops = await page.getOperatorList(); } catch (e) { ops = null; }
  let tc = null;
  try { tc = await page.getTextContent({ disableCombineTextItems: true, includeMarkedContent: false }); }
  catch (e) { tc = await page.getTextContent(); }

  const fonts = {};
  const fontNames = [...new Set((tc.items || []).map((i) => i.fontName).filter(Boolean))];
  for (const fn of fontNames) fonts[fn] = await resolveFont(page, fn);

  const rawItems = (tc.items || []).filter((i) => typeof i.str === 'string' && i.str.trim().length > 0);
  let colors = [];
  if (ops && state.pdfjs) {
    const seq = extractColors(ops, state.pdfjs.OPS);
    if (seq.length === rawItems.length) colors = seq;
  }
  const items = rawItems.map((it, idx) => {
    const t = it.transform || [1, 0, 0, 1, 0, 0];
    let size = Math.hypot(t[1], t[3]);
    if (size < 0.5) size = Math.hypot(t[0], t[2]);
    if (size < 0.5) size = it.height || 10;
    const info = fonts[it.fontName] || null;
    return {
      str: it.str, x: t[4], baseline: t[5], width: it.width || (it.str.length * size * 0.5),
      size, fontName: it.fontName, info,
      bold: isBoldInfo(info), italic: isItalicInfo(info),
      family: fontFamilyOf(info), color: colors[idx] || null,
    };
  });
  const charCount = items.reduce((n, i) => n + i.str.trim().length, 0);
  let images = [];
  if (mode === 'editable' && opts.images) images = await extractImages(page, ops, state.pdfjs && state.pdfjs.OPS, pageH, pageW);
  let pageImage = null;
  const needImage = mode === 'image' || charCount < 15;
  if (needImage) {
    pageImage = await renderPageImage(page, pageW, pageH, mode === 'image' ? 2000 : 1800);
    if (mode === 'image') images = [];
  }
  return { pageNumber, w: pageW, h: pageH, items, images, charCount, pageImage, page };
}

/* ---------------- geometria: linhas, segmentos, colunas ---------------- */
function buildLines(items) {
  const sorted = [...items].sort((a, b) => (b.baseline - a.baseline) || (a.x - b.x));
  const lines = [];
  for (const it of sorted) {
    const last = lines[lines.length - 1];
    const tol = Math.max(2, it.size * 0.45, last ? last.maxSize * 0.45 : 0);
    if (last && Math.abs(last.baseline - it.baseline) <= tol) {
      last.items.push(it);
      last.maxSize = Math.max(last.maxSize, it.size);
    } else {
      lines.push({ baseline: it.baseline, maxSize: it.size, items: [it] });
    }
  }
  for (const ln of lines) {
    ln.items.sort((a, b) => a.x - b.x);
    ln.baseline = median(ln.items.map((i) => i.baseline));
    ln.x0 = Math.min(...ln.items.map((i) => i.x));
    ln.x1 = Math.max(...ln.items.map((i) => i.x + i.width));
    ln.width = ln.x1 - ln.x0;
    ln.text = cleanStr(ln.items.map((i) => i.str).join('')).trim();
    // segmentos separados por buracos grandes (candidatos a células de tabela)
    ln.segments = [];
    let seg = [ln.items[0]];
    for (let i = 1; i < ln.items.length; i++) {
      const prev = ln.items[i - 1], curI = ln.items[i];
      const gap = curI.x - (prev.x + prev.width);
      if (gap > Math.max(12, prev.size * 1.15)) { ln.segments.push(seg); seg = [curI]; }
      else seg.push(curI);
    }
    ln.segments.push(seg);
    ln.segInfo = ln.segments.map((s) => ({
      x0: Math.min(...s.map((i) => i.x)),
      x1: Math.max(...s.map((i) => i.x + i.width)),
    }));
  }
  return lines;
}
function segText(segItems) {
  return cleanStr(segItems.map((i) => i.str).join('')).trim();
}
function findGutter(lines, regionX0, regionX1) {
  const regionW = regionX1 - regionX0;
  if (regionW < 200 || lines.length < 6) return null;
  // linhas com 3+ segmentos (tabelas, código, figuras) ficam fora da votação
  const eligible = lines.filter((l) => l.segments.length <= 2);
  if (eligible.length < 6) return null;
  const cands = [];
  for (const ln of eligible) {
    for (let i = 0; i + 1 < ln.segments.length; i++) {
      const a = ln.segInfo[i], b = ln.segInfo[i + 1];
      const gap = b.x0 - a.x1;
      if (gap >= 18) {
        const mid = (a.x1 + b.x0) / 2;
        if (mid > regionX0 + regionW * 0.22 && mid < regionX0 + regionW * 0.78) cands.push({ mid, line: ln });
      }
    }
  }
  if (cands.length < 3) return null;
  cands.sort((a, b) => a.mid - b.mid);
  let best = null;
  for (let i = 0; i < cands.length; i++) {
    const cluster = [cands[i]];
    for (let j = i + 1; j < cands.length && cands[j].mid - cands[i].mid <= 26; j++) cluster.push(cands[j]);
    const distinctLines = new Set(cluster.map((c) => c.line)).size;
    if (!best || distinctLines > best.count) best = { count: distinctLines, mids: cluster.map((c) => c.mid) };
  }
  if (!best || best.count < 3) return null;
  const gutter = median(best.mids);
  // coluna de verdade: os trechos da esquerda ocupam boa parte da coluna.
  // (Tabela de 2 colunas tem a 1ª célula curta/variável — não fatiar.)
  const leftWidths = [];
  for (const ln of lines) {
    for (let i = 0; i + 1 < ln.segments.length; i++) {
      const a = ln.segInfo[i], b = ln.segInfo[i + 1];
      const mid = (a.x1 + b.x0) / 2;
      if (b.x0 - a.x1 >= 18 && Math.abs(mid - gutter) <= 26) leftWidths.push(a.x1 - a.x0);
    }
  }
  if (leftWidths.length >= 3 && median(leftWidths) / Math.max(20, gutter - regionX0) < 0.5) return null;
  const leftRatio = leftWidths.length ? median(leftWidths) / Math.max(20, gutter - regionX0) : 0;
  // apoio suficiente? (40% das linhas elegíveis; ou 28% com colunas bem preenchidas)
  const supportOk = best.count >= Math.ceil(eligible.length * 0.4) ||
    (best.count >= Math.ceil(eligible.length * 0.28) && leftRatio >= 0.62);
  if (!supportOk) return null;
  // poucos itens atravessam a "rua"?
  let cross = 0, total = 0;
  for (const ln of lines) for (const it of ln.items) { total++; if (it.x < gutter - 2 && it.x + it.width > gutter + 2) cross++; }
  if (total && cross / total > 0.3) return null;
  return gutter;
}
function splitRegions(items, pageH, depth) {
  if (!items.length) return [];
  const xs0 = Math.min(...items.map((i) => i.x));
  const xs1 = Math.max(...items.map((i) => i.x + i.width));
  if (depth >= 2 || items.length < 10) return [{ items, x0: xs0, x1: xs1 }];
  const lines = buildLines(items);
  const gutter = findGutter(lines, xs0, xs1);
  if (gutter === null) return [{ items, x0: xs0, x1: xs1 }];
  // itens largos que atravessam a rua (título de página inteira, conclusão):
  // viram faixa própria, ordenada pela altura em relação às colunas.
  const spanW = xs1 - xs0;
  const isSpan = (i) => i.x < gutter - 4 && i.x + i.width > gutter + 4 && i.width > spanW * 0.6;
  const span = items.filter(isSpan);
  const rest = items.filter((i) => !isSpan(i));
  const left = rest.filter((i) => i.x + i.width / 2 < gutter);
  const right = rest.filter((i) => i.x + i.width / 2 >= gutter);
  if (left.length < 3 || right.length < 3) return [{ items, x0: xs0, x1: xs1 }];
  // bloco separado por vão grande abaixo do fim das duas colunas (ex.: título
  // de conclusão) pertence ao fim da página, não ao meio das colunas.
  const peelBelow = (side, otherMinBaseline) => {
    const below = side.filter((i) => i.baseline < otherMinBaseline - 2);
    if (!below.length || below.length === side.length) return { keep: side, peeled: [] };
    const keep = side.filter((i) => i.baseline >= otherMinBaseline - 2);
    const gapBelow = Math.min(...keep.map((i) => i.baseline)) - Math.max(...below.map((i) => i.baseline));
    return gapBelow > 26 ? { keep, peeled: below } : { keep: side, peeled: [] };
  };
  const leftMinB = Math.min(...left.map((i) => i.baseline));
  const rightMinB = Math.min(...right.map((i) => i.baseline));
  const lp = peelBelow(left, rightMinB);
  const rp = peelBelow(right, leftMinB);
  const peeledBelow = [...lp.peeled, ...rp.peeled];
  const regions = [...splitRegions(lp.keep, pageH, depth + 1), ...splitRegions(rp.keep, pageH, depth + 1)];
  const spanAfter = [...span, ...peeledBelow];
  if (spanAfter.length) {
    const spanRegion = { items: spanAfter, x0: Math.min(...spanAfter.map((i) => i.x)), x1: Math.max(...spanAfter.map((i) => i.x + i.width)) };
    const colBaselines = rest.map((i) => i.baseline);
    const spanMed = median(span.map((i) => i.baseline));
    if (span.length && spanMed >= Math.max(...colBaselines) - 2) regions.unshift(spanRegion);       // acima das colunas
    else if (span.length && spanMed <= Math.min(...colBaselines) + 2) regions.push(spanRegion);    // abaixo das colunas
    else if (span.length) regions.splice(1, 0, spanRegion);                                          // entre elas
    else regions.push(spanRegion);                                                                   // só itens descolados de baixo
  }
  return regions;
}

/* ---------------- runs (trechos com formatação) ---------------- */
function itemRunsProps(it, line) {
  const maxSize = line ? line.maxSize : it.size;
  let sup = false, sub = false;
  if (line && it.size < maxSize * 0.72) {
    if (it.baseline > line.baseline + 1.5) sup = true;
    else if (it.baseline < line.baseline - 1.5) sub = true;
  }
  return {
    bold: it.bold, italics: it.italic, size: Math.round(it.size * 2) / 2,
    font: it.family, color: it.color, sup, sub,
  };
}
function sameProps(a, b) {
  return a.bold === b.bold && a.italics === b.italics && a.font === b.font &&
    Math.abs(a.size - b.size) < 0.8 && a.color === b.color && a.sup === b.sup && a.sub === b.sub;
}
function runsFromItems(segItems, line) {
  const runs = [];
  const sorted = [...segItems].sort((a, b) => a.x - b.x);
  for (let idx = 0; idx < sorted.length; idx++) {
    const it = sorted[idx];
    let text = cleanStr(it.str).replace(/ /g, ' ');
    if (idx === 0) text = text.replace(/^\s+/, '');
    if (!text) continue;
    const props = itemRunsProps(it, line);
    const prev = runs[runs.length - 1];
    const prevItem = idx > 0 ? sorted[idx - 1] : null;
    const gap = prevItem ? it.x - (prevItem.x + prevItem.width) : 0;
    const needSpace = prev && prevItem && gap > prevItem.size * 0.18 && !/\s$/.test(prev.text) && !/^\s/.test(text);
    if (prev && sameProps(prev._p, props)) {
      prev.text += (needSpace ? ' ' : '') + text;
    } else {
      runs.push({ text: (needSpace ? ' ' : '') + text, _p: props, ...props });
    }
  }
  for (const r of runs) { r.text = r.text.replace(/ {2,}/g, ' '); delete r._p; }
  while (runs.length && !runs[0].text.trim()) runs.shift();
  if (runs.length) runs[0].text = runs[0].text.replace(/^\s+/, '');
  while (runs.length && !runs[runs.length - 1].text.trim()) runs.pop();
  if (runs.length) runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, '');
  return runs.filter((r) => r.text.length);
}
function runsToText(runs) { return runs.map((r) => r.text).join('').trim(); }

/* ---------------- tabelas ---------------- */
function clusterStarts(lines) {
  const starts = [];
  for (const ln of lines) for (const s of ln.segInfo) starts.push(s.x0);
  starts.sort((a, b) => a - b);
  const cols = [];
  for (const s of starts) {
    const last = cols[cols.length - 1];
    if (last && s - last.last <= 9) { last.vals.push(s); last.last = s; }
    else cols.push({ vals: [s], last: s });
  }
  return cols.filter((c) => c.vals.length >= Math.max(2, Math.ceil(lines.length * 0.45))).map((c) => median(c.vals)).sort((a, b) => a - b);
}
function detectTableBlock(lines, startIdx) {
  const block = [];
  let i = startIdx;
  while (i < lines.length && lines[i].segments.length >= 2 && lines[i].text.length > 0) { block.push(lines[i]); i++; }
  if (block.length < 3) return null;
  const cols = clusterStarts(block);
  if (cols.length < 2 || cols.length > 8) return null;
  const assign = (seg) => {
    let bestJ = -1, bestD = Infinity;
    cols.forEach((c, j) => { const d = Math.abs(seg.x0 - c); if (d < bestD) { bestD = d; bestJ = j; } });
    return bestD <= 28 ? bestJ : -1;
  };
  let okRows = 0;
  for (const ln of block) {
    const js = new Set(ln.segInfo.map(assign).filter((j) => j >= 0));
    if (js.size >= 2) okRows++;
  }
  if (okRows < Math.ceil(block.length * 0.7)) return null;
  const rows = block.map((ln) => {
    const cells = cols.map(() => []);
    ln.segments.forEach((seg, si) => {
      const j = assign(ln.segInfo[si]);
      const jj = j >= 0 ? j : 0;
      cells[jj].push(...seg);
    });
    return cells.map((cellItems) => runsFromItems(cellItems, ln));
  });
  // corta colunas totalmente vazias no fim
  while (rows.length && rows[0].length > 1 && rows.every((r) => !runsToText(r[r.length - 1]))) {
    rows.forEach((r) => r.pop());
  }
  // célula longa demais = prosa em duas colunas (figura + texto), não tabela
  const cellLens = rows.flat().map((c) => runsToText(c).length).filter((n) => n > 0);
  const medCell = median(cellLens);
  if (rows.length > 5 && medCell > 55) return null;
  if (medCell > 95) return null;
  const colStarts = cols.slice(0, rows[0] ? rows[0].length : cols.length);
  return { block, rows, colStarts, nextIdx: i };
}

/* ---------------- parágrafos ---------------- */
function dominantBodySize(pagesItems) {
  const hist = new Map();
  for (const items of pagesItems) for (const it of items) {
    if (!it.str.trim()) continue;
    const s = Math.round(it.size * 2) / 2;
    hist.set(s, (hist.get(s) || 0) + it.str.trim().length);
  }
  let best = 11, bestN = -1;
  for (const [s, n] of hist) if (n > bestN) { bestN = n; best = s; }
  return best || 11;
}
function headingLevel(line, bodySize, useHeadings) {
  if (!useHeadings) return 0;
  const ratio = line.maxSize / bodySize;
  const len = line.text.length;
  const boldChars = line.items.reduce((n, i) => n + (i.bold ? i.str.trim().length : 0), 0);
  const totalChars = Math.max(1, line.items.reduce((n, i) => n + i.str.trim().length, 0));
  const mostlyBold = boldChars / totalChars > 0.6;
  const allCaps = len >= 4 && line.text === line.text.toUpperCase() && /[A-ZÀ-Ý]/.test(line.text);
  if (ratio >= 1.8 && len < 160) return 1;
  if (ratio >= 1.42 && len < 140) return 2;
  if (ratio >= 1.2 && len < 140) return 3;
  if (ratio >= 1.08 && mostlyBold && len < 120) return 3;
  if (allCaps && ratio >= 1.0 && mostlyBold && len < 90) return 3;
  return 0;
}
function detectBullet(text) {
  let m = text.match(/^[•·●◦▪■]\s+(.*)$/);
  if (m) return { kind: 'bullet', rest: m[1] };
  m = text.match(/^[-–—*]\s+(.*)$/);
  if (m && !/^\d/.test(m[1])) return { kind: 'bullet', rest: m[1] };
  m = text.match(/^(\d{1,3})[.)]\s+(.*)$/);
  if (m) return { kind: 'numbered', rest: text };
  return null;
}
function stripBulletFromRuns(runs, bullet) {
  if (!runs.length || bullet.kind !== 'bullet') return runs;
  let first = runs[0];
  let t = first.text.replace(/^\s*[•·●◦▪■\-–—*]\s+/, '');
  if (t === first.text) t = first.text.replace(/^\s*\S\s+/, '');
  first.text = t;
  return runs.filter((r) => r.text.length);
}
function paragraphAlignment(paraLines, region) {
  const rx0 = region.x0, rx1 = region.x1, rw = rx1 - rx0;
  if (!paraLines.length) return 'left';
  const leftM = paraLines.map((l) => l.x0 - rx0);
  const rightM = paraLines.map((l) => rx1 - l.x1);
  if (paraLines.length === 1) {
    const l = paraLines[0];
    if (l.width < rw * 0.94) {
      if (Math.abs(leftM[0] - rightM[0]) <= 14 && leftM[0] > 20) return 'center';
      if (rightM[0] <= 8 && leftM[0] > 40) return 'right';
    }
    return 'left';
  }
  const nonLast = paraLines.slice(0, -1);
  const fullRight = nonLast.filter((l) => (rx1 - l.x1) <= 5).length;
  const startAligned = nonLast.filter((l) => (l.x0 - rx0) <= 5).length;
  if (nonLast.length >= 1 && fullRight / nonLast.length >= 0.65 && startAligned / nonLast.length >= 0.6) return 'justify';
  const centered = paraLines.filter((l) => Math.abs((l.x0 - rx0) - (rx1 - l.x1)) <= 12).length;
  if (centered === paraLines.length) return 'center';
  return 'left';
}
function buildRegionElements(region, pageH, ctx) {
  // ctx: {bodySize, opts, pageNumber}
  const lines = buildLines(region.items);
  const elements = [];
  let para = null;
  const flush = () => { if (para && (runsToText(para.runs) || para.bullet)) { para.alignment = paragraphAlignment(para.lines, region); elements.push({ type: 'para', ...para }); } para = null; };

  const newPara = (line, lvl, bulletInfo) => ({
    runs: runsFromItems(line.items, line), lines: [line],
    heading: lvl, bullet: bulletInfo ? bulletInfo.kind : null,
    bulletLevel: 0, pageNumber: ctx.pageNumber,
    yTop: (pageH - line.baseline) - line.maxSize,
    firstIndent: 0, lineGap: null,
  });

  let idx = 0;
  let prevLine = null;
  while (idx < lines.length) {
    // tabela?
    if (ctx.opts.tables) {
      const tbl = detectTableBlock(lines, idx);
      if (tbl) {
        flush();
        elements.push({
          type: 'table', rows: tbl.rows, colStarts: tbl.colStarts,
          x0: region.x0, x1: region.x1, yTop: (pageH - tbl.block[0].baseline) - tbl.block[0].maxSize,
          pageNumber: ctx.pageNumber,
        });
        prevLine = tbl.block[tbl.block.length - 1];
        idx = tbl.nextIdx;
        continue;
      }
    }
    const line = lines[idx];
    if (!line.text) { idx++; continue; }
    const lvl = headingLevel(line, ctx.bodySize, ctx.opts.headings);
    const bulletInfo = detectBullet(line.text);

    if (lvl > 0) {
      flush();
      const p = newPara(line, lvl, null);
      p.alignment = paragraphAlignment(p.lines, region);
      elements.push({ type: 'para', ...p });
      prevLine = line; idx++; continue;
    }

    let startNew = !para;
    if (para && prevLine) {
      const gap = prevLine.baseline - line.baseline; // pt para baixo
      const expected = Math.max(prevLine.maxSize, line.maxSize) * 1.55;
      if (gap > expected && gap > prevLine.maxSize + 3) startNew = true;
      if (bulletInfo && para.bullet !== bulletInfo.kind) startNew = true;
      if (!bulletInfo && para.bullet) startNew = true;
      const indent = line.x0 - region.x0;
      const prevFull = prevLine.width > (region.x1 - region.x0) * 0.82;
      if (!startNew && !bulletInfo && !para.bullet && prevFull && indent > ctx.bodySize * 1.1 && gap < expected) startNew = true;
      if (!startNew && para.lines.length && prevLine.width < (region.x1 - region.x0) * 0.55 && prevLine.text.length > 3 &&
          Math.abs(line.maxSize - ctx.bodySize) < 0.5 && para.heading === 0 &&
          !/[.!?:;]\s*$/.test(prevLine.text) === false) { /* mantém — sem forcing */ }
    }
    if (bulletInfo && para && !startNew && para.bullet === bulletInfo.kind && bulletInfo.kind === 'numbered') startNew = true;

    if (startNew) {
      flush();
      para = newPara(line, 0, bulletInfo);
      if (!para.lines.length) para.lines = [line];
      para.firstIndent = line.x0 - region.x0;
      if (bulletInfo && bulletInfo.kind === 'bullet') {
        para.bulletLevel = clamp(Math.round((line.x0 - region.x0 - ctx.bodySize) / (ctx.bodySize * 2)), 0, 3);
        para.runs = stripBulletFromRuns(para.runs, bulletInfo);
      }
    } else {
      // continua o parágrafo: junta a linha
      const extraRuns = runsFromItems(line.items, line);
      const prevText = runsToText(para.runs);
      if (ctx.opts.hyphen && /-$/.test(prevText) && /^[a-zà-ÿ]/.test(line.text)) {
        // remove o hífen do último run e cola sem espaço
        for (let r = para.runs.length - 1; r >= 0; r--) {
          if (para.runs[r].text.trim()) { para.runs[r].text = para.runs[r].text.replace(/-\s*$/, ''); break; }
        }
      } else if (extraRuns.length) {
        const first = extraRuns[0];
        if (first.text && !/^\s/.test(first.text) && !/[\s(«“]$/.test(prevText) && !/^[\s),.;:!?»”’%]/.test(first.text)) first.text = ' ' + first.text;
      }
      para.runs = para.runs.concat(extraRuns);
      para.lines.push(line);
    }
    prevLine = line;
    idx++;
  }
  flush();
  // leading médio dos parágrafos multilinha
  for (const e of elements) {
    if (e.type !== 'para' || !e.lines || e.lines.length < 2) continue;
    const gaps = [];
    for (let i = 1; i < e.lines.length; i++) gaps.push(e.lines[i - 1].baseline - e.lines[i].baseline);
    const med = median(gaps);
    if (med > 0) e.lineGap = med / Math.max(6, median(e.lines.map((l) => l.maxSize)));
  }
  return elements;
}

/* ---------------- cabeçalho / rodapé repetidos ---------------- */
function detectHeaderFooter(pagesData) {
  const total = pagesData.length;
  const none = { header: null, footer: null, removeKeys: new Set() };
  if (total < 2) return none;
  const stats = new Map(); // key -> {pages:Set, zone, sample(line)}
  pagesData.forEach((p, pi) => {
    const lines = buildLines(p.items);
    for (const ln of lines) {
      const yFromTop = p.h - ln.baseline;
      let zone = null;
      if (yFromTop < 58) zone = 'header';
      else if (p.h - yFromTop < 58) zone = 'footer';
      if (!zone || !ln.text) continue;
      const key = zone + '|' + normKey(ln.text);
      if (!stats.has(key)) stats.set(key, { pages: new Set(), zone, sample: ln });
      stats.get(key).pages.add(pi);
    }
  });
  const need = total === 2 ? 2 : Math.max(3, Math.ceil(total * 0.5));
  const removeKeys = new Set();
  let headerLn = null, footerLn = null;
  for (const [key, st] of stats) {
    if (st.pages.size >= need) {
      removeKeys.add(key);
      if (st.zone === 'header' && !headerLn) headerLn = st.sample;
      if (st.zone === 'footer' && !footerLn && !/^\d+$/.test(st.sample.text.trim())) footerLn = st.sample;
    }
  }
  const toPara = (ln) => ln ? { runs: runsFromItems(ln.items, ln), line: ln } : null;
  return { header: toPara(headerLn), footer: toPara(footerLn), removeKeys };
}
function stripHeaderFooterItems(pagesData, hf) {
  if (!hf.removeKeys.size) return;
  for (const p of pagesData) {
    const lines = buildLines(p.items);
    const drop = new Set();
    for (const ln of lines) {
      const yFromTop = p.h - ln.baseline;
      let zone = null;
      if (yFromTop < 58) zone = 'header';
      else if (p.h - yFromTop < 58) zone = 'footer';
      if (!zone || !ln.text) continue;
      if (hf.removeKeys.has(zone + '|' + normKey(ln.text))) ln.items.forEach((i) => drop.add(i));
    }
    if (drop.size) p.items = p.items.filter((i) => !drop.has(i));
  }
}

/* ---------------- construção do DOCX ---------------- */
function runsToDocx(docx, runs, fallbackSizeHalf, forceBold) {
  return runs.map((r) => new docx.TextRun({
    text: r.text,
    bold: !!forceBold || !!r.bold, italics: !!r.italics,
    size: Math.round((r.size || fallbackSizeHalf / 2) * 2),
    font: r.font || 'Calibri',
    color: r.color || undefined,
    superScript: !!r.sup, subScript: !!r.sub,
  }));
}
function tableToDocx(docx, tbl, contentWidthTwips, bodySizeHalf) {
  const { Table, TableRow, TableCell, Paragraph, WidthType, BorderStyle, ShadingType, AlignmentType } = docx;
  const cols = tbl.colStarts;
  const n = Math.max(1, cols.length);
  // larguras proporcionais a partir dos tamanhos das colunas
  const ends = cols.map((c, i) => (i + 1 < cols.length ? cols[i + 1] : tbl.x1) - c);
  const totalRel = ends.reduce((a, b) => a + Math.max(12, b), 0) || 1;
  const colWidths = ends.map((e) => Math.max(240, Math.round(contentWidthTwips * Math.max(12, e) / totalRel)));
  const fix = contentWidthTwips - colWidths.reduce((a, b) => a + b, 0);
  colWidths[colWidths.length - 1] += fix;
  const border = { style: BorderStyle.SINGLE, size: 4, color: 'B9C2D4', space: 0 };
  const rows = tbl.rows.map((cells, ri) => new TableRow({
    tableHeader: ri === 0,
    children: cells.map((cellRuns, ci) => {
      const isHeader = ri === 0;
      const runs = cellRuns.length ? runsToDocx(docx, cellRuns, bodySizeHalf, isHeader) : [new docx.TextRun({ text: '', size: bodySizeHalf, font: 'Calibri' })];
      return new TableCell({
        width: { size: colWidths[ci] || colWidths[colWidths.length - 1], type: WidthType.DXA },
        shading: isHeader ? { type: ShadingType.CLEAR, fill: 'E8EDF5' } : undefined,
        margins: { top: 40, bottom: 40, left: 90, right: 90 },
        children: [new Paragraph({ children: runs, alignment: AlignmentType.LEFT, spacing: { before: 20, after: 20 } })],
      });
    }),
  }));
  const realCols = tbl.rows[0] ? tbl.rows[0].length : n;
  return new Table({
    width: { size: contentWidthTwips, type: WidthType.DXA },
    columnWidths: colWidths.slice(0, realCols),
    borders: { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border },
    rows,
  });
}
function paraToDocx(docx, para, bodySizeHalf, bulletRef, pageBreakBefore) {
  const { Paragraph, HeadingLevel, AlignmentType } = docx;
  const runs = runsToDocx(docx, para.runs, bodySizeHalf);
  const children = runs.length ? runs : [new docx.TextRun({ text: '', size: bodySizeHalf, font: 'Calibri' })];
  const alignMap = { left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED };
  const opts = {
    children,
    alignment: alignMap[para.alignment] || AlignmentType.LEFT,
    spacing: { before: para.heading ? 240 : 0, after: para.heading ? 120 : 110, line: null, lineRule: 'auto' },
  };
  if (para.heading === 1) opts.heading = HeadingLevel.HEADING_1;
  else if (para.heading === 2) opts.heading = HeadingLevel.HEADING_2;
  else if (para.heading === 3) opts.heading = HeadingLevel.HEADING_3;
  if (para.lineGap) opts.spacing.line = Math.round(clamp(para.lineGap, 1.0, 1.9) * 240);
  else delete opts.spacing.line;
  if (para.bullet === 'bullet') {
    opts.numbering = { reference: bulletRef, level: para.bulletLevel || 0 };
  } else if (para.firstIndent && para.lines && para.lines.length > 1) {
    opts.indent = { firstLine: Math.round(clamp(para.firstIndent, 8, 60) * PT2TWIP) };
  }
  if (pageBreakBefore) opts.pageBreakBefore = true;
  return new Paragraph(opts);
}
function imagePara(docx, img, contentWidthTwips) {
  const { Paragraph, ImageRun, AlignmentType } = docx;
  const maxWpx = contentWidthTwips / 15; // twips -> px @96dpi (15 twips por px)
  let wPx = img.w * (96 / 72), hPx = img.h * (96 / 72);
  if (wPx > maxWpx) { const k = maxWpx / wPx; wPx = maxWpx; hPx = hPx * k; }
  if (img.pxW && img.wPt) { /* página-imagem: usa proporção real */ }
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 200 },
    children: [new ImageRun({ data: img.blob, transformation: { width: Math.round(wPx), height: Math.round(hPx) } })],
  });
}
function pageImagePara(docx, pimg, contentWidthTwips, pageBreakBefore) {
  const { Paragraph, ImageRun, AlignmentType } = docx;
  const maxWpx = contentWidthTwips / 15;
  let wPx = maxWpx;
  let hPx = pimg.pxW ? Math.round(wPx * pimg.pxH / pimg.pxW) : Math.round(wPx * pimg.hPt / pimg.wPt);
  const opts = {
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 0 },
    children: [new ImageRun({ data: pimg.blob, transformation: { width: Math.round(wPx), height: Math.round(hPx) } })],
  };
  if (pageBreakBefore) opts.pageBreakBefore = true;
  return new Paragraph(opts);
}

/* ---------------- conversão ---------------- */
async function convert() {
  if (!state.file || state.busy) return;
  const { pdfjs, docx } = await loadLibs();
  state.busy = true; setConvertEnabled();
  hideError();
  el('resultCtn').style.display = 'none';
  el('logEl').textContent = '';
  el('warningsEl').style.display = 'none';
  const mode = el('modeEditableEl').checked ? 'editable' : 'image';
  const opts = {
    headings: el('optHeadingsEl').checked,
    tables: mode === 'editable' && el('optTablesEl').checked,
    images: el('optImagesEl').checked,
    hf: el('optHfEl').checked,
    breaks: el('optBreaksEl').checked,
    hyphen: el('optHyphenEl').checked,
  };
  const warnings = [];
  let doc = null;
  try {
    setProgress(2, 'Abrindo o PDF…');
    const data = await state.file.arrayBuffer();
    doc = await pdfjs.getDocument({ data }).promise;
    const totalPages = doc.numPages;
    let metaTitle = '';
    try { const md = await doc.getMetadata(); metaTitle = (md && md.info && md.info.Title) || ''; } catch (e) {}

    const pagesData = [];
    for (let p = 1; p <= totalPages; p++) {
      setProgress(3 + (p / totalPages) * 32, `Lendo página ${p} de ${totalPages}…`);
      const pd = await extractPage(doc, p, opts, mode);
      pagesData.push(pd);
      logLine(`página ${p}: ${pd.items.length} trechos de texto, ${pd.images.length} imagem(ns)${pd.pageImage && mode === 'editable' ? ' (sem texto — imagem)' : ''}`);
      await yieldFrame();
    }
    try { await doc.destroy(); } catch (e) {}
    doc = null;

    const bodySize = dominantBodySize(pagesData.map((p) => p.items));
    const bodySizeHalf = Math.round(bodySize * 2);
    logLine(`tamanho de corpo dominante: ${bodySize}pt`);

    // margens a partir da geometria típica do documento
    const page0 = pagesData[0];
    const pageW = page0.w, pageH = page0.h;
    let marginL = 72, marginR = 72;
    if (mode === 'editable') {
      const lefts = [], rights = [];
      for (const p of pagesData) {
        if (!p.items.length) continue;
        const lines = buildLines(p.items);
        const body = lines.filter((l) => l.text.length > 2);
        if (body.length) { lefts.push(Math.min(...body.map((l) => l.x0))); rights.push(Math.max(...body.map((l) => l.x1))); }
      }
      if (lefts.length) marginL = clamp(median(lefts), 18, 130);
      if (rights.length) marginR = clamp(pageW - median(rights), 18, 130);
    }
    const contentWidthTwips = twips(Math.max(120, pageW - marginL - marginR));

    let hf = { header: null, footer: null, removeKeys: new Set() };
    if (mode === 'editable' && opts.hf && totalPages >= 2) {
      hf = detectHeaderFooter(pagesData);
      if (hf.removeKeys.size) { stripHeaderFooterItems(pagesData, hf); logLine('cabeçalho/rodapé repetido recolhido para a margem da página'); }
    }

    const bulletRef = 'pdf-bullets';
    const children = [];
    const stats = { paragraphs: 0, tables: 0, images: 0, scannedPages: [], headings: 0 };
    const HeadingLevel = docx.HeadingLevel;

    for (let pi = 0; pi < pagesData.length; pi++) {
      const p = pagesData[pi];
      setProgress(40 + (pi / pagesData.length) * 45, `Reconstruindo página ${pi + 1} de ${pagesData.length}…`);
      await yieldFrame();
      const pushPara = (para) => {
        const breakBefore = opts.breaks && pi > 0 && children.length === pageStartIdx;
        children.push(paraToDocx(docx, para, bodySizeHalf, bulletRef, breakBefore));
        stats.paragraphs++; if (para.heading) stats.headings++;
      };
      // primeiro elemento da página = índice atual em `children`
      let pageStartIdx = children.length;

      const emitTable = (tbl) => {
        if (opts.breaks && pi > 0 && children.length === pageStartIdx) {
          children.push(new docx.Paragraph({ children: [new docx.TextRun({ text: '', size: bodySizeHalf })], pageBreakBefore: true }));
        }
        children.push(tableToDocx(docx, tbl, contentWidthTwips, bodySizeHalf));
        stats.tables++;
      };
      const emitImage = (img) => {
        if (opts.breaks && pi > 0 && children.length === pageStartIdx) {
          children.push(new docx.Paragraph({ children: [new docx.TextRun({ text: '', size: bodySizeHalf })], pageBreakBefore: true }));
        }
        children.push(imagePara(docx, img, contentWidthTwips));
        stats.images++;
      };

      if (mode === 'image') {
        if (p.pageImage) {
          children.push(pageImagePara(docx, p.pageImage, contentWidthTwips, opts.breaks && pi > 0));
          stats.images++;
        }
        continue;
      }

      if (p.charCount < 15) {
        stats.scannedPages.push(pi + 1);
        if (p.pageImage) {
          children.push(pageImagePara(docx, p.pageImage, contentWidthTwips, opts.breaks && pi > 0));
          stats.images++;
        } else {
          warnings.push(`Página ${pi + 1}: sem texto extraível e não pôde ser renderizada — ficou de fora.`);
        }
        continue;
      }

      const regions = splitRegions(p.items, p.h, 0);
      const regionElements = regions.map((r) => buildRegionElements(r, p.h, { bodySize, opts, pageNumber: pi + 1 }));
      // imagens por região (pelo centro horizontal)
      const regionImages = regions.map(() => []);
      if (opts.images) for (const img of p.images) {
        let bestR = 0, bestD = Infinity;
        regions.forEach((r, ri) => {
          const cx = img.x + img.w / 2;
          const d = cx < r.x0 ? r.x0 - cx : cx > r.x1 ? cx - r.x1 : 0;
          if (d < bestD) { bestD = d; bestR = ri; }
        });
        regionImages[bestR].push(img);
      }
      regions.forEach((region, ri) => {
        const els = [...regionElements[ri]].sort((a, b) => (a.yTop || 0) - (b.yTop || 0));
        const imgs = [...regionImages[ri]].sort((a, b) => a.y - b.y);
        let ii = 0;
        for (const e of els) {
          while (ii < imgs.length && imgs[ii].y < (e.yTop || 0) + 4) { emitImage(imgs[ii]); ii++; }
          if (e.type === 'table') emitTable(e);
          else pushPara(e);
        }
        while (ii < imgs.length) { emitImage(imgs[ii]); ii++; }
      });
    }

    if (!children.length) throw new Error('Não encontrei texto nem páginas renderizáveis neste PDF.');

    // cabeçalho/rodapé da seção
    const section = {
      properties: {
        page: {
          size: { width: twips(pageW), height: twips(pageH) },
          margin: { top: twips(46), bottom: twips(46), left: twips(marginL), right: twips(marginR), header: twips(24), footer: twips(24) },
        },
      },
      children,
    };
    const hfPara = (hfPart, align) => {
      const runs = hfPart && hfPart.runs.length ? hfPart.runs : null;
      if (!runs) return null;
      return new docx.Paragraph({ children: runsToDocx(docx, runs, bodySizeHalf), alignment: align });
    };
    if (hf.header) { const hp = hfPara(hf.header, docx.AlignmentType.CENTER); if (hp) section.headers = { default: new docx.Header({ children: [hp] }) }; }
    if (hf.footer) { const fp = hfPara(hf.footer, docx.AlignmentType.CENTER); if (fp) section.footers = { default: new docx.Footer({ children: [fp] }) }; }

    const bulletLevels = [0, 1, 2, 3].map((lvl) => ({
      level: lvl,
      format: docx.LevelFormat.BULLET,
      text: '•',
      alignment: docx.AlignmentType.LEFT,
      style: { paragraph: { indent: { left: (lvl + 1) * 360, hanging: 200 } } },
    }));
    const documentObj = new docx.Document({
      creator: 'PDF para Word (conversor no navegador)',
      title: metaTitle || state.file.name.replace(/\.pdf$/i, ''),
      numbering: { config: [{ reference: bulletRef, levels: bulletLevels }] },
      sections: [section],
    });

    setProgress(92, 'Gerando o arquivo Word…');
    await yieldFrame();
    const blob = await docx.Packer.toBlob(documentObj);
    state.lastBlob = blob; state.lastStats = stats;
    if (stats.scannedPages.length) {
      warnings.push(`Página(s) ${stats.scannedPages.join(', ')} sem texto selecionável (escaneada) — inserida como imagem da página para nada se perder. No Word ela não é editável; para isso seria preciso OCR.`);
    }
    if (mode === 'image') warnings.push('Modo visual exato: o texto aparece como imagem da página e não pode ser editado no Word.');

    const baseName = state.file.name.replace(/\.pdf$/i, '').replace(/[^\w\- ]+/g, '').trim() || 'documento';
    const url = URL.createObjectURL(blob);
    const link = el('downloadLinkEl');
    link.href = url;
    link.download = baseName + '-convertido.docx';
    el('statsEl').innerHTML =
      `${totalPages} página(s) · ${stats.paragraphs} parágrafo(s)` +
      (stats.headings ? ` · ${stats.headings} título(s)` : '') +
      (stats.tables ? ` · ${stats.tables} tabela(s)` : '') +
      (stats.images ? ` · ${stats.images} imagem(ns)` : '') +
      `<br>Arquivo gerado: <b>${(blob.size / 1024).toFixed(0)} KB</b>`;
    const wEl = el('warningsEl');
    if (warnings.length) { wEl.style.display = 'block'; wEl.innerHTML = '⚠️ Avisos:<br>' + warnings.map((w) => '• ' + w).join('<br>'); }
    el('resultCtn').style.display = 'block';
    el('resultCtn').scrollIntoView({ behavior: 'smooth', block: 'center' });
    setProgress(100, 'Concluído!');
    logLine('DOCX gerado: ' + (blob.size / 1024).toFixed(0) + ' KB');
  } catch (e) {
    console.error('convert', e);
    let msg = 'Não consegui converter este PDF. ' + (e && e.message ? e.message : '');
    if (/password|encrypted/i.test(String(e && e.message || e))) msg = 'Este PDF está protegido por senha. Remova a senha do arquivo e tente de novo.';
    showError(msg);
  } finally {
    if (doc) { try { await doc.destroy(); } catch (e) {} }
    state.busy = false; setConvertEnabled();
  }
}

/* ---------------- arquivo: seleção, miniaturas ---------------- */
async function handleFile(file) {
  if (!file) return;
  const isPdf = file.type === 'application/pdf' || /\.pdf$/i.test(file.name);
  if (!isPdf) { showError('O arquivo escolhido não parece ser um PDF. Selecione um arquivo .pdf.'); return; }
  state.file = file;
  hideError();
  el('resultCtn').style.display = 'none';
  el('fileNameEl').textContent = file.name;
  el('fileMetaEl').textContent = (file.size / 1024 / 1024).toFixed(2) + ' MB';
  el('fileChipEl').style.display = 'flex';
  el('thumbsCtn').style.display = 'none';
  el('thumbsCtn').innerHTML = '';
  setConvertEnabled();
  // valida e desenha miniaturas (também aquece as bibliotecas)
  try {
    const { pdfjs } = await loadLibs();
    el('fileMetaEl').textContent += ' · lendo…';
    const data = await file.arrayBuffer();
    const doc = await pdfjs.getDocument({ data }).promise;
    const n = doc.numPages;
    el('fileMetaEl').textContent = (file.size / 1024 / 1024).toFixed(2) + ' MB · ' + n + ' página(s)';
    const showN = Math.min(n, 16);
    const ctn = el('thumbsCtn');
    for (let p = 1; p <= showN; p++) {
      const pg = await doc.getPage(p);
      const vp1 = pg.getViewport({ scale: 1 });
      const scale = 170 / vp1.width;
      const vp = pg.getViewport({ scale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
      await pg.render({ canvasContext: ctx, viewport: vp }).promise;
      const img = document.createElement('img');
      img.src = canvas.toDataURL('image/jpeg', 0.65);
      img.alt = 'Página ' + p;
      img.title = 'Página ' + p;
      ctn.appendChild(img);
    }
    if (n > showN) { const s = document.createElement('span'); s.style.cssText = 'align-self:center;font-size:13px;opacity:.7;flex:none;'; s.textContent = '+ ' + (n - showN) + ' páginas'; ctn.appendChild(s); }
    ctn.style.display = 'flex';
    try { await doc.destroy(); } catch (e) {}
  } catch (e) {
    console.error('handleFile', e);
    if (/password|encrypted/i.test(String(e && e.message || e))) {
      showError('Este PDF está protegido por senha. Remova a senha e tente de novo.');
      state.file = null; el('fileChipEl').style.display = 'none'; setConvertEnabled();
    } else {
      el('fileMetaEl').textContent = (file.size / 1024 / 1024).toFixed(2) + ' MB · não foi possível ler o PDF (arquivo corrompido?)';
    }
  }
}
function clearFile() {
  state.file = null;
  el('fileInputEl').value = '';
  el('fileChipEl').style.display = 'none';
  el('thumbsCtn').style.display = 'none';
  el('thumbsCtn').innerHTML = '';
  el('resultCtn').style.display = 'none';
  hideError();
  setConvertEnabled();
}

/* ---------------- eventos ---------------- */
function init() {
  state._internals = { buildLines, findGutter, splitRegions, extractPage, buildRegionElements, detectTableBlock, detectHeaderFooter };
  const dz = el('dropZoneEl');
  const inp = el('fileInputEl');
  dz.addEventListener('click', () => inp.click());
  dz.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); inp.click(); } });
  inp.addEventListener('change', () => handleFile(inp.files && inp.files[0]));
  ['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('drag'); }));
  ['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('drag'); }));
  dz.addEventListener('drop', (e) => {
    const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (f) handleFile(f);
  });
  el('removeFileBtn').addEventListener('click', clearFile);
  el('convertBtn').addEventListener('click', convert);
  el('sampleBtn').addEventListener('click', () => {
    const f = makeSamplePdf();
    handleFile(f);
    dz.scrollIntoView({ behavior: 'smooth', block: 'center' });
  });
  const syncOpts = () => { el('optsCtn').style.opacity = el('modeEditableEl').checked ? '1' : '0.45'; };
  el('modeEditableEl').addEventListener('change', syncOpts);
  el('modeImageEl').addEventListener('change', syncOpts);
  syncOpts();
  loadLibs();
  setConvertEnabled();
}
init();
