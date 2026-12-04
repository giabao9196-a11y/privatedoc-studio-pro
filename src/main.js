const { app, BrowserWindow, ipcMain, dialog, shell, session } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const crypto = require('crypto');
const docEngine = require('./engine/docEngine');
const licenseManager = require('./engine/licenseManager');

function getLicenseStoragePath() {
  return path.join(app.getPath('userData'), 'license.json');
}

function getCurrentLicense() {
  return licenseManager.loadStoredLicense(getLicenseStoragePath());
}

let mainWindow = null;
let blockedOutboundRequests = 0;
let cancelRequested = false;
let cachedPdfRenderSession = null;

function closeCachedPdfRenderSession() {
  if (!cachedPdfRenderSession) return;
  const sess = cachedPdfRenderSession;
  cachedPdfRenderSession = null;
  if (sess.timer) clearTimeout(sess.timer);
  if (sess.win && !sess.win.isDestroyed()) {
    try { sess.win.destroy(); } catch (e) {}
  }
  if (sess.tempHtmlPath && fs.existsSync(sess.tempHtmlPath)) {
    try { fs.unlinkSync(sess.tempHtmlPath); } catch (e) {}
  }
}

/**
 * Render HTML buffer OR native .docx buffer (via docx-preview) directly to a clean PDF
 * using a hidden local Chromium window (100% offline, preserves exact Word tables, tab stops,
 * indentations, headers, signature blocks, and Vietnamese Times New Roman typography!)
 */
async function renderHtmlToPdfWithElectron(htmlContent, outputPdfPath, options = {}) {
  const tempHtmlPath = path.join(os.tmpdir(), `pds_render_${Date.now()}_${Math.random().toString(36).slice(2)}.html`);

  let finalHtml = htmlContent;
  let useZeroPageMargins = false;

  if (options && options.docxPath && fs.existsSync(options.docxPath)) {
    try {
      const b64Docx = fs.readFileSync(options.docxPath).toString('base64');
      let jszipDir = path.dirname(require.resolve('jszip'));
      let docxPreviewDir = path.dirname(require.resolve('docx-preview'));
      if (jszipDir.includes('app.asar') && !jszipDir.includes('app.asar.unpacked')) {
        jszipDir = jszipDir.replace('app.asar', 'app.asar.unpacked');
      }
      if (docxPreviewDir.includes('app.asar') && !docxPreviewDir.includes('app.asar.unpacked')) {
        docxPreviewDir = docxPreviewDir.replace('app.asar', 'app.asar.unpacked');
      }
      const jszipPath = path.join(jszipDir, '..', 'dist', 'jszip.min.js').replace(/\\/g, '/');
      const docxPreviewPath = path.join(docxPreviewDir, 'docx-preview.min.js').replace(/\\/g, '/');

      finalHtml = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <style>
    @page { size: A4; margin: 0; }
    html, body { margin: 0; padding: 0; background: #ffffff; -webkit-print-color-adjust: exact; }
    .docx-wrapper { background: #ffffff !important; padding: 0 !important; display: block !important; }
    .docx-wrapper > section.docx {
      box-shadow: none !important;
      margin: 0 auto !important;
      box-sizing: border-box !important;
    }
    table.vn-header-row {
      width: calc(100% + 28pt) !important;
      margin: 0 -14pt !important;
      border-collapse: collapse !important;
      border: none !important;
      table-layout: fixed !important;
    }
    table.vn-header-row td {
      border: none !important;
      padding: 1pt 2pt !important;
      vertical-align: baseline !important;
      text-align: center !important;
      white-space: nowrap !important;
    }
    table.vn-header-row span {
      white-space: nowrap !important;
    }
  </style>
  <script src="file:///${jszipPath}"></script>
  <script src="file:///${docxPreviewPath}"></script>
</head>
<body>
  <div id="docx-container"></div>
  <script>
    window.__renderDocxPreview = async function() {
      try {
        const raw = atob("${b64Docx}");
        const uint8 = new Uint8Array(raw.length);
        for (let i = 0; i < raw.length; i++) uint8[i] = raw.charCodeAt(i);
        await docx.renderAsync(uint8.buffer, document.getElementById('docx-container'), null, {
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          ignoreFonts: false,
          breakPages: true,
          useBase64URL: true
        });

        // Post-process top-level paragraphs for Vietnamese Administrative National Header (Quốc hiệu / Tiêu ngữ)
        // where docx-preview replaces <w:tab/> with an em-space (\u2003)
        const paras = Array.from(document.querySelectorAll('section.docx p'));
        for (const p of paras) {
          if (p.closest('table')) continue;
          const html = p.innerHTML || '';
          const text = p.textContent || '';

          if (text.includes('\\u2003') && text.trim().length > 10 && text.trim().length < 180) {
            const parts = html.split('\\u2003');
            if (parts.length === 2 && parts[0].replace(/<[^>]+>/g, '').trim() && parts[1].replace(/<[^>]+>/g, '').trim()) {
              const tbl = document.createElement('table');
              tbl.className = 'vn-header-row';
              tbl.innerHTML =
                '<tr>' +
                '<td style="width:45%;">' + parts[0].trim() + '</td>' +
                '<td style="width:55%;">' + parts[1].trim() + '</td>' +
                '</tr>';
              p.replaceWith(tbl);
              continue;
            }
          }
        }

        const sec = document.querySelector('section.docx');
        const rect = sec ? sec.getBoundingClientRect() : null;
        const isLandscape = !!(rect && rect.width > rect.height * 1.05);
        if (isLandscape) {
          const st = document.createElement('style');
          st.textContent = '@page { size: A4 landscape; margin: 0; }';
          document.head.appendChild(st);
        }

        return { ok: true, isLandscape };
      } catch (err) {
        return { ok: false, error: err ? (err.message || String(err)) : 'Unknown docx-preview error' };
      }
    };
  </script>
</body>
</html>`;
      useZeroPageMargins = true;
    } catch (e) {
      // Fallback to standard HTML content
      finalHtml = htmlContent;
      useZeroPageMargins = false;
    }
  }

  fs.writeFileSync(tempHtmlPath, finalHtml, 'utf-8');

  const printWin = new BrowserWindow({
    show: false,
    width: 900,
    height: 1200,
    webPreferences: {
      offscreen: true,
      contextIsolation: false,
      nodeIntegration: false,
      webSecurity: false
    }
  });

  try {
    await printWin.loadFile(tempHtmlPath);
    let isLandscape = false;
    if (useZeroPageMargins) {
      const res = await printWin.webContents.executeJavaScript('window.__renderDocxPreview && window.__renderDocxPreview()');
      if (!res || !res.ok) {
        throw new Error(res && res.error ? res.error : 'docx-preview failed');
      }
      isLandscape = Boolean(res.isLandscape);
    }
    const pdfData = await printWin.webContents.printToPDF({
      printBackground: true,
      pageSize: 'A4',
      landscape: isLandscape,
      margins: {
        marginType: useZeroPageMargins ? 'none' : 'default'
      }
    });
    fs.writeFileSync(outputPdfPath, pdfData);
  } finally {
    if (!printWin.isDestroyed()) {
      printWin.destroy();
    }
    if (fs.existsSync(tempHtmlPath)) {
      try { fs.unlinkSync(tempHtmlPath); } catch (e) {}
    }
  }
}

function getPdfjsFileUrls() {
  let pdfjsBuildDir = path.dirname(require.resolve('pdfjs-dist/legacy/build/pdf.js'));
  if (pdfjsBuildDir.includes('app.asar') && !pdfjsBuildDir.includes('app.asar.unpacked')) {
    pdfjsBuildDir = pdfjsBuildDir.replace('app.asar', 'app.asar.unpacked');
  }
  return {
    pdfJsFileUrl: 'file:///' + path.join(pdfjsBuildDir, 'pdf.js').replace(/\\/g, '/'),
    pdfWorkerFileUrl: 'file:///' + path.join(pdfjsBuildDir, 'pdf.worker.js').replace(/\\/g, '/')
  };
}

/**
 * Lightweight clean rasterizer for Redaction OCR & Permanent Page Flattening (no table/signature masking)
 */
async function rasterizePdfPageForRedaction(pdfBuffer, pageNum = 1, scale = 2.5) {
  const { pdfJsFileUrl, pdfWorkerFileUrl } = getPdfjsFileUrls();
  const tempHtmlPath = path.join(os.tmpdir(), `pds_flat_${Date.now()}_${Math.random().toString(36).slice(2)}.html`);
  const b64Pdf = pdfBuffer.toString('base64');

  const html = `<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="margin:0;padding:0;background:#fff;">
<canvas id="the-canvas"></canvas>
<script src="${pdfJsFileUrl}"></script>
<script>
window.renderCleanPage = async function() {
  try {
    pdfjsLib.GlobalWorkerOptions.workerSrc = "${pdfWorkerFileUrl}";
    const raw = atob("${b64Pdf}");
    const uint8 = new Uint8Array(raw.length);
    for (let i = 0; i < raw.length; i++) uint8[i] = raw.charCodeAt(i);
    const pdf = await pdfjsLib.getDocument({ data: uint8, disableWorker: true }).promise;
    const page = await pdf.getPage(${pageNum});
    const viewport = page.getViewport({ scale: ${scale} });
    const canvas = document.getElementById('the-canvas');
    const context = canvas.getContext('2d');
    canvas.width = viewport.width;
    canvas.height = viewport.height;
    context.fillStyle = '#ffffff';
    context.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: context, viewport }).promise;
    return {
      ok: true,
      dataUrl: canvas.toDataURL('image/png'),
      width: canvas.width,
      height: canvas.height
    };
  } catch (err) {
    return { ok: false, error: err ? (err.message || String(err)) : 'Unknown rasterize error' };
  }
};
</script>
</body>
</html>`;

  fs.writeFileSync(tempHtmlPath, html, 'utf-8');
  const win = new BrowserWindow({
    show: false,
    width: 1200,
    height: 1600,
    webPreferences: {
      offscreen: true,
      contextIsolation: false,
      nodeIntegration: false,
      webSecurity: false
    }
  });

  try {
    await win.loadFile(tempHtmlPath);
    const res = await win.webContents.executeJavaScript('window.renderCleanPage()');
    if (!res || !res.ok || !res.dataUrl) {
      throw new Error(res && res.error ? res.error : 'Failed to rasterize PDF page');
    }
    const base64Data = res.dataUrl.replace(/^data:image\/png;base64,/, '');
    return {
      pngBuffer: Buffer.from(base64Data, 'base64'),
      width: res.width,
      height: res.height
    };
  } finally {
    if (!win.isDestroyed()) win.destroy();
    try { if (fs.existsSync(tempHtmlPath)) fs.unlinkSync(tempHtmlPath); } catch (e) {}
  }
}

/**
 * Render a specific PDF page to a high-DPI pre-processed PNG buffer using a pooled offscreen
 * Electron BrowserWindow + pdf.js canvas, plus Color Ink Separation, Auto-Deskew,
 * Merged-Cell Table Reconstruction (colSpan/rowSpan), and Connected-Component Signature Detection.
 */
async function getOrCreatePdfRenderWindow(pdfBuffer) {
  const hash = crypto.createHash('sha1').update(pdfBuffer).digest('hex');
  if (
    cachedPdfRenderSession &&
    cachedPdfRenderSession.hash === hash &&
    cachedPdfRenderSession.win &&
    !cachedPdfRenderSession.win.isDestroyed()
  ) {
    if (cachedPdfRenderSession.timer) clearTimeout(cachedPdfRenderSession.timer);
    cachedPdfRenderSession.timer = setTimeout(closeCachedPdfRenderSession, 15000);
    return cachedPdfRenderSession.win;
  }

  closeCachedPdfRenderSession();

  const { pdfJsFileUrl, pdfWorkerFileUrl } = getPdfjsFileUrls();
  const tempHtmlPath = path.join(os.tmpdir(), `pds_ocr_pool_${Date.now()}_${Math.random().toString(36).slice(2)}.html`);
  const b64Pdf = pdfBuffer.toString('base64');

  const html = `<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="margin:0;padding:0;background:#fff;">
<canvas id="raw-canvas"></canvas>
<canvas id="clean-canvas"></canvas>
<script src="${pdfJsFileUrl}"></script>
<script>
window.__pdfDocPromise = null;
function getLoadedPdfDoc() {
  if (!window.__pdfDocPromise) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = "${pdfWorkerFileUrl}";
    const raw = atob("${b64Pdf}");
    const uint8 = new Uint8Array(raw.length);
    for (let i = 0; i < raw.length; i++) uint8[i] = raw.charCodeAt(i);
    window.__pdfDocPromise = pdfjsLib.getDocument({ data: uint8, disableWorker: true }).promise;
  }
  return window.__pdfDocPromise;
}

window.renderPageNumber = async function(pageNum, scale) {
  try {
    const pdf = await getLoadedPdfDoc();
    const page = await pdf.getPage(pageNum);
    const viewport = page.getViewport({ scale: scale || 3.0 });

    const rawCanvas = document.getElementById('raw-canvas');
    const rawCtx = rawCanvas.getContext('2d', { willReadFrequently: true });
    const cleanCanvas = document.getElementById('clean-canvas');
    const cleanCtx = cleanCanvas.getContext('2d', { willReadFrequently: true });

    const W = Math.round(viewport.width);
    const H = Math.round(viewport.height);
    rawCanvas.width = W;
    rawCanvas.height = H;
    cleanCanvas.width = W;
    cleanCanvas.height = H;

    rawCtx.fillStyle = '#ffffff';
    rawCtx.fillRect(0, 0, W, H);
    await page.render({ canvasContext: rawCtx, viewport }).promise;

    // Copy raw color render -> cleanCanvas for Stage B/C/D/E pre-processing
    cleanCtx.drawImage(rawCanvas, 0, 0);
    let cleanImg = cleanCtx.getImageData(0, 0, W, H);
    let d = cleanImg.data;

    // Stage B: Color Ink Separation (Remove red stamps / giap lai & blue handwritten notes)
    for (let i = 0; i < d.length; i += 4) {
      const r = d[i];
      const g = d[i + 1];
      const b = d[i + 2];
      // Red stamp / giap lai ink
      if (r > 105 && (r - Math.max(g, b)) > 22) {
        d[i] = 255; d[i + 1] = 255; d[i + 2] = 255; d[i + 3] = 255;
        continue;
      }
      // Blue ballpoint handwritten pen ink (preserves black printed text)
      if (b > 75 && (b - r) > 22 && (b - g) > 8) {
        d[i] = 255; d[i + 1] = 255; d[i + 2] = 255; d[i + 3] = 255;
      }
    }

    // Stage C: Clear outer 12px scanner frame & flood-clear solid dark edge bars up to 24px inward
    const clearPixel = (x, y) => {
      const idx = (y * W + x) * 4;
      d[idx] = 255; d[idx + 1] = 255; d[idx + 2] = 255; d[idx + 3] = 255;
    };
    const isDarkRaw = (x, y) => {
      const idx = (y * W + x) * 4;
      return (d[idx] + d[idx + 1] + d[idx + 2]) < 560;
    };
    for (let y = 0; y < H; y++) {
      for (let x = 0; x < 12; x++) clearPixel(x, y);
      for (let x = Math.max(0, W - 12); x < W; x++) clearPixel(x, y);
    }
    for (let x = 0; x < W; x++) {
      for (let y = 0; y < 12; y++) clearPixel(x, y);
      for (let y = Math.max(0, H - 12); y < H; y++) clearPixel(x, y);
    }
    // Check dense edge strips inside 12..24px touching rim
    for (let y = 12; y < H - 12; y++) {
      let leftRun = 0;
      for (let x = 12; x < 28 && isDarkRaw(x, y); x++) leftRun++;
      if (leftRun >= 4 && isDarkRaw(12, y)) {
        for (let x = 12; x < 28 && isDarkRaw(x, y); x++) clearPixel(x, y);
      }
      let rightRun = 0;
      for (let x = W - 13; x >= W - 28 && isDarkRaw(x, y); x--) rightRun++;
      if (rightRun >= 4 && isDarkRaw(W - 13, y)) {
        for (let x = W - 13; x >= W - 28 && isDarkRaw(x, y); x--) clearPixel(x, y);
      }
    }
    cleanCtx.putImageData(cleanImg, 0, 0);

    // Stage D: Auto-Deskew (+- 3.2 deg) via Horizontal Projection Variance
    const dw = Math.min(440, W);
    const dScale = dw / W;
    const dh = Math.max(100, Math.round(H * dScale));
    const tinyC = document.createElement('canvas');
    tinyC.width = dw;
    tinyC.height = dh;
    const tinyCtx = tinyC.getContext('2d');
    tinyCtx.drawImage(cleanCanvas, 0, 0, dw, dh);
    const tinyData = tinyCtx.getImageData(0, 0, dw, dh).data;
    const ptsX = [];
    const ptsY = [];
    for (let y = Math.round(dh * 0.05); y < Math.round(dh * 0.95); y++) {
      for (let x = Math.round(dw * 0.05); x < Math.round(dw * 0.95); x++) {
        const idx = (y * dw + x) * 4;
        if ((tinyData[idx] + tinyData[idx + 1] + tinyData[idx + 2]) < 580) {
          ptsX.push(x - dw / 2);
          ptsY.push(y - dh / 2);
        }
      }
    }

    let bestAngle = 0;
    if (ptsX.length > 200) {
      const scoreAngle = (angDeg) => {
        const rad = (angDeg * Math.PI) / 180;
        const sinT = Math.sin(rad);
        const cosT = Math.cos(rad);
        const hist = new Int32Array(dh);
        const halfH = dh / 2;
        for (let k = 0; k < ptsX.length; k++) {
          const ry = Math.round(ptsX[k] * sinT + ptsY[k] * cosT + halfH);
          if (ry >= 0 && ry < dh) hist[ry]++;
        }
        let s = 0;
        for (let y = 0; y < dh; y++) {
          const v = hist[y];
          s += v * v;
        }
        return s;
      };

      let bestScore = scoreAngle(0);
      for (let a = -3.2; a <= 3.21; a += 0.4) {
        const sc = scoreAngle(a);
        if (sc > bestScore) { bestScore = sc; bestAngle = a; }
      }
      const coarseBest = bestAngle;
      for (let a = coarseBest - 0.35; a <= coarseBest + 0.36; a += 0.1) {
        const sc = scoreAngle(a);
        if (sc > bestScore) { bestScore = sc; bestAngle = a; }
      }
    }

    if (Math.abs(bestAngle) >= 0.15) {
      const rotC = document.createElement('canvas');
      rotC.width = W;
      rotC.height = H;
      const rotCtx = rotC.getContext('2d');
      const rad = (bestAngle * Math.PI) / 180;

      const rotateCanvasInPlace = (targetCanvas, targetCtx) => {
        rotCtx.fillStyle = '#ffffff';
        rotCtx.fillRect(0, 0, W, H);
        rotCtx.save();
        rotCtx.translate(W / 2, H / 2);
        rotCtx.rotate(rad);
        rotCtx.drawImage(targetCanvas, -W / 2, -H / 2);
        rotCtx.restore();
        targetCtx.fillStyle = '#ffffff';
        targetCtx.fillRect(0, 0, W, H);
        targetCtx.drawImage(rotC, 0, 0);
      };

      rotateCanvasInPlace(cleanCanvas, cleanCtx);
      rotateCanvasInPlace(rawCanvas, rawCtx);
    }

    // Stage E: Adaptive Background Whitening & Smooth Grayscale Contrast Stretch on cleanCanvas
    cleanImg = cleanCtx.getImageData(0, 0, W, H);
    d = cleanImg.data;
    const histLuma = new Int32Array(256);
    let sampled = 0;
    const yS0 = Math.round(H * 0.05), yS1 = Math.round(H * 0.95);
    const xS0 = Math.round(W * 0.05), xS1 = Math.round(W * 0.95);
    for (let y = yS0; y < yS1; y += 4) {
      for (let x = xS0; x < xS1; x += 4) {
        const idx = (y * W + x) * 4;
        const luma = (d[idx] * 30 + d[idx + 1] * 59 + d[idx + 2] * 11) / 100 | 0;
        histLuma[luma]++;
        sampled++;
      }
    }
    let acc = 0, bgLuma = 235;
    const targetPct = Math.round(sampled * 0.80);
    for (let l = 0; l < 256; l++) {
      acc += histLuma[l];
      if (acc >= targetPct) { bgLuma = l; break; }
    }
    bgLuma = Math.max(192, Math.min(248, bgLuma));
    const whiteCut = bgLuma - 22;
    const blackCut = 30;
    const denom = Math.max(40, whiteCut - blackCut);

    for (let i = 0; i < d.length; i += 4) {
      const luma = (d[i] * 30 + d[i + 1] * 59 + d[i + 2] * 11) / 100;
      let val;
      if (luma >= whiteCut) {
        val = 255;
      } else if (luma <= blackCut) {
        val = 0;
      } else {
        val = Math.round(((luma - blackCut) / denom) * 255);
      }
      d[i] = val; d[i + 1] = val; d[i + 2] = val; d[i + 3] = 255;
    }
    cleanCtx.putImageData(cleanImg, 0, 0);

    const isDark = (x, y) => {
      if (x < 0 || x >= W || y < 0 || y >= H) return false;
      const idx = (y * W + x) * 4;
      return d[idx] < 205;
    };

    // =================== TABLE ENGINE V2 ===================
    // 1. Scan Horizontal Line Segments (allow +-2px y-jitter, <=4px gap)
    const minHLen = Math.round(W * 0.14);
    const rawHSegs = [];
    for (let y = 20; y < H - 20; y++) {
      let curStart = -1;
      let gap = 0;
      let lastHitX = -1;
      for (let x = 20; x < W - 20; x++) {
        const hit = isDark(x, y) || isDark(x, y - 1) || isDark(x, y + 1) || isDark(x, y - 2) || isDark(x, y + 2);
        if (hit) {
          if (curStart === -1) curStart = x;
          lastHitX = x;
          gap = 0;
        } else if (curStart !== -1) {
          gap++;
          if (gap > 4) {
            const len = lastHitX - curStart + 1;
            if (len >= minHLen) rawHSegs.push({ y, x0: curStart, x1: lastHitX, len });
            curStart = -1;
            gap = 0;
          }
        }
      }
      if (curStart !== -1 && (lastHitX - curStart + 1) >= minHLen) {
        rawHSegs.push({ y, x0: curStart, x1: lastHitX, len: lastHitX - curStart + 1 });
      }
    }

    const hSegs = [];
    for (const seg of rawHSegs) {
      const match = hSegs.find(s => Math.abs(s.y - seg.y) <= 14 && Math.max(s.x0, seg.x0) < Math.min(s.x1, seg.x1) - 10);
      if (!match) {
        hSegs.push({ ...seg, sumY: seg.y * seg.len, weight: seg.len });
      } else {
        match.x0 = Math.min(match.x0, seg.x0);
        match.x1 = Math.max(match.x1, seg.x1);
        match.sumY += seg.y * seg.len;
        match.weight += seg.len;
        match.y = Math.round(match.sumY / match.weight);
        match.len = match.x1 - match.x0;
      }
    }

    // 2. Scan Vertical Line Segments (allow +-2px x-jitter, <=3px gap, min len ~3.5% height)
    const minVLen = Math.max(75, Math.round(H * 0.035));
    const rawVSegs = [];
    for (let x = 20; x < W - 20; x++) {
      let curStart = -1;
      let gap = 0;
      let lastHitY = -1;
      for (let y = 20; y < H - 20; y++) {
        const hit = isDark(x, y) || isDark(x - 1, y) || isDark(x + 1, y) || isDark(x - 2, y) || isDark(x + 2, y);
        if (hit) {
          if (curStart === -1) curStart = y;
          lastHitY = y;
          gap = 0;
        } else if (curStart !== -1) {
          gap++;
          if (gap > 3) {
            const len = lastHitY - curStart + 1;
            if (len >= minVLen) rawVSegs.push({ x, y0: curStart, y1: lastHitY, len });
            curStart = -1;
            gap = 0;
          }
        }
      }
      if (curStart !== -1 && (lastHitY - curStart + 1) >= minVLen) {
        rawVSegs.push({ x, y0: curStart, y1: lastHitY, len: lastHitY - curStart + 1 });
      }
    }

    const vSegs = [];
    for (const seg of rawVSegs) {
      const match = vSegs.find(s => Math.abs(s.x - seg.x) <= 14 && Math.max(s.y0, seg.y0) < Math.min(s.y1, seg.y1) - 10);
      if (!match) {
        vSegs.push({ ...seg, sumX: seg.x * seg.len, weight: seg.len });
      } else {
        match.y0 = Math.min(match.y0, seg.y0);
        match.y1 = Math.max(match.y1, seg.y1);
        match.sumX += seg.x * seg.len;
        match.weight += seg.len;
        match.x = Math.round(match.sumX / match.weight);
        match.len = match.y1 - match.y0;
      }
    }

    // 3. Connect intersecting H & V segments into Table Components
    const usedV = new Uint8Array(vSegs.length);
    const usedH = new Uint8Array(hSegs.length);
    const validTables = [];

    // Stage E.5: Left-Margin White-Gutter Guard (only on pages with bordered tables checked below — deferred until after Table Engine v2)

    const segmentCoverageV = (bx, y0, y1) => {
      const span = y1 - y0;
      const ys = Math.round(y0 + Math.min(8, Math.max(3, span * 0.06)));
      const ye = Math.round(y1 - Math.min(8, Math.max(3, span * 0.06)));
      if (ye <= ys + 6) return { hasBorder: false, coverage: 0, localX: bx };
      const qLen = Math.max(4, Math.floor((ye - ys) * 0.25));
      const jit = span > 350 ? 3 : 2;
      let bestCov = 0;
      let bestTop = 0;
      let bestBot = 0;
      let bestX = bx;
      let bestScore = -1;
      for (let dx = -12; dx <= 12; dx++) {
        const cx = bx + dx;
        let hits = 0, total = 0, topHits = 0, topTotal = 0, botHits = 0, botTotal = 0;
        for (let y = ys; y <= ye; y += 2) {
          let hit = false;
          for (let ox = -jit; ox <= jit; ox++) {
            if (isDark(cx + ox, y)) { hit = true; break; }
          }
          total++;
          if (hit) hits++;
          if (y <= ys + qLen) { topTotal++; if (hit) topHits++; }
          if (y >= ye - qLen) { botTotal++; if (hit) botHits++; }
        }
        const cov = total ? hits / total : 0;
        const topQ = topTotal ? topHits / topTotal : cov;
        const botQ = botTotal ? botHits / botTotal : cov;
        const score = (cov * 2 + Math.min(topQ, botQ)) - Math.abs(dx) * 0.002;
        if (score > bestScore) {
          bestScore = score;
          bestCov = cov;
          bestTop = topQ;
          bestBot = botQ;
          bestX = cx;
        }
      }
      const hasBorder = bestCov >= 0.56 && bestTop >= 0.35 && bestBot >= 0.35;
      return { hasBorder, coverage: bestCov, localX: bestX };
    };

    const segmentCoverageH = (by, x0, x1) => {
      const span = x1 - x0;
      const xs = Math.round(x0 + Math.min(8, Math.max(3, span * 0.06)));
      const xe = Math.round(x1 - Math.min(8, Math.max(3, span * 0.06)));
      if (xe <= xs + 6) return { hasBorder: false, coverage: 0, localY: by };
      const qLen = Math.max(4, Math.floor((xe - xs) * 0.25));
      const jit = span > 350 ? 3 : 2;
      let bestCov = 0;
      let bestLeft = 0;
      let bestRight = 0;
      let bestY = by;
      let bestScore = -1;
      for (let dy = -8; dy <= 8; dy++) {
        const cy = by + dy;
        let hits = 0, total = 0, leftHits = 0, leftTotal = 0, rightHits = 0, rightTotal = 0;
        for (let x = xs; x <= xe; x += 2) {
          let hit = false;
          for (let oy = -jit; oy <= jit; oy++) {
            if (isDark(x, cy + oy)) { hit = true; break; }
          }
          total++;
          if (hit) hits++;
          if (x <= xs + qLen) { leftTotal++; if (hit) leftHits++; }
          if (x >= xe - qLen) { rightTotal++; if (hit) rightHits++; }
        }
        const cov = total ? hits / total : 0;
        const leftQ = leftTotal ? leftHits / leftTotal : cov;
        const rightQ = rightTotal ? rightHits / rightTotal : cov;
        const score = (cov * 2 + Math.min(leftQ, rightQ)) - Math.abs(dy) * 0.002;
        if (score > bestScore) {
          bestScore = score;
          bestCov = cov;
          bestLeft = leftQ;
          bestRight = rightQ;
          bestY = cy;
        }
      }
      const hasBorder = bestCov >= 0.56 && bestLeft >= 0.35 && bestRight >= 0.35;
      return { hasBorder, coverage: bestCov, localY: bestY };
    };

    for (let hIdx = 0; hIdx < hSegs.length; hIdx++) {
      if (usedH[hIdx]) continue;
      const compH = [hIdx];
      const compV = [];
      usedH[hIdx] = 1;
      const queue = [{ type: 'H', idx: hIdx }];

      while (queue.length > 0) {
        const cur = queue.shift();
        if (cur.type === 'H') {
          const h = hSegs[cur.idx];
          for (let vIdx = 0; vIdx < vSegs.length; vIdx++) {
            if (usedV[vIdx]) continue;
            const v = vSegs[vIdx];
            if (v.x >= h.x0 - 18 && v.x <= h.x1 + 18 && h.y >= v.y0 - 18 && h.y <= v.y1 + 18) {
              usedV[vIdx] = 1;
              compV.push(vIdx);
              queue.push({ type: 'V', idx: vIdx });
            }
          }
        } else {
          const v = vSegs[cur.idx];
          for (let nH = 0; nH < hSegs.length; nH++) {
            if (usedH[nH]) continue;
            const h = hSegs[nH];
            if (v.x >= h.x0 - 18 && v.x <= h.x1 + 18 && h.y >= v.y0 - 18 && h.y <= v.y1 + 18) {
              usedH[nH] = 1;
              compH.push(nH);
              queue.push({ type: 'H', idx: nH });
            }
          }
        }
      }

      if (compV.length === 0 || compH.length < 2) continue;

      // Determine canonical tableLeftX & tableRightX from longest wide H-lines in component
      const hObjs = compH.map(idx => hSegs[idx]);
      const vObjs = compV.map(idx => vSegs[idx]);
      const maxH = Math.max(...hObjs.map(h => h.len));
      if (maxH < W * 0.42) continue;

      const wideHs = hObjs.filter(h => h.len >= maxH * 0.72);
      if (wideHs.length < 2) continue;

      const sortedX0 = wideHs.map(h => h.x0).sort((a, b) => a - b);
      const sortedX1 = wideHs.map(h => h.x1).sort((a, b) => a - b);
      const tableLeftX = sortedX0[Math.floor(sortedX0.length / 2)];
      const tableRightX = sortedX1[Math.floor(sortedX1.length / 2)];
      const spanW = tableRightX - tableLeftX;
      if (spanW < W * 0.42) continue;

      const topY = Math.min(...hObjs.map(h => h.y), ...vObjs.map(v => v.y0));
      const bottomY = Math.max(...hObjs.map(h => h.y), ...vObjs.map(v => v.y1));
      if (bottomY - topY < 75) continue;

      // Deduplicate H-lines (only keep meaningful borders >= 18% of table spanW)
      const hRawYs = hObjs
        .filter(h => (Math.min(h.x1, tableRightX) - Math.max(h.x0, tableLeftX)) >= spanW * 0.18)
        .map(h => h.y);
      hRawYs.push(topY, bottomY);
      hRawYs.sort((a, b) => a - b);
      const hRows = [];
      for (const y of hRawYs) {
        if (!hRows.length || y - hRows[hRows.length - 1] > 18) {
          hRows.push(y);
        }
      }
      if (hRows.length < 2) continue;

      // Filter V-lines strictly inside [tableLeftX - 12, tableRightX + 12] + recover missing outer edges
      const vRawXs = vObjs
        .filter(v => v.x >= tableLeftX - 12 && v.x <= tableRightX + 12)
        .map(v => Math.max(tableLeftX, Math.min(tableRightX, v.x)));
      vRawXs.sort((a, b) => a - b);
      const vCols = [];
      for (const x of vRawXs) {
        if (!vCols.length || x - vCols[vCols.length - 1] > 18) {
          vCols.push(x);
        }
      }
      if (vCols.length === 0 || (vCols[0] - tableLeftX) > 28) {
        vCols.unshift(tableLeftX);
      } else {
        vCols[0] = Math.min(vCols[0], tableLeftX);
      }
      if ((tableRightX - vCols[vCols.length - 1]) > 28) {
        vCols.push(tableRightX);
      } else {
        vCols[vCols.length - 1] = Math.max(vCols[vCols.length - 1], tableRightX);
      }
      if (vCols.length < 3) continue;

      const numRows = hRows.length - 1;
      const numCols = vCols.length - 1;

      // Detect Merged Cells (rowSpan & colSpan) via actual internal segment border coverage + record exact local X/Y
      const hasV = Array.from({ length: numRows }, () => new Uint8Array(numCols + 1));
      const hasH = Array.from({ length: numRows + 1 }, () => new Uint8Array(numCols));
      const localVX = Array.from({ length: numRows }, () => new Int32Array(numCols + 1));
      const localHY = Array.from({ length: numRows + 1 }, () => new Int32Array(numCols));

      for (let r = 0; r < numRows; r++) {
        for (let c = 0; c <= numCols; c++) {
          const segV = segmentCoverageV(vCols[c], hRows[r], hRows[r + 1]);
          localVX[r][c] = segV.hasBorder ? segV.localX : vCols[c];
          if (c === 0 || c === numCols || segV.hasBorder) {
            hasV[r][c] = 1;
          }
        }
      }
      for (let c = 0; c < numCols; c++) {
        for (let r = 0; r <= numRows; r++) {
          const segH = segmentCoverageH(hRows[r], vCols[c], vCols[c + 1]);
          localHY[r][c] = segH.hasBorder ? segH.localY : hRows[r];
          if (r === 0 || r === numRows || segH.hasBorder) {
            hasH[r][c] = 1;
          }
        }
      }

      const visited = Array.from({ length: numRows }, () => new Uint8Array(numCols));
      const mergedCells = [];
      const cellC = document.createElement('canvas');
      const cellCtx = cellC.getContext('2d');

      for (let r = 0; r < numRows; r++) {
        for (let c = 0; c < numCols; c++) {
          if (visited[r][c]) continue;

          let colSpan = 1;
          while (c + colSpan < numCols && !hasV[r][c + colSpan] && !visited[r][c + colSpan]) {
            colSpan++;
          }

          let rowSpan = 1;
          while (r + rowSpan < numRows) {
            let canMergeDown = true;
            for (let dc = 0; dc < colSpan; dc++) {
              if (hasH[r + rowSpan][c + dc] || visited[r + rowSpan][c + dc]) {
                canMergeDown = false;
                break;
              }
            }
            if (canMergeDown && c > 0 && !hasV[r + rowSpan][c]) canMergeDown = false;
            if (canMergeDown && c + colSpan < numCols && !hasV[r + rowSpan][c + colSpan]) canMergeDown = false;
            if (!canMergeDown) break;
            rowSpan++;
          }

          for (let dr = 0; dr < rowSpan; dr++) {
            for (let dc = 0; dc < colSpan; dc++) {
              visited[r + dr][c + dc] = 1;
            }
          }

          let minLeft = vCols[c];
          let maxRight = vCols[c + colSpan];
          if (rowSpan > 0) {
            let lMin = W, rMax = 0;
            for (let dr = 0; dr < rowSpan; dr++) {
              if (localVX[r + dr][c] < lMin) lMin = localVX[r + dr][c];
              if (localVX[r + dr][c + colSpan] > rMax) rMax = localVX[r + dr][c + colSpan];
            }
            if (lMin < rMax) { minLeft = lMin; maxRight = rMax; }
          }
          let minTop = hRows[r];
          let maxBot = hRows[r + rowSpan];
          if (colSpan > 0) {
            let tMin = H, bMax = 0;
            for (let dc = 0; dc < colSpan; dc++) {
              if (localHY[r][c + dc] < tMin) tMin = localHY[r][c + dc];
              if (localHY[r + rowSpan][c + dc] > bMax) bMax = localHY[r + rowSpan][c + dc];
            }
            if (tMin < bMax) { minTop = tMin; maxBot = bMax; }
          }

          const insetX = (maxRight - minLeft) >= 32 ? 4 : 2;
          const insetY = (maxBot - minTop) >= 32 ? 4 : 2;
          const cx = Math.max(0, minLeft + insetX);
          const cy = Math.max(0, minTop + insetY);
          const cw = Math.max(8, (maxRight - minLeft) - insetX * 2);
          const ch = Math.max(8, (maxBot - minTop) - insetY * 2);

          // Copy tightly at 1x & run 1x CC edge-border deletion + tight ink trim
          const scratchC = document.createElement('canvas');
          scratchC.width = cw;
          scratchC.height = ch;
          const scratchCtx = scratchC.getContext('2d');
          scratchCtx.fillStyle = '#ffffff';
          scratchCtx.fillRect(0, 0, cw, ch);
          scratchCtx.drawImage(cleanCanvas, cx, cy, cw, ch, 0, 0, cw, ch);
          const scImg = scratchCtx.getImageData(0, 0, cw, ch);
          const sd = scImg.data;

          // Step 1: Wipe fused outer 8px rim border bands & pale grey border halos (L-corners & dashed borders) when inner margin is white
          const vEdgeClear = Math.min(8, Math.floor(ch * 0.16));
          const hEdgeClear = Math.min(8, Math.floor(cw * 0.16));
          const cleanRowBorder = (ry, isTopEdge) => {
            let hits = 0;
            let isolatedHits = 0;
            const refY1 = isTopEdge ? Math.min(ch - 1, 9) : Math.max(0, ch - 10);
            const refY2 = isTopEdge ? Math.min(ch - 1, 12) : Math.max(0, ch - 13);
            let segStart = -1, lastIsoX = -1, isoCount = 0, gap = 0;
            const isoRanges = [];
            for (let rx = 0; rx < cw; rx++) {
              const hit =
                sd[(ry * cw + rx) * 4] < 215 ||
                (ry > 0 && sd[((ry - 1) * cw + rx) * 4] < 215) ||
                (ry + 1 < ch && sd[((ry + 1) * cw + rx) * 4] < 215);
              const isIso = hit && sd[(refY1 * cw + rx) * 4] >= 205 && sd[(refY2 * cw + rx) * 4] >= 205;
              if (hit) {
                hits++;
                if (isIso) {
                  isolatedHits++;
                  if (segStart === -1) segStart = rx;
                  lastIsoX = rx;
                  isoCount++;
                  gap = 0;
                } else if (segStart !== -1) {
                  gap++;
                  if (gap > 4) {
                    if ((lastIsoX - segStart + 1) >= 26 && isoCount >= 16) isoRanges.push([segStart, lastIsoX]);
                    segStart = -1; isoCount = 0; gap = 0;
                  }
                }
              } else if (segStart !== -1) {
                gap++;
                if (gap > 4) {
                  if ((lastIsoX - segStart + 1) >= 26 && isoCount >= 16) isoRanges.push([segStart, lastIsoX]);
                  segStart = -1; isoCount = 0; gap = 0;
                }
              }
            }
            if (segStart !== -1 && (lastIsoX - segStart + 1) >= 26 && isoCount >= 16) {
              isoRanges.push([segStart, lastIsoX]);
            }
            if ((hits >= cw * 0.22 && isolatedHits >= hits * 0.70) || hits >= cw * 0.62) {
              for (let rx = 0; rx < cw; rx++) { const k = (ry * cw + rx) * 4; sd[k] = 255; sd[k + 1] = 255; sd[k + 2] = 255; }
            } else {
              for (const [xA, xB] of isoRanges) {
                for (let rx = xA; rx <= xB; rx++) { const k = (ry * cw + rx) * 4; sd[k] = 255; sd[k + 1] = 255; sd[k + 2] = 255; }
              }
            }
          };
          for (let ry = 0; ry < vEdgeClear; ry++) {
            cleanRowBorder(ry, true);
            cleanRowBorder(ch - 1 - ry, false);
          }

          const cleanColBorder = (rx, isLeftEdge) => {
            let hits = 0;
            let isolatedHits = 0;
            const refX1 = isLeftEdge ? Math.min(cw - 1, 9) : Math.max(0, cw - 10);
            const refX2 = isLeftEdge ? Math.min(cw - 1, 12) : Math.max(0, cw - 13);
            let segStart = -1, lastIsoY = -1, isoCount = 0, gap = 0;
            const isoRanges = [];
            for (let ry = 0; ry < ch; ry++) {
              const hit =
                sd[(ry * cw + rx) * 4] < 215 ||
                (rx > 0 && sd[(ry * cw + (rx - 1)) * 4] < 215) ||
                (rx + 1 < cw && sd[(ry * cw + (rx + 1)) * 4] < 215);
              const isIso = hit && sd[(ry * cw + refX1) * 4] >= 205 && sd[(ry * cw + refX2) * 4] >= 205;
              if (hit) {
                hits++;
                if (isIso) {
                  isolatedHits++;
                  if (segStart === -1) segStart = ry;
                  lastIsoY = ry;
                  isoCount++;
                  gap = 0;
                } else if (segStart !== -1) {
                  gap++;
                  if (gap > 4) {
                    if ((lastIsoY - segStart + 1) >= 26 && isoCount >= 16) isoRanges.push([segStart, lastIsoY]);
                    segStart = -1; isoCount = 0; gap = 0;
                  }
                }
              } else if (segStart !== -1) {
                gap++;
                if (gap > 4) {
                  if ((lastIsoY - segStart + 1) >= 26 && isoCount >= 16) isoRanges.push([segStart, lastIsoY]);
                  segStart = -1; isoCount = 0; gap = 0;
                }
              }
            }
            if (segStart !== -1 && (lastIsoY - segStart + 1) >= 26 && isoCount >= 16) {
              isoRanges.push([segStart, lastIsoY]);
            }
            if ((hits >= ch * 0.22 && isolatedHits >= hits * 0.70) || hits >= ch * 0.62) {
              for (let ry = 0; ry < ch; ry++) { const k = (ry * cw + rx) * 4; sd[k] = 255; sd[k + 1] = 255; sd[k + 2] = 255; }
            } else {
              for (const [yA, yB] of isoRanges) {
                for (let ry = yA; ry <= yB; ry++) { const k = (ry * cw + rx) * 4; sd[k] = 255; sd[k + 1] = 255; sd[k + 2] = 255; }
              }
            }
          };
          for (let rx = 0; rx < hEdgeClear; rx++) {
            cleanColBorder(rx, true);
            cleanColBorder(cw - 1 - rx, false);
          }

          // Step 2: 1x 4-connected edge-border & outer-rim dust deletion inside outer 18px band
          const rimX = Math.min(18, Math.floor(cw * 0.32));
          const rimY = Math.min(18, Math.floor(ch * 0.32));
          const cellVis = new Uint8Array(cw * ch);
          const cellQ = [];
          const eraseCC = (pts) => {
            for (let p = 0; p < pts.length; p++) {
              const k = pts[p] * 4;
              sd[k] = 255; sd[k + 1] = 255; sd[k + 2] = 255;
            }
          };
          for (let sy = 0; sy < ch; sy++) {
            for (let sx = 0; sx < cw; sx++) {
              if (sx >= rimX && sx < cw - rimX && sy >= rimY && sy < ch - rimY) continue;
              const sIdx = sy * cw + sx;
              if (cellVis[sIdx] || sd[sIdx * 4] >= 205) continue;
              cellVis[sIdx] = 1;
              cellQ.length = 0;
              cellQ.push(sIdx);
              const pts = [];
              let ccMinX = sx, ccMaxX = sx, ccMinY = sy, ccMaxY = sy;
              let head = 0;
              while (head < cellQ.length) {
                const cur = cellQ[head++];
                pts.push(cur);
                const py = (cur / cw) | 0;
                const px = cur - py * cw;
                if (px < ccMinX) ccMinX = px;
                if (px > ccMaxX) ccMaxX = px;
                if (py < ccMinY) ccMinY = py;
                if (py > ccMaxY) ccMaxY = py;
                if (px > 0) { const ni = cur - 1; if (!cellVis[ni] && sd[ni * 4] < 205) { cellVis[ni] = 1; cellQ.push(ni); } }
                if (px + 1 < cw) { const ni = cur + 1; if (!cellVis[ni] && sd[ni * 4] < 205) { cellVis[ni] = 1; cellQ.push(ni); } }
                if (py > 0) { const ni = cur - cw; if (!cellVis[ni] && sd[ni * 4] < 205) { cellVis[ni] = 1; cellQ.push(ni); } }
                if (py + 1 < ch) { const ni = cur + cw; if (!cellVis[ni] && sd[ni * 4] < 205) { cellVis[ni] = 1; cellQ.push(ni); } }
              }
              const ccW = ccMaxX - ccMinX + 1;
              const ccH = ccMaxY - ccMinY + 1;
              const touchesEdgeRim = ccMinX <= 7 || ccMaxX >= cw - 8 || ccMinY <= 7 || ccMaxY >= ch - 8;
              const isVBorder = (ccMinX <= 7 || ccMaxX >= cw - 8) && ccW <= 18 && ccH >= Math.max(28, Math.round(ch * 0.38)) && ccH >= ccW * 3.5;
              const isHBorder = (ccMinY <= 7 || ccMaxY >= ch - 8) && ccH <= 18 && ccW >= Math.max(28, Math.round(cw * 0.38)) && ccW >= ccH * 3.5;
              const isThinEdgeSliverV = (ccMinX <= 16 || ccMaxX >= cw - 17) && ccW <= 7 && ccH >= 22 && ccH >= ccW * 4.2;
              const isThinEdgeSliverH = (ccMinY <= 16 || ccMaxY >= ch - 17) && ccH <= 7 && ccW >= 22 && ccW >= ccH * 4.2;
              const isEdgeDust = touchesEdgeRim && pts.length <= 5;
              if (isVBorder || isHBorder || isThinEdgeSliverV || isThinEdgeSliverH || isEdgeDust) {
                eraseCC(pts);
              }
            }
          }

          let darkPixels = 0;
          let inkMinX = cw, inkMaxX = -1, inkMinY = ch, inkMaxY = -1;
          for (let py = 0; py < ch; py++) {
            for (let px = 0; px < cw; px++) {
              if (sd[(py * cw + px) * 4] < 190) {
                darkPixels++;
                if (px < inkMinX) inkMinX = px;
                if (px > inkMaxX) inkMaxX = px;
                if (py < inkMinY) inkMinY = py;
                if (py > inkMaxY) inkMaxY = py;
              }
            }
          }
          const tw = inkMaxX >= inkMinX ? (inkMaxX - inkMinX + 1) : 0;
          const th = inkMaxY >= inkMinY ? (inkMaxY - inkMinY + 1) : 0;
          if (darkPixels < 14 || tw < 3 || th < 6) {
            mergedCells.push({ r, c, rowSpan, colSpan, empty: true });
            continue;
          }
          scratchCtx.putImageData(scImg, 0, 0);

          const upScale = (tw < 30 && th < 42) ? 1.25 : 1.0;
          const pad = 32;
          const dstW = Math.round(tw * upScale);
          const dstH = Math.round(th * upScale);
          cellC.width = dstW + pad * 2;
          cellC.height = dstH + pad * 2;
          cellCtx.fillStyle = '#ffffff';
          cellCtx.fillRect(0, 0, cellC.width, cellC.height);
          cellCtx.imageSmoothingEnabled = true;
          cellCtx.imageSmoothingQuality = 'high';
          cellCtx.drawImage(scratchC, inkMinX, inkMinY, tw, th, pad, pad, dstW, dstH);

          const isHeaderCell = r <= 1;
          const isShortSingleLine = th <= 56 && tw <= 260;
          const isNarrowMultiLineHeader = isHeaderCell && th > 56 && tw <= 360;

          mergedCells.push({
            r,
            c,
            rowSpan,
            colSpan,
            empty: false,
            isHeaderCell,
            isShortSingleLine,
            isNarrowMultiLineHeader,
            tw,
            th,
            b64: cellC.toDataURL('image/png').split(',')[1]
          });
        }
      }

      validTables.push({
        x0: tableLeftX,
        x1: tableRightX,
        y0: hRows[0],
        y1: hRows[hRows.length - 1],
        vCols,
        hRows,
        mergedCells
      });
    }

    // Stage E.5: Left-Margin White-Gutter Guard (when page has no bordered tables)
    if (validTables.length === 0) {
      const bandY0 = Math.round(H * 0.30);
      const bandY1 = Math.round(H * 0.72);
      const scanX0 = Math.round(W * 0.032);
      const scanX1 = Math.round(W * 0.145);
      let curWhiteStart = -1;
      let gutterStart = -1;
      for (let x = scanX0; x <= scanX1; x++) {
        let darkCount = 0;
        for (let y = bandY0; y <= bandY1; y += 2) {
          if (isDark(x, y)) darkCount++;
        }
        if (darkCount <= 12) {
          if (curWhiteStart === -1) curWhiteStart = x;
          if ((x - curWhiteStart + 1) >= 42 && curWhiteStart <= Math.round(W * 0.125)) {
            gutterStart = curWhiteStart;
          }
        } else {
          curWhiteStart = -1;
        }
      }
      if (gutterStart >= scanX0 && gutterStart <= Math.round(W * 0.125)) {
        cleanCtx.fillStyle = '#ffffff';
        cleanCtx.fillRect(0, bandY0, gutterStart, bandY1 - bandY0);
        cleanImg = cleanCtx.getImageData(0, 0, W, H);
        d = cleanImg.data;
      }
    }

    // Mask out tables on cleanCanvas BEFORE signature/full-page OCR
    if (validTables.length > 0) {
      cleanCtx.fillStyle = '#ffffff';
      for (const tbl of validTables) {
        cleanCtx.fillRect(
          Math.max(0, tbl.x0 - 4),
          Math.max(0, tbl.y0 - 4),
          Math.min(W, tbl.x1 - tbl.x0 + 8),
          Math.min(H, tbl.y1 - tbl.y0 + 8)
        );
      }
      // Refresh image buffer d after table masking
      cleanImg = cleanCtx.getImageData(0, 0, W, H);
      d = cleanImg.data;
    }

    // Stage F: Connected-Component Graphic Signature & Black-Stamp Detector (zero false positives on printed text!)
    let signatureRegionCrop = null;
    const lastTbl = validTables.length > 0 ? validTables[validTables.length - 1] : null;
    const sigRoiY0 = lastTbl ? Math.max(Math.round(H * 0.35), lastTbl.y1 + 10) : Math.round(H * 0.38);
    const sigRoiY1 = H - 20;
    const sigRoiX0 = Math.round(W * 0.45);
    const sigRoiX1 = W - 20;

    if (sigRoiY1 - sigRoiY0 > 90 && sigRoiX1 - sigRoiX0 > 120) {
      // Build 2x-downsampled grid over ROI for instant connected-component analysis
      const gw = Math.floor((sigRoiX1 - sigRoiX0) / 2);
      const gh = Math.floor((sigRoiY1 - sigRoiY0) / 2);
      const grid = new Uint8Array(gw * gh);
      const visitedCC = new Uint8Array(gw * gh);

      for (let gy = 0; gy < gh; gy++) {
        const py = sigRoiY0 + gy * 2;
        for (let gx = 0; gx < gw; gx++) {
          const px = sigRoiX0 + gx * 2;
          if (
            isDark(px, py) || isDark(px + 1, py) ||
            isDark(px, py + 1) || isDark(px + 1, py + 1)
          ) {
            grid[gy * gw + gx] = 1;
          }
        }
      }

      const largeComps = [];
      const q = new Int32Array(gw * gh);
      for (let i = 0; i < grid.length; i++) {
        if (!grid[i] || visitedCC[i]) continue;
        let qHead = 0, qTail = 0;
        q[qTail++] = i;
        visitedCC[i] = 1;
        let minGX = gw, maxGX = 0, minGY = gh, maxGY = 0;
        const pixels = [];

        while (qHead < qTail) {
          const cur = q[qHead++];
          pixels.push(cur);
          const cy = (cur / gw) | 0;
          const cx = cur - cy * gw;
          if (cx < minGX) minGX = cx;
          if (cx > maxGX) maxGX = cx;
          if (cy < minGY) minGY = cy;
          if (cy > maxGY) maxGY = cy;

          if (cx > 0 && grid[cur - 1] && !visitedCC[cur - 1]) { visitedCC[cur - 1] = 1; q[qTail++] = cur - 1; }
          if (cx + 1 < gw && grid[cur + 1] && !visitedCC[cur + 1]) { visitedCC[cur + 1] = 1; q[qTail++] = cur + 1; }
          if (cy > 0 && grid[cur - gw] && !visitedCC[cur - gw]) { visitedCC[cur - gw] = 1; q[qTail++] = cur - gw; }
          if (cy + 1 < gh && grid[cur + gw] && !visitedCC[cur + gw]) { visitedCC[cur + gw] = 1; q[qTail++] = cur + gw; }
        }

        const ccW = (maxGX - minGX + 1) * 2;
        const ccH = (maxGY - minGY + 1) * 2;
        // Printed uppercase bold Vietnamese letters at scale=3.0 are <=50px tall; signatures & stamps are >=74px tall (or wide loops >=155x52)
        if ((ccH >= 74 || (ccW >= 155 && ccH >= 52)) && pixels.length >= 45) {
          largeComps.push({
            x0: sigRoiX0 + minGX * 2,
            y0: sigRoiY0 + minGY * 2,
            x1: sigRoiX0 + maxGX * 2 + 2,
            y1: sigRoiY0 + maxGY * 2 + 2,
            pixels
          });
        }
      }

      if (largeComps.length > 0) {
        let gx0 = W, gy0 = H, gx1 = 0, gy1 = 0;
        for (const cc of largeComps) {
          if (cc.x0 < gx0) gx0 = cc.x0;
          if (cc.y0 < gy0) gy0 = cc.y0;
          if (cc.x1 > gx1) gx1 = cc.x1;
          if (cc.y1 > gy1) gy1 = cc.y1;

          // Erase ONLY the giant graphic CC pixels on cleanCanvas so underlying/nearby printed signer names stay readable for OCR
          for (const gIdx of cc.pixels) {
            const cgy = (gIdx / gw) | 0;
            const cgx = gIdx - cgy * gw;
            const px = sigRoiX0 + cgx * 2;
            const py = sigRoiY0 + cgy * 2;
            for (let dy = -1; dy <= 2; dy++) {
              for (let dx = -1; dx <= 2; dx++) {
                const tx = px + dx;
                const ty = py + dy;
                if (tx >= 0 && tx < W && ty >= 0 && ty < H) {
                  const k = (ty * W + tx) * 4;
                  d[k] = 255; d[k + 1] = 255; d[k + 2] = 255;
                }
              }
            }
          }
        }
        cleanCtx.putImageData(cleanImg, 0, 0);

        const isCircularSeal = (gx1 - gx0) >= 175 && (gy1 - gy0) >= 175;
        let cx, cy, cw, ch;
        if (isCircularSeal) {
          cx = Math.max(sigRoiX0, gx0 - 28);
          cy = Math.max(sigRoiY0, gy0 - 36);
          const xEnd = Math.min(W - 20, Math.max(gx1 + 145, Math.round(0.91 * W)));
          const yEnd = Math.min(H - 35, gy1 + 26);
          cw = xEnd - cx;
          ch = yEnd - cy;
        } else {
          const pad = 12;
          cx = Math.max(sigRoiX0, gx0 - pad);
          cy = Math.max(sigRoiY0, gy0 - pad);
          cw = Math.min(W - cx - 10, (gx1 - gx0) + pad * 2);
          ch = Math.min(H - cy - 10, (gy1 - gy0) + pad * 2);
        }

        if (cw >= 32 && ch >= 32) {
          if (isCircularSeal) {
            // Wipe overlapping stamp rings & broken overlapped name fragments cleanly while leaving "Nơi nhận:" on the left untouched
            cleanCtx.fillStyle = '#ffffff';
            cleanCtx.fillRect(cx, cy, cw, ch);
          }
          const tmpCropC = document.createElement('canvas');
          tmpCropC.width = cw;
          tmpCropC.height = ch;
          const tmpCropCtx = tmpCropC.getContext('2d');
          tmpCropCtx.fillStyle = '#ffffff';
          tmpCropCtx.fillRect(0, 0, cw, ch);
          tmpCropCtx.drawImage(rawCanvas, cx, cy, cw, ch, 0, 0, cw, ch);
          signatureRegionCrop = {
            x0: cx,
            x1: cx + cw,
            y0: cy,
            y1: cy + ch,
            b64: tmpCropC.toDataURL('image/png').split(',')[1],
            width: cw,
            height: ch
          };
        }
      } else {
        // Fallback for pure red circular stamps + faint signatures (e.g. Báo cáo 9 tháng p6 where Stage A stripped red ink)
        const redRoiX0 = Math.round(W * 0.48);
        const redRoiX1 = Math.round(W * 0.90);
        const redRoiY0 = Math.max(sigRoiY0, Math.round(H * 0.65));
        const redRoiY1 = H - 25;
        if (redRoiY1 - redRoiY0 > 95 && redRoiX1 - redRoiX0 > 120) {
          const redData = rawCtx.getImageData(redRoiX0, redRoiY0, redRoiX1 - redRoiX0, redRoiY1 - redRoiY0).data;
          const rw = redRoiX1 - redRoiX0;
          const rh = redRoiY1 - redRoiY0;
          let redCount = 0;
          let redMinX = rw, redMaxX = -1, redMinY = rh, redMaxY = -1;
          for (let ry = 0; ry < rh; ry += 2) {
            for (let rx = 0; rx < rw; rx += 2) {
              const k = (ry * rw + rx) * 4;
              const rr = redData[k], gg = redData[k + 1], bb = redData[k + 2];
              if (rr >= 110 && (rr - Math.max(gg, bb)) >= 26) {
                redCount++;
                if (rx < redMinX) redMinX = rx;
                if (rx > redMaxX) redMaxX = rx;
                if (ry < redMinY) redMinY = ry;
                if (ry > redMaxY) redMaxY = ry;
              }
            }
          }
          const spanW = redMaxX >= redMinX ? (redMaxX - redMinX + 1) : 0;
          const spanH = redMaxY >= redMinY ? (redMaxY - redMinY + 1) : 0;
          if (redCount >= 220 && spanW >= 95 && spanH >= 95 && spanW <= 650 && spanH <= 650) {
            const cx = Math.max(redRoiX0, (redRoiX0 + redMinX) - 24);
            const cy = Math.max(redRoiY0, (redRoiY0 + redMinY) - 18);
            const xEnd = Math.min(W - 20, (redRoiX0 + redMaxX) + 24);
            const yEnd = Math.min(H - 25, (redRoiY0 + redMaxY) + 18);
            const cw = xEnd - cx;
            const ch = yEnd - cy;
            if (cw >= 32 && ch >= 32) {
              const tmpCropC = document.createElement('canvas');
              tmpCropC.width = cw;
              tmpCropC.height = ch;
              const tmpCropCtx = tmpCropC.getContext('2d');
              tmpCropCtx.fillStyle = '#ffffff';
              tmpCropCtx.fillRect(0, 0, cw, ch);
              tmpCropCtx.drawImage(rawCanvas, cx, cy, cw, ch, 0, 0, cw, ch);
              signatureRegionCrop = {
                x0: cx,
                x1: cx + cw,
                y0: cy,
                y1: cy + ch,
                b64: tmpCropC.toDataURL('image/png').split(',')[1],
                width: cw,
                height: ch
              };
            }
          }
        }
      }
    }

    return {
      ok: true,
      dataUrl: cleanCanvas.toDataURL('image/png'),
      width: W,
      height: H,
      validTables,
      signatureRegionCrop
    };
  } catch (err) {
    return { ok: false, error: err ? (err.message || String(err)) : 'Unknown render error' };
  }
};
</script>
</body>
</html>`;

  fs.writeFileSync(tempHtmlPath, html, 'utf-8');

  const win = new BrowserWindow({
    show: false,
    width: 1200,
    height: 1600,
    webPreferences: {
      offscreen: true,
      contextIsolation: false,
      nodeIntegration: false,
      webSecurity: false
    }
  });

  await win.loadFile(tempHtmlPath);
  cachedPdfRenderSession = {
    win,
    tempHtmlPath,
    hash,
    timer: setTimeout(closeCachedPdfRenderSession, 15000)
  };
  return win;
}

async function renderPdfPageToPngWithElectron(pdfBuffer, pageNum = 1, scale = 3.0) {
  const win = await getOrCreatePdfRenderWindow(pdfBuffer);
  const res = await win.webContents.executeJavaScript(`window.renderPageNumber(${pageNum}, ${scale})`);
  if (!res || !res.ok || !res.dataUrl) {
    throw new Error(res && res.error ? res.error : 'Failed to rasterize PDF page');
  }
  const base64Data = res.dataUrl.replace(/^data:image\/png;base64,/, '');
  return {
    pngBuffer: Buffer.from(base64Data, 'base64'),
    width: res.width,
    height: res.height,
    validTables: res.validTables || [],
    signatureRegionCrop: res.signatureRegionCrop || null
  };
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1260,
    height: 840,
    minWidth: 980,
    minHeight: 680,
    title: `PrivateDoc Studio Pro v${app.getVersion()} — 100% Offline PDF ⇄ Word, OCR & Privacy Suite`,
    backgroundColor: '#0b0f19',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  // Enforce Zero-Cloud Air-Gap Firewall: block any accidental external HTTP/HTTPS requests
  session.defaultSession.webRequest.onBeforeRequest((details, callback) => {
    const url = details.url || '';
    if (
      url.startsWith('file://') ||
      url.startsWith('data:') ||
      url.startsWith('blob:') ||
      url.startsWith('devtools://') ||
      url.startsWith('chrome-extension://')
    ) {
      callback({ cancel: false });
    } else {
      blockedOutboundRequests++;
      callback({ cancel: true });
    }
  });

  mainWindow.loadFile(path.join(__dirname, 'ui', 'index.html'));
}

app.whenReady().then(() => {
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', async () => {
  closeCachedPdfRenderSession();
  await docEngine.shutdownOcrWorker();
  if (process.platform !== 'darwin') app.quit();
});

// ==================== IPC HANDLERS ====================

// 1. Open Native File Dialog (Now supports PDF, Word .docx, and Scanned Images .png/.jpg/.jpeg/.webp/.bmp)
ipcMain.handle('dialog:selectFiles', async (_event, options = {}) => {
  const filters = [];
  if (options.type === 'pdf') {
    filters.push({ name: 'PDF Documents (*.pdf)', extensions: ['pdf'] });
  } else if (options.type === 'docx') {
    filters.push({ name: 'Word Documents (*.docx)', extensions: ['docx'] });
  } else {
    filters.push({
      name: 'Tài liệu PDF, Word & Ảnh Scan OCR (*.pdf, *.docx, *.png, *.jpg, *.jpeg, *.webp, *.bmp)',
      extensions: ['pdf', 'docx', 'png', 'jpg', 'jpeg', 'webp', 'bmp']
    });
  }

  const result = await dialog.showOpenDialog(mainWindow, {
    title: options.title || 'Chọn tài liệu PDF, Word hoặc Ảnh Scan cần xử lý Offline',
    properties: ['openFile', 'multiSelections'],
    filters
  });

  if (result.canceled) return [];
  return result.filePaths.map(fp => {
    const stat = fs.statSync(fp);
    return {
      path: fp,
      name: path.basename(fp),
      ext: path.extname(fp).toLowerCase(),
      size: stat.size,
      dir: path.dirname(fp)
    };
  });
});

// 2. Get File Info for Drag & Drop paths
ipcMain.handle('files:inspect', async (_event, filePaths = []) => {
  const inspected = [];
  for (const fp of filePaths) {
    if (fp && fs.existsSync(fp)) {
      const stat = fs.statSync(fp);
      if (stat.isFile()) {
        inspected.push({
          path: fp,
          name: path.basename(fp),
          ext: path.extname(fp).toLowerCase(),
          size: stat.size,
          dir: path.dirname(fp)
        });
      }
    }
  }
  return inspected;
});

// 3. Select Custom Output Folder
ipcMain.handle('dialog:selectOutputDir', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Chọn thư mục lưu file đầu ra',
    properties: ['openDirectory', 'createDirectory']
  });
  if (result.canceled || !result.filePaths.length) return null;
  return result.filePaths[0];
});

// 4. Open file or folder in Windows Explorer
ipcMain.handle('shell:showItemInFolder', async (_event, targetPath) => {
  if (targetPath && fs.existsSync(targetPath)) {
    shell.showItemInFolder(targetPath);
    return true;
  }
  return false;
});

ipcMain.handle('shell:openPath', async (_event, targetPath) => {
  if (targetPath && fs.existsSync(targetPath)) {
    await shell.openPath(targetPath);
    return true;
  }
  return false;
});

// 5. Batch Convert PDF <-> Word & Scanned PDF/Image OCR
ipcMain.handle('engine:batchConvert', async (event, payload) => {
  cancelRequested = false;
  const { files, mode, ocrMode = 'auto', ocrLang = 'vie', outputDir, scrubMetadata, watermarkText } = payload;
  const results = [];
  const imageExts = ['.png', '.jpg', '.jpeg', '.webp', '.bmp'];
  const licenseState = getCurrentLicense();

  for (let i = 0; i < files.length; i++) {
    if (cancelRequested) {
      results.push({
        fileName: files[i].name,
        inputPath: files[i].path,
        success: false,
        cancelled: true,
        error: 'CANCELLED'
      });
      break;
    }

    const file = files[i];
    const baseName = path.basename(file.path, path.extname(file.path));
    const targetDir = outputDir || path.dirname(file.path);
    const ext = path.extname(file.path).toLowerCase();

    if (!licenseState.isPro && imageExts.includes(ext)) {
      results.push({
        fileName: file.name,
        inputPath: file.path,
        success: false,
        requiresPro: true,
        feature: 'image-ocr',
        error: 'PRO_REQUIRED_IMAGE_OCR'
      });
      continue;
    }

    if (!licenseState.isPro && watermarkText) {
      results.push({
        fileName: file.name,
        inputPath: file.path,
        success: false,
        requiresPro: true,
        feature: 'watermark',
        error: 'PRO_REQUIRED_WATERMARK'
      });
      continue;
    }

    event.sender.send('engine:progress', {
      current: i + 1,
      total: files.length,
      percent: Math.round((i / Math.max(1, files.length)) * 100),
      fileName: file.name,
      status: 'processing'
    });

    try {
      let res;

      const commonOptions = {
        scrubMetadata,
        watermarkText,
        ocrMode,
        ocrLang,
        maxOcrPages: licenseState.isPro ? null : licenseManager.FREE_OCR_PAGE_LIMIT,
        isCancelled: () => cancelRequested,
        renderPdfPageToPng: renderPdfPageToPngWithElectron,
        onProgress: (p) => {
          const frac = p && p.numPages ? (p.pageNum - 1) / Math.max(1, p.numPages) : 0.5;
          event.sender.send('engine:progress', {
            current: i + 1,
            total: files.length,
            percent: Math.min(99, Math.round(((i + frac) / Math.max(1, files.length)) * 100)),
            pageNum: p && p.pageNum,
            numPages: p && p.numPages,
            fileName: `${file.name} (${p.pageNum}/${p.numPages})`,
            status: 'ocr'
          });
        }
      };

      if (imageExts.includes(ext)) {
        const outExt = mode === 'word-to-pdf' ? '.pdf' : '.docx';
        const outPath = path.join(targetDir, `${baseName}_OCR${outExt}`);
        res = await docEngine.convertImageWithOcr(
          file.path,
          outPath,
          commonOptions,
          renderHtmlToPdfWithElectron
        );
      } else if (mode === 'pdf-to-word' || (mode === 'auto' && ext === '.pdf')) {
        const outPath = path.join(targetDir, `${baseName}_Converted.docx`);
        res = await docEngine.convertPdfToDocx(file.path, outPath, commonOptions);
      } else if (mode === 'word-to-pdf' || (mode === 'auto' && ext === '.docx')) {
        const outPath = path.join(targetDir, `${baseName}_Converted.pdf`);
        res = await docEngine.convertDocxToPdf(
          file.path,
          outPath,
          commonOptions,
          renderHtmlToPdfWithElectron
        );
      } else {
        throw new Error(`File ${file.name} không khớp với chế độ chuyển đổi.`);
      }

      results.push({
        fileName: file.name,
        inputPath: file.path,
        ...res
      });
    } catch (err) {
      const isCancelled = err && err.message === 'CANCELLED';
      results.push({
        fileName: file.name,
        inputPath: file.path,
        success: false,
        cancelled: isCancelled,
        error: err.message
      });
      if (isCancelled) break;
    }
  }

  return results;
});

// 6. Smart Redaction + Metadata Scrubber (Supports digital PDF with True Flattening, Scanned PDF via OCR, and Word)
ipcMain.handle('engine:privacyProcess', async (event, payload) => {
  cancelRequested = false;
  const { files, action, redactionConfig, outputDir } = payload;
  const licenseState = getCurrentLicense();

  if (action === 'redact' && !licenseState.isPro) {
    return (files || []).map(file => ({
      fileName: file.name,
      inputPath: file.path,
      success: false,
      requiresPro: true,
      feature: 'redaction',
      error: 'PRO_REQUIRED_REDACTION'
    }));
  }

  const results = [];

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    if (cancelRequested) {
      results.push({ fileName: file.name, success: false, cancelled: true, error: 'CANCELLED' });
      break;
    }

    event.sender.send('engine:progress', {
      current: i + 1,
      total: files.length,
      percent: Math.round((i / Math.max(1, files.length)) * 100),
      fileName: file.name,
      status: 'processing'
    });

    const ext = path.extname(file.path);
    const baseName = path.basename(file.path, ext);
    const targetDir = outputDir || path.dirname(file.path);

    try {
      if (action === 'redact') {
        const outPath = path.join(targetDir, `${baseName}_Redacted${ext}`);
        const res = await docEngine.redactSensitiveDocument(file.path, outPath, redactionConfig, {
          renderPdfPageToPng: renderPdfPageToPngWithElectron,
          rasterizePdfPageToPng: rasterizePdfPageForRedaction,
          isCancelled: () => cancelRequested
        });
        results.push({ fileName: file.name, ...res });
      } else if (action === 'scrub-metadata') {
        const outPath = path.join(targetDir, `${baseName}_CleanMeta${ext}`);
        const res = await docEngine.scrubDocumentMetadata(file.path, outPath);
        results.push({ fileName: file.name, ...res });
      }
    } catch (err) {
      const isCancelled = err && err.message === 'CANCELLED';
      results.push({
        fileName: file.name,
        success: false,
        cancelled: isCancelled,
        error: err.message
      });
      if (isCancelled) break;
    }
  }

  return results;
});

// 7. Watermark & Security
ipcMain.handle('engine:applyWatermark', async (event, payload) => {
  cancelRequested = false;
  const { files, watermarkText, opacity, fontSize, scrubMetadata, outputDir } = payload;
  const licenseState = getCurrentLicense();

  if (!licenseState.isPro) {
    return (files || []).map(file => ({
      fileName: file.name,
      inputPath: file.path,
      success: false,
      requiresPro: true,
      feature: 'watermark',
      error: 'PRO_REQUIRED_WATERMARK'
    }));
  }

  const results = [];

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    if (cancelRequested) {
      results.push({ fileName: file.name, success: false, cancelled: true, error: 'CANCELLED' });
      break;
    }

    event.sender.send('engine:progress', {
      current: i + 1,
      total: files.length,
      percent: Math.round((i / Math.max(1, files.length)) * 100),
      fileName: file.name,
      status: 'processing'
    });

    const ext = path.extname(file.path);
    const baseName = path.basename(file.path, ext);
    const targetDir = outputDir || path.dirname(file.path);
    const outPath = path.join(targetDir, `${baseName}_Protected.pdf`);

    try {
      const res = await docEngine.watermarkPdfFile(file.path, outPath, watermarkText, {
        opacity,
        fontSize,
        scrubMetadata
      });
      results.push({ fileName: file.name, ...res });
    } catch (err) {
      results.push({ fileName: file.name, success: false, error: err.message });
    }
  }

  return results;
});

// 8. PDF Organizer: Merge, Split, Compress
ipcMain.handle('engine:organizePdf', async (event, payload) => {
  cancelRequested = false;
  const { files, operation, pageRanges, outputDir } = payload;
  if (!files || !files.length) throw new Error('Chưa có file PDF nào được chọn.');

  const firstDir = outputDir || path.dirname(files[0].path);

  if (operation === 'merge') {
    event.sender.send('engine:progress', {
      current: 1,
      total: 1,
      percent: 50,
      fileName: `${files.length} files`,
      status: 'processing'
    });
    const outPath = path.join(firstDir, `Merged_Document_${Date.now().toString().slice(-4)}.pdf`);
    const res = await docEngine.mergePdfFiles(files.map(f => f.path), outPath);
    return [{ fileName: `${files.length} files merged`, ...res }];
  }

  const results = [];
  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    if (cancelRequested) {
      results.push({ fileName: file.name, success: false, cancelled: true, error: 'CANCELLED' });
      break;
    }

    event.sender.send('engine:progress', {
      current: i + 1,
      total: files.length,
      percent: Math.round((i / Math.max(1, files.length)) * 100),
      fileName: file.name,
      status: 'processing'
    });

    const baseName = path.basename(file.path, '.pdf');
    const targetDir = outputDir || path.dirname(file.path);
    try {
      if (operation === 'split') {
        const outPath = path.join(targetDir, `${baseName}_Pages_${(pageRanges || 'All').replace(/[^a-zA-Z0-9_-]/g, '_')}.pdf`);
        const res = await docEngine.splitPdfFile(file.path, outPath, pageRanges);
        results.push({ fileName: file.name, ...res });
      } else if (operation === 'compress') {
        const outPath = path.join(targetDir, `${baseName}_Optimized.pdf`);
        const res = await docEngine.optimizeAndCompressPdf(file.path, outPath);
        results.push({ fileName: file.name, ...res });
      }
    } catch (err) {
      results.push({ fileName: file.name, success: false, error: err.message });
    }
  }
  return results;
});

ipcMain.handle('engine:cancel', async () => {
  cancelRequested = true;
  return true;
});

ipcMain.handle('app:getInfo', async () => {
  return {
    version: app.getVersion(),
    name: app.getName()
  };
});

// 9. Generate Sample Test Documents (Vietnamese Contract PDF, Scanned Image for OCR & Word)
ipcMain.handle('demo:generateSampleFiles', async () => {
  const sampleDir = path.join(app.getPath('documents'), 'PrivateDoc_Samples');
  if (!fs.existsSync(sampleDir)) {
    fs.mkdirSync(sampleDir, { recursive: true });
  }

  const sampleDocxPath = path.join(sampleDir, 'Hop_Dong_NDA_Mat_Mau.docx');
  const samplePdfPath = path.join(sampleDir, 'Bao_Cao_Tai_Chinh_Noi_Bo_Mau.pdf');
  const sampleScanPngPath = path.join(sampleDir, 'Anh_Chup_Scan_Hop_Dong_OCR_Mau.png');

  const { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType } = require('docx');
  const doc = new Document({
    creator: 'Nguyen Van A - Giám Đốc Tài Chính',
    title: 'Hợp Đồng Bảo Mật & Thỏa Thuận Mức Lương 2026',
    description: 'Tài liệu mật nội bộ doanh nghiệp',
    sections: [
      {
        children: [
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [new TextRun({ text: 'HỢP ĐỒNG BẢO MẬT THÔNG TIN (NDA) & PHỤ LỤC LƯƠNG', bold: true, size: 32, font: 'Segoe UI' })]
          }),
          new Paragraph({
            spacing: { after: 160 },
            children: [
              new TextRun({
                text: 'Mã hợp đồng: NDA-2026/VIP-09  |  Phân loại: TÀI LIỆU MẬT (STRICTLY CONFIDENTIAL)',
                bold: true,
                size: 22,
                font: 'Segoe UI'
              })
            ]
          }),
          new Paragraph({
            spacing: { after: 140 },
            children: [
              new TextRun({
                text: 'Bên A (Doanh nghiệp): CÔNG TY CỔ PHẦN CÔNG NGHỆ ALPHA VIỆT NAM. Đại diện: Ông Trần Minh Quân.',
                size: 22,
                font: 'Segoe UI'
              })
            ]
          }),
          new Paragraph({
            spacing: { after: 140 },
            children: [
              new TextRun({
                text: 'Bên B (Nhân sự cấp cao): Bà Lê Hoàng Bảo Ngọc | Số CCCD: 079195012345 | Điện thoại: 0912345678 | Email: baongoc.cfo@alphatech.vn | STK: 19034567891234.',
                size: 22,
                font: 'Segoe UI'
              })
            ]
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Hạng mục', bold: true })] })] }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Chi tiết cam kết', bold: true })] })] }),
                  new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: 'Giá trị / Mức phạt', bold: true })] })] })
                ]
              }),
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph('Lương Gross & Thưởng Cổ Phần')] }),
                  new TableCell({ children: [new Paragraph('Thanh toán qua tài khoản cá nhân hàng tháng')] }),
                  new TableCell({ children: [new Paragraph('85.000.000 VNĐ / tháng')] })
                ]
              }),
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph('Cam kết bảo mật dữ liệu')] }),
                  new TableCell({ children: [new Paragraph('Không tải tài liệu công ty lên các trang web chuyển đổi PDF online')] }),
                  new TableCell({ children: [new Paragraph('Bồi thường 500.000.000 VNĐ')] })
                ]
              })
            ]
          })
        ]
      }
    ]
  });

  const docxBuffer = await Packer.toBuffer(doc);
  fs.writeFileSync(sampleDocxPath, docxBuffer);

  await docEngine.convertDocxToPdf(sampleDocxPath, samplePdfPath, { scrubMetadata: false }, renderHtmlToPdfWithElectron);

  // Also rasterize the PDF into a sample Scanned Image PNG so user can test Vietnamese Offline OCR immediately!
  const pdfBuf = fs.readFileSync(samplePdfPath);
  const pngInfo = await renderPdfPageToPngWithElectron(pdfBuf, 1, 2.0);
  if (pngInfo && pngInfo.pngBuffer) {
    fs.writeFileSync(sampleScanPngPath, pngInfo.pngBuffer);
  }

  const files = [samplePdfPath, sampleDocxPath, sampleScanPngPath]
    .filter(fp => fs.existsSync(fp))
    .map(fp => {
      const stat = fs.statSync(fp);
      return {
        path: fp,
        name: path.basename(fp),
        ext: path.extname(fp).toLowerCase(),
        size: stat.size,
        dir: path.dirname(fp)
      };
    });

  return {
    sampleDir,
    files
  };
});

// 10. Security & Air-Gap Telemetry Status
ipcMain.handle('security:getStatus', async () => {
  return {
    airGapActive: true,
    outboundRequestsAllowed: 0,
    blockedOutboundRequests,
    engineLocation: 'Local CPU / Offline OCR (VIE+ENG)',
    tempDataPolicy: 'Auto-wipe on exit'
  };
});

// 11. Offline Ed25519 License Management
ipcMain.handle('license:getStatus', async () => {
  return {
    ...getCurrentLicense(),
    freeOcrPageLimit: licenseManager.FREE_OCR_PAGE_LIMIT,
    purchaseUrl: licenseManager.PURCHASE_URL
  };
});

ipcMain.handle('license:activate', async (_event, key) => {
  const res = licenseManager.activateLicenseKey(key, getLicenseStoragePath());
  return {
    ...res,
    freeOcrPageLimit: licenseManager.FREE_OCR_PAGE_LIMIT,
    purchaseUrl: licenseManager.PURCHASE_URL
  };
});

ipcMain.handle('license:deactivate', async () => {
  const res = licenseManager.deactivateLicense(getLicenseStoragePath());
  return {
    ...res,
    freeOcrPageLimit: licenseManager.FREE_OCR_PAGE_LIMIT,
    purchaseUrl: licenseManager.PURCHASE_URL
  };
});

ipcMain.handle('license:openPurchasePage', async () => {
  if (/^https:\/\//i.test(licenseManager.PURCHASE_URL)) {
    await shell.openExternal(licenseManager.PURCHASE_URL);
    return { opened: true, url: licenseManager.PURCHASE_URL };
  }
  return { opened: false };
});
