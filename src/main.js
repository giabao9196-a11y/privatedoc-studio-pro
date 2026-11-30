const { app, BrowserWindow, ipcMain, dialog, shell, session } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const docEngine = require('./engine/docEngine');

let mainWindow = null;
let blockedOutboundRequests = 0;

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

        return { ok: true };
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
    if (useZeroPageMargins) {
      const res = await printWin.webContents.executeJavaScript('window.__renderDocxPreview && window.__renderDocxPreview()');
      if (!res || !res.ok) {
        throw new Error(res && res.error ? res.error : 'docx-preview failed');
      }
    }
    const pdfData = await printWin.webContents.printToPDF({
      printBackground: true,
      pageSize: 'A4',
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

/**
 * Render a specific PDF page to a high-DPI PNG buffer using an offscreen Electron BrowserWindow + pdf.js canvas
 * Enables 100% Offline OCR on scanned PDFs without any external Poppler/Ghostscript dependencies!
 */
async function renderPdfPageToPngWithElectron(pdfBuffer, pageNum = 1, scale = 2.0) {
  let pdfjsBuildDir = path.dirname(require.resolve('pdfjs-dist/legacy/build/pdf.js'));
  if (pdfjsBuildDir.includes('app.asar') && !pdfjsBuildDir.includes('app.asar.unpacked')) {
    pdfjsBuildDir = pdfjsBuildDir.replace('app.asar', 'app.asar.unpacked');
  }
  const pdfJsFileUrl = 'file:///' + path.join(pdfjsBuildDir, 'pdf.js').replace(/\\/g, '/');
  const pdfWorkerFileUrl = 'file:///' + path.join(pdfjsBuildDir, 'pdf.worker.js').replace(/\\/g, '/');

  const tempHtmlPath = path.join(os.tmpdir(), `pds_ocr_page_${Date.now()}_${Math.random().toString(36).slice(2)}.html`);

  const b64Pdf = pdfBuffer.toString('base64');
  const html = `<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="margin:0;padding:0;background:#fff;">
<canvas id="the-canvas"></canvas>
<script src="${pdfJsFileUrl}"></script>
<script>
window.renderPageNow = async function() {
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
    await page.render({ canvasContext: context, viewport }).promise;

    const W = canvas.width;
    const H = canvas.height;
    const imgObj = context.getImageData(0, 0, W, H);
    const imgData = imgObj.data;
    const isDark = (x, y) => {
      if (x < 0 || x >= W || y < 0 || y >= H) return false;
      const idx = (y * W + x) * 4;
      return (imgData[idx] + imgData[idx+1] + imgData[idx+2]) / 3 < 195;
    };

    // 1. Detect vertical table borders (length >= 135px, tolerance +-2px for slight scan skew)
    const rawVSegs = [];
    for (let x = 25; x < W - 25; x++) {
      let curStart = -1;
      for (let y = 30; y < H - 25; y++) {
        const hit = isDark(x, y) || isDark(x-1, y) || isDark(x+1, y) || isDark(x-2, y) || isDark(x+2, y);
        if (hit) {
          if (curStart === -1) curStart = y;
        } else {
          if (curStart !== -1) {
            const len = y - curStart;
            if (len >= 135) rawVSegs.push({ x, y0: curStart, y1: y, len });
            curStart = -1;
          }
        }
      }
      if (curStart !== -1 && (H - 25 - curStart) >= 135) {
        rawVSegs.push({ x, y0: curStart, y1: H - 25, len: H - 25 - curStart });
      }
    }

    const vSegs = [];
    for (const seg of rawVSegs) {
      const last = vSegs.find(s => Math.abs(s.x - seg.x) <= 22 && Math.max(s.y0, seg.y0) < Math.min(s.y1, seg.y1));
      if (!last) {
        vSegs.push({ ...seg });
      } else if (seg.len > last.len) {
        last.x = seg.x;
        last.y0 = Math.min(last.y0, seg.y0);
        last.y1 = Math.max(last.y1, seg.y1);
        last.len = last.y1 - last.y0;
      }
    }

    // Group vertical lines into distinct Table Blocks by Y overlap
    const tableBlocks = [];
    const sortedByY = [...vSegs].sort((a, b) => a.y0 - b.y0);
    for (const seg of sortedByY) {
      let blk = tableBlocks.find(b => Math.max(b.y0, seg.y0) - Math.min(b.y1, seg.y1) < 20);
      if (!blk) {
        tableBlocks.push({ y0: seg.y0, y1: seg.y1, vCols: [seg.x] });
      } else {
        blk.y0 = Math.min(blk.y0, seg.y0);
        blk.y1 = Math.max(blk.y1, seg.y1);
        if (!blk.vCols.some(cx => Math.abs(cx - seg.x) <= 22)) {
          blk.vCols.push(seg.x);
        }
      }
    }

    const validTables = [];
    for (const blk of tableBlocks) {
      blk.vCols.sort((a, b) => a - b);
      if (blk.vCols.length < 3) continue;
      const leftX = blk.vCols[0];
      const rightX = blk.vCols[blk.vCols.length - 1];
      const spanW = rightX - leftX;
      if (spanW < W * 0.42) continue;

      const hRows = [];
      for (let y = Math.max(20, blk.y0 - 20); y <= Math.min(H - 20, blk.y1 + 20); y++) {
        let run = 0, totalLongRuns = 0;
        for (let x = leftX; x <= rightX; x++) {
          const hit = isDark(x, y) || isDark(x, y-1) || isDark(x, y+1) || isDark(x, y-2) || isDark(x, y+2) || isDark(x, y-3) || isDark(x, y+3);
          if (hit) {
            run++;
          } else {
            if (run >= 105) totalLongRuns += run;
            run = 0;
          }
        }
        if (run >= 105) totalLongRuns += run;
        const coverage = totalLongRuns / spanW;
        if (coverage >= 0.40) {
          if (!hRows.length || y - hRows[hRows.length - 1].y > 22) {
            hRows.push({ y, coverage: Math.round(coverage * 100) });
          } else if (coverage * 100 > hRows[hRows.length - 1].coverage) {
            hRows[hRows.length - 1] = { y, coverage: Math.round(coverage * 100) };
          }
        }
      }

      if (hRows.length >= 2) {
        validTables.push({
          y0: hRows[0].y,
          y1: hRows[hRows.length - 1].y,
          vCols: blk.vCols,
          hRows: hRows.map(r => r.y)
        });
      }
    }

    // 2. Erase ONLY pure line pixels along detected vertical/horizontal table borders
    // Protect text letters that touch/approach the border by checking if pixels immediately outside the line (+-4..6px) are also dark!
    for (const tbl of validTables) {
      const topY = tbl.y0;
      const botY = tbl.y1;
      const leftX = tbl.vCols[0];
      const rightX = tbl.vCols[tbl.vCols.length - 1];

      for (const vx of tbl.vCols) {
        for (let y = Math.max(2, topY - 4); y <= Math.min(H - 3, botY + 4); y++) {
          const hasTextLeft = isDark(vx - 5, y) || isDark(vx - 6, y);
          const hasTextRight = isDark(vx + 5, y) || isDark(vx + 6, y);
          if (hasTextLeft || hasTextRight) continue;
          for (let dx = -2; dx <= 2; dx++) {
            const px = vx + dx;
            if (px >= 0 && px < W) {
              const idx = (y * W + px) * 4;
              imgData[idx] = 255;
              imgData[idx+1] = 255;
              imgData[idx+2] = 255;
            }
          }
        }
      }

      for (const hy of tbl.hRows) {
        for (let x = Math.max(2, leftX - 4); x <= Math.min(W - 3, rightX + 4); x++) {
          const hasTextAbove = isDark(x, hy - 5) || isDark(x, hy - 6);
          const hasTextBelow = isDark(x, hy + 5) || isDark(x, hy + 6);
          if (hasTextAbove || hasTextBelow) continue;
          for (let dy = -2; dy <= 2; dy++) {
            const py = hy + dy;
            if (py >= 0 && py < H) {
              const idx = (py * W + x) * 4;
              imgData[idx] = 255;
              imgData[idx+1] = 255;
              imgData[idx+2] = 255;
            }
          }
        }
      }
    }

    // 3. Erase isolated scan dust/speckles (< 4x4 dark blobs surrounded by white background) so Tesseract doesn't output random 'Ñ', '~', '['!
    for (let y = 4; y < H - 4; y += 2) {
      for (let x = 4; x < W - 4; x += 2) {
        if (!isDark(x, y)) continue;
        // Check perimeter of 9x9 box around (x, y)
        let borderDark = false;
        for (let d = -4; d <= 4; d += 2) {
          if (isDark(x + d, y - 4) || isDark(x + d, y + 4) || isDark(x - 4, y + d) || isDark(x + 4, y + d)) {
            borderDark = true;
            break;
          }
        }
        if (!borderDark) {
          for (let dy = -3; dy <= 3; dy++) {
            for (let dx = -3; dx <= 3; dx++) {
              const idx = ((y + dy) * W + (x + dx)) * 4;
              imgData[idx] = 255;
              imgData[idx+1] = 255;
              imgData[idx+2] = 255;
            }
          }
        }
      }
    }

    context.putImageData(imgObj, 0, 0);

    return {
      ok: true,
      dataUrl: canvas.toDataURL('image/png'),
      width: W,
      height: H,
      validTables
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

  try {
    await win.loadFile(tempHtmlPath);
    const res = await win.webContents.executeJavaScript('window.renderPageNow()');
    if (!res || !res.ok || !res.dataUrl) {
      throw new Error(res && res.error ? res.error : 'Failed to rasterize PDF page');
    }
    const base64Data = res.dataUrl.replace(/^data:image\/png;base64,/, '');
    return {
      pngBuffer: Buffer.from(base64Data, 'base64'),
      width: res.width,
      height: res.height,
      validTables: res.validTables || []
    };
  } finally {
    if (!win.isDestroyed()) win.destroy();
    try { if (fs.existsSync(tempHtmlPath)) fs.unlinkSync(tempHtmlPath); } catch (e) {}
  }
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1260,
    height: 840,
    minWidth: 980,
    minHeight: 680,
    title: 'PrivateDoc Studio Pro v2.0 — 100% Offline PDF ⇄ Word, OCR & Privacy Suite',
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
  const { files, mode, ocrMode = 'auto', ocrLang = 'vie+eng', outputDir, scrubMetadata, watermarkText } = payload;
  const results = [];
  const imageExts = ['.png', '.jpg', '.jpeg', '.webp', '.bmp'];

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    const baseName = path.basename(file.path, path.extname(file.path));
    const targetDir = outputDir || path.dirname(file.path);

    event.sender.send('engine:progress', {
      current: i + 1,
      total: files.length,
      fileName: file.name,
      status: 'processing'
    });

    try {
      const ext = path.extname(file.path).toLowerCase();
      let res;

      const commonOptions = {
        scrubMetadata,
        watermarkText,
        ocrMode,
        ocrLang,
        renderPdfPageToPng: renderPdfPageToPngWithElectron,
        onProgress: (p) => {
          event.sender.send('engine:progress', {
            current: i + 1,
            total: files.length,
            fileName: `${file.name} (${p.message || 'OCR'})`,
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
      results.push({
        fileName: file.name,
        inputPath: file.path,
        success: false,
        error: err.message
      });
    }
  }

  return results;
});

// 6. Smart Redaction + Metadata Scrubber (Supports digital PDF, Scanned PDF via OCR, and Word)
ipcMain.handle('engine:privacyProcess', async (_event, payload) => {
  const { files, action, redactionConfig, outputDir } = payload;
  const results = [];

  for (const file of files) {
    const ext = path.extname(file.path);
    const baseName = path.basename(file.path, ext);
    const targetDir = outputDir || path.dirname(file.path);

    try {
      if (action === 'redact') {
        const outPath = path.join(targetDir, `${baseName}_Redacted${ext}`);
        const res = await docEngine.redactSensitiveDocument(file.path, outPath, redactionConfig, {
          renderPdfPageToPng: renderPdfPageToPngWithElectron
        });
        results.push({ fileName: file.name, ...res });
      } else if (action === 'scrub-metadata') {
        const outPath = path.join(targetDir, `${baseName}_CleanMeta${ext}`);
        const res = await docEngine.scrubDocumentMetadata(file.path, outPath);
        results.push({ fileName: file.name, ...res });
      }
    } catch (err) {
      results.push({
        fileName: file.name,
        success: false,
        error: err.message
      });
    }
  }

  return results;
});

// 7. Watermark & Security
ipcMain.handle('engine:applyWatermark', async (_event, payload) => {
  const { files, watermarkText, opacity, fontSize, scrubMetadata, outputDir } = payload;
  const results = [];

  for (const file of files) {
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
ipcMain.handle('engine:organizePdf', async (_event, payload) => {
  const { files, operation, pageRanges, outputDir } = payload;
  if (!files || !files.length) throw new Error('Chưa có file PDF nào được chọn.');

  const firstDir = outputDir || path.dirname(files[0].path);

  if (operation === 'merge') {
    const outPath = path.join(firstDir, `Merged_Document_${Date.now().toString().slice(-4)}.pdf`);
    const res = await docEngine.mergePdfFiles(files.map(f => f.path), outPath);
    return [{ fileName: `${files.length} files merged`, ...res }];
  }

  const results = [];
  for (const file of files) {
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
