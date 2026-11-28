const { app, BrowserWindow, ipcMain, dialog, shell, session } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const docEngine = require('./engine/docEngine');

let mainWindow = null;
let blockedOutboundRequests = 0;

/**
 * Render HTML buffer directly to a clean PDF using a hidden local Chromium window
 * (100% offline, supports full Vietnamese Unicode, tables, images, and CSS styling)
 */
async function renderHtmlToPdfWithElectron(htmlContent, outputPdfPath) {
  const tempHtmlPath = path.join(os.tmpdir(), `pds_render_${Date.now()}_${Math.random().toString(36).slice(2)}.html`);
  fs.writeFileSync(tempHtmlPath, htmlContent, 'utf-8');

  const printWin = new BrowserWindow({
    show: false,
    width: 794,
    height: 1123,
    webPreferences: {
      offscreen: true,
      contextIsolation: true,
      sandbox: true
    }
  });

  try {
    await printWin.loadFile(tempHtmlPath);
    const pdfData = await printWin.webContents.printToPDF({
      printBackground: true,
      pageSize: 'A4',
      margins: {
        marginType: 'default'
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

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1240,
    height: 820,
    minWidth: 980,
    minHeight: 680,
    title: 'PrivateDoc Studio Pro — 100% Offline PDF & Word Suite',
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
    if (url.startsWith('file://') || url.startsWith('data:') || url.startsWith('devtools://') || url.startsWith('chrome-extension://')) {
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

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

// ==================== IPC HANDLERS ====================

// 1. Open Native File Dialog
ipcMain.handle('dialog:selectFiles', async (_event, options = {}) => {
  const filters = [];
  if (options.type === 'pdf') {
    filters.push({ name: 'PDF Documents (*.pdf)', extensions: ['pdf'] });
  } else if (options.type === 'docx') {
    filters.push({ name: 'Word Documents (*.docx)', extensions: ['docx'] });
  } else {
    filters.push({ name: 'PDF & Word Documents (*.pdf, *.docx)', extensions: ['pdf', 'docx'] });
  }

  const result = await dialog.showOpenDialog(mainWindow, {
    title: options.title || 'Chọn tài liệu xử lý Offline',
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

// 5. Batch Convert PDF <-> Word
ipcMain.handle('engine:batchConvert', async (event, payload) => {
  const { files, mode, outputDir, scrubMetadata, watermarkText } = payload;
  const results = [];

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

      if (mode === 'pdf-to-word' || (mode === 'auto' && ext === '.pdf')) {
        const outPath = path.join(targetDir, `${baseName}_Converted.docx`);
        res = await docEngine.convertPdfToDocx(file.path, outPath, { scrubMetadata });
      } else if (mode === 'word-to-pdf' || (mode === 'auto' && ext === '.docx')) {
        const outPath = path.join(targetDir, `${baseName}_Converted.pdf`);
        res = await docEngine.convertDocxToPdf(
          file.path,
          outPath,
          { scrubMetadata, watermarkText },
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

// 6. Smart Redaction + Metadata Scrubber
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
        const res = await docEngine.redactSensitiveDocument(file.path, outPath, redactionConfig);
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

// 9. Generate Sample Test Documents (Vietnamese Contract PDF & Word) so User can test immediately with 1 click!
ipcMain.handle('demo:generateSampleFiles', async () => {
  const sampleDir = path.join(app.getPath('documents'), 'PrivateDoc_Samples');
  if (!fs.existsSync(sampleDir)) {
    fs.mkdirSync(sampleDir, { recursive: true });
  }

  const sampleDocxPath = path.join(sampleDir, 'Hop_Dong_NDA_Mat_Mau.docx');
  const samplePdfPath = path.join(sampleDir, 'Bao_Cao_Tai_Chinh_Noi_Bo_Mau.pdf');

  // Create a rich Vietnamese Word Contract (.docx) containing sensitive data & tables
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

  // Convert that Word file to a rich Vietnamese Sample PDF using our local engine!
  await docEngine.convertDocxToPdf(sampleDocxPath, samplePdfPath, { scrubMetadata: false }, renderHtmlToPdfWithElectron);

  const files = [samplePdfPath, sampleDocxPath].map(fp => {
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
    engineLocation: 'Local CPU / Memory Only',
    tempDataPolicy: 'Auto-wipe on exit'
  };
});
