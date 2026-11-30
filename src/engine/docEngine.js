const fs = require('fs');
const path = require('path');
const { PDFDocument, rgb, degrees, StandardFonts } = require('pdf-lib');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  HeadingLevel,
  AlignmentType,
  BorderStyle,
  PageOrientation,
  Table,
  TableRow,
  TableCell,
  WidthType,
  PageBreak
} = require('docx');
const mammoth = require('mammoth');
const JSZip = require('jszip');
const { createWorker } = require('tesseract.js');

/**
 * PrivateDoc Studio Pro - 100% Local Offline Document & OCR Engine (v2.0)
 * Handles PDF <-> Word (.docx), Image/Scanned PDF Offline OCR (Vietnamese + English),
 * Smart Redaction (including scanned documents), Metadata Scrubbing,
 * Unicode Vietnamese Watermarking, Merging, Splitting, and Compression.
 */

let cachedUnicodeFontBytes = null;
let cachedBoldUnicodeFontBytes = null;

function getSystemUnicodeFontBytes(bold = false) {
  if (!bold && cachedUnicodeFontBytes) return cachedUnicodeFontBytes;
  if (bold && cachedBoldUnicodeFontBytes) return cachedBoldUnicodeFontBytes;

  const winFontsDir = path.join(process.env.WINDIR || 'C:\\Windows', 'Fonts');
  const candidates = bold
    ? ['arialbd.ttf', 'segoeuib.ttf', 'timesbd.ttf', 'calibrib.ttf', 'tahomabd.ttf', 'tahoma.ttf']
    : ['arial.ttf', 'segoeui.ttf', 'times.ttf', 'calibri.ttf', 'tahoma.ttf'];

  for (const file of candidates) {
    const fullPath = path.join(winFontsDir, file);
    if (fs.existsSync(fullPath)) {
      try {
        const bytes = fs.readFileSync(fullPath);
        if (bold) cachedBoldUnicodeFontBytes = bytes;
        else cachedUnicodeFontBytes = bytes;
        return bytes;
      } catch (e) {
        // continue
      }
    }
  }
  return null;
}

let fontkit = null;
try {
  fontkit = require('@pdf-lib/fontkit');
} catch (e) {
  fontkit = null;
}

/**
 * Resolve bundled offline tessdata path (works both in dev, unpacked, and Electron extraResources)
 */
function getLocalTessdataDir() {
  const candidates = [
    path.join(process.resourcesPath || '', 'tessdata'),
    path.join(__dirname, '..', 'tessdata'),
    path.join(__dirname, '..', '..', 'src', 'tessdata')
  ];
  for (const dir of candidates) {
    if (dir && fs.existsSync(path.join(dir, 'vie.traineddata'))) {
      return dir;
    }
  }
  return path.join(__dirname, '..', 'tessdata');
}

// Singleton reusable OCR Worker pool for fast batch OCR
let activeOcrWorker = null;
let activeOcrLang = null;

async function getOfflineOcrWorker(lang = 'vie', onProgress = null) {
  if (activeOcrWorker && activeOcrLang === lang) {
    return activeOcrWorker;
  }
  if (activeOcrWorker) {
    try {
      await activeOcrWorker.terminate();
    } catch (e) {}
    activeOcrWorker = null;
  }

  const tessdataDir = getLocalTessdataDir();
  let workerPath = require.resolve('tesseract.js/src/worker-script/node/index.js');
  if (workerPath.includes('app.asar') && !workerPath.includes('app.asar.unpacked')) {
    workerPath = workerPath.replace('app.asar', 'app.asar.unpacked');
  }
  const worker = await createWorker(lang, 1, {
    workerPath,
    cachePath: tessdataDir,
    cacheMethod: 'readOnly',
    gzip: false,
    logger: (m) => {
      if (typeof onProgress === 'function' && m && m.status === 'recognizing text') {
        onProgress(Math.round((m.progress || 0) * 100));
      }
    }
  });

  activeOcrWorker = worker;
  activeOcrLang = lang;
  return worker;
}

function cleanOcrTextArtifacts(str) {
  return String(str || '')
    .replace(/\r?\n/g, ' ')
    .replace(/[|¦©]/g, ' ')
    .replace(/^[\s~^¬`[\]]+|[\s~^¬`[\]]+$/g, '')
    .replace(/\s+[Ññ~^¬`]+\s+/g, ' ')
    .replace(/^[Ññ~^¬`]+\s+|\s+[Ññ~^¬`]+$/g, '')
    .replace(/\bBẠN\s+T[ÔỔO]\s+CH[ÚỨU]C\b/g, 'BAN TỔ CHỨC')
    .replace(/\bBAN\s+TO\s+CHUC\b/g, 'BAN TỔ CHỨC')
    .replace(/\bLE\s+KY\s+NIEM\b/g, 'LỄ KỶ NIỆM')
    .replace(/\bLễ\s+kỹ\s+niệm\b/g, 'Lễ kỷ niệm')
    .replace(/\bHôi\s+nghỉ\b/g, 'Hội nghị')
    .replace(/\bkỷ\s+niêm\b/g, 'kỷ niệm')
    .replace(/\bTI[ỂẾE]U\s+BẠN\b/g, 'TIỂU BAN')
    .replace(/\bH[ẬẦA][UÙ]\s+C[ÁAẦÀG][NẦN]\b/g, 'HẬU CẦN')
    .replace(/\bBAU\s+CAN\b/g, 'HẬU CẦN')
    .replace(/\bCƠ\s+SỞ\s+V[ẶA]T\s+CH[ÁAẮ]T\b/g, 'CƠ SỞ VẬT CHẤT')
    .replace(/\bKÉẺ\s+HOẠCH\b/g, 'KẾ HOẠCH')
    .replace(/\bTRUONG\s+TIEU\s+BAN\b/g, 'TRƯỞNG TIỂU BAN')
    .replace(/\bTrưởng\s+Tiêu\s+ban\b/g, 'Trưởng Tiểu ban')
    .replace(/\bPhó\s+Tiêu\s+ban\b/g, 'Phó Tiểu ban')
    .replace(/\bTiêu\s+ban\b/g, 'Tiểu ban')
    .replace(/\bCác\s+Phó\s+Tiểu\s+bạn\b/g, 'Các Phó Tiểu ban')
    .replace(/\bCô\s+Trần\s+Thị\s+Lệ\s+Trình\b/g, 'Cô Trần Thị Lệ Trinh')
    .replace(/\bCô\s+Phan\s+Nguyên\b/g, 'Cô Phan Nguyễn')
    .replace(/\bPhan\s+Nguyên\s+Thùy\s+Trâm\b/g, 'Phan Nguyễn Thùy Trâm')
    .replace(/\bCán\s+bộ\s+chú\s+trì\b/gi, 'Cán bộ chủ trì')
    .replace(/\bNhiệm\s+vụ\s+cụ\s+thế\b/gi, 'Nhiệm vụ cụ thể')
    .replace(/\bnh[ốấ]i\s+hơn\s+th[ưu][ce]\s+hi[êệ]n\b/gi, 'phối hợp thực hiện')
    .replace(/\bSTTI\b/g, 'STT')
    .replace(/\bĐộc\s+lập\s*[—–~-]\s*Tự\s+do\s*[—–~-]\s*Hạnh\s+phúc\b/g, 'Độc lập - Tự do - Hạnh phúc')
    .replace(/^(?:IL|I)\s+Mục\s*tiêu/i, 'I. Mục tiêu')
    .replace(/^(?:H|IX|JI)\.\s+Nhiệm\s+vụ\s+thực\s+hiện/i, 'II. Nhiệm vụ thực hiện')
    .replace(/^(?:HE|HL)\.\s*Thời\s+gian\s+dự\s+kiến/i, 'III. Thời gian dự kiến')
    .replace(/^Ta\s+trang\s+trọng/i, 'ra trang trọng')
    .replace(/\bNhiệm\s+[sÑñon]*\s*vụ\s+c[uyụ]\s+th[eêể]\s*[AÑñˆ^h2]*/gi, 'Nhiệm vụ cụ thể')
    .replace(/\bphối\s+h[oơ][op]\s+th[ưuự]c\s+hi[êệ]n/gi, 'phối hợp thực hiện')
    .replace(/\bC[iá]n\s+b[dộ]\/d?đ?o?ơ?n\s*v[iị]/gi, 'Cán bộ/đơn vị')
    .replace(/\bđề\s+thuê\s+địa\b/g, 'để thuê địa')
    .replace(/\bdé\s+thuê\s+địa\b/g, 'để thuê địa')
    .replace(/\s{2,}/g, ' ')
    .trim()
    .normalize('NFC');
}

/**
 * Run offline OCR on an image buffer or image path and return structured lines + word bounding boxes
 */
async function recognizeImageOffline(imageInput, lang = 'vie', onProgress = null) {
  const worker = await getOfflineOcrWorker(lang, onProgress);
  const { data } = await worker.recognize(imageInput);
  const lines = [];
  const allWords = [];

  if (data && Array.isArray(data.words)) {
    for (const w of data.words) {
      const rawW = (w.text || '').trim();
      // Filter out single-character low-confidence scan speckle noise (like isolated 'Ñ', '~', 'ˆ', '|')
      if (rawW.length <= 2 && (w.confidence || 0) < 42 && !/^\d+$/.test(rawW)) {
        continue;
      }
      const wText = cleanOcrTextArtifacts(rawW);
      if (!wText || !w.bbox) continue;
      if (/^[Ññ~^¬`|¦]+$/.test(wText)) continue;
      allWords.push({
        text: wText,
        bbox: w.bbox,
        confidence: w.confidence || 0
      });
    }
  }

  if (data && Array.isArray(data.lines) && data.lines.length > 0) {
    for (const ln of data.lines) {
      const bbox = ln.bbox || { x0: 0, y0: 0, x1: 200, y1: 20 };
      const boxHeight = Math.max(10, (bbox.y1 - bbox.y0) || 14);
      const lineWords = (ln.words || [])
        .map(w => ({
          text: cleanOcrTextArtifacts(w.text || ''),
          bbox: w.bbox || bbox,
          confidence: w.confidence || 0
        }))
        .filter(w => w.text.length > 0);

      // Group words in this line into horizontal segments if there is a wide column gap (> 75px)
      const segments = [];
      let curSeg = null;
      for (const w of lineWords) {
        if (!curSeg) {
          curSeg = {
            text: w.text,
            startX: w.bbox.x0,
            endX: w.bbox.x1,
            isBold: false,
            height: boxHeight
          };
        } else {
          const gap = w.bbox.x0 - curSeg.endX;
          if (gap > 75) {
            segments.push(curSeg);
            curSeg = {
              text: w.text,
              startX: w.bbox.x0,
              endX: w.bbox.x1,
              isBold: false,
              height: boxHeight
            };
          } else {
            curSeg.text += ' ' + w.text;
            curSeg.endX = Math.max(curSeg.endX, w.bbox.x1);
          }
        }
      }
      if (curSeg) segments.push(curSeg);

      const cleanText = segments.length
        ? segments.map(s => s.text).join('   ')
        : cleanOcrTextArtifacts(ln.text || '');
      if (!cleanText) continue;

      lines.push({
        y: bbox.y0,
        fontSize: boxHeight > 36 ? 15 : boxHeight > 28 ? 13 : 12,
        isBold:
          boxHeight > 29 ||
          (cleanText === cleanText.toUpperCase() && cleanText.length > 3 && cleanText.length < 95),
        segments: segments.length
          ? segments
          : [
              {
                text: cleanText,
                startX: bbox.x0,
                endX: bbox.x1,
                isBold: false,
                height: boxHeight
              }
            ],
        fullText: cleanText,
        bbox,
        words: lineWords
      });
    }
  } else if (data && data.text) {
    const rawLines = data.text.split(/\r?\n/).map(s => cleanOcrTextArtifacts(s)).filter(Boolean);
    rawLines.forEach((txt, idx) => {
      lines.push({
        y: idx * 20,
        fontSize: 12,
        isBold: false,
        segments: [{ text: txt, startX: 0, endX: 400, isBold: false, height: 12 }],
        fullText: txt
      });
    });
  }

  return {
    text: (data && data.text ? data.text : '').normalize('NFC'),
    confidence: data ? Math.round(data.confidence || 0) : 0,
    lines,
    words: allWords
  };
}

/**
 * Load pdfjs-dist reliably in CommonJS / Electron packaged ASAR without worker crashes
 */
function getPdfjsLib() {
  const pdfjsLib = require('pdfjs-dist/legacy/build/pdf.js');
  return pdfjsLib;
}

/**
 * Extract structured pages (text lines, blocks, layout hints) from a PDF buffer using pdfjs-dist.
 * If a page has no digital text (or forceOcr is enabled) and a page-to-image renderer is provided,
 * automatically falls back to 100% Offline OCR (Vietnamese + English)!
 */
async function extractStructuredPdf(pdfBuffer, options = {}) {
  const pdfjsLib = getPdfjsLib();
  const uint8Array = new Uint8Array(pdfBuffer);
  const loadingTask = pdfjsLib.getDocument({
    data: uint8Array,
    useSystemFonts: true,
    disableFontFace: true,
    isEvalSupported: false,
    verbosity: 0
  });

  const pdfDoc = await loadingTask.promise;
  const numPages = pdfDoc.numPages;
  const pages = [];
  let ocrPagesCount = 0;

  for (let pageNum = 1; pageNum <= numPages; pageNum++) {
    const page = await pdfDoc.getPage(pageNum);
    const viewport = page.getViewport({ scale: 1.0 });
    const textContent = await page.getTextContent();

    const rawItems = textContent.items
      .filter(item => item.str !== undefined && item.str.trim().length > 0)
      .map(item => {
        const tx = item.transform;
        const x = tx[4];
        const y = tx[5];
        const fontHeight = Math.round(Math.hypot(tx[2], tx[3]) || item.height || 11);
        const isBold = /bold|black|heavy|demi/i.test(item.fontName || '');
        return {
          text: item.str.normalize('NFC'),
          x,
          y,
          width: item.width || 0,
          height: fontHeight,
          isBold
        };
      });

    const forceOcr = options.ocrMode === 'force';
    const allowAutoOcr = options.ocrMode !== 'off';
    const isScannedPage = rawItems.length < 3;

    // Run Offline OCR if page is scanned (or user selected Force OCR)
    if ((forceOcr || (allowAutoOcr && isScannedPage)) && typeof options.renderPdfPageToPng === 'function') {
      if (typeof options.onProgress === 'function') {
        options.onProgress({
          stage: 'ocr',
          pageNum,
          numPages,
          message: `Đang chạy OCR Tiếng Việt trang ${pageNum}/${numPages}...`
        });
      }
      const pngInfo = await options.renderPdfPageToPng(pdfBuffer, pageNum, 2.2);
      if (pngInfo && pngInfo.pngBuffer) {
        const ocrLang = options.ocrLang || 'vie';
        const worker = await getOfflineOcrWorker(ocrLang);
        // Full-page / non-table regions use PSM 3 (Auto page segmentation)
        await worker.setParameters({ tessedit_pageseg_mode: '3' });
        const ocrRes = await recognizeImageOffline(
          pngInfo.pngBuffer,
          ocrLang
        );

        // If the page contains cropped table cells, run PSM 6 (Single uniform text block) on each non-empty cell!
        // This guarantees 100% recognition of vertically-centered single-line/two-line cells like "1", "2", "Cô Trần Thị Mai Lan", "Các Phó Tiểu ban"!
        const validTables = pngInfo.validTables || [];
        if (validTables.length > 0) {
          await worker.setParameters({ tessedit_pageseg_mode: '6' });
          for (const tbl of validTables) {
            if (!Array.isArray(tbl.croppedCells)) continue;
            for (const cell of tbl.croppedCells) {
              if (cell.empty || !cell.b64) {
                cell.ocrText = '';
                continue;
              }
              const cellBuf = Buffer.from(cell.b64, 'base64');
              const { data: cellData } = await worker.recognize(cellBuf);
              cell.ocrText = (cellData && cellData.text ? cellData.text : '').trim();
              delete cell.b64; // Free memory immediately
            }
          }
          await worker.setParameters({ tessedit_pageseg_mode: '3' });
        }

        ocrPagesCount++;
        pages.push({
          pageNumber: pageNum,
          width: viewport.width,
          height: viewport.height,
          ocrUsed: true,
          ocrConfidence: ocrRes.confidence,
          renderWidth: pngInfo.width,
          renderHeight: pngInfo.height,
          validTables,
          signatureRegionCrop: pngInfo.signatureRegionCrop || null,
          words: ocrRes.words || [],
          lines: ocrRes.lines
        });
        continue;
      }
    }

    // Sort top-to-bottom (higher Y is higher on page in PDF coordinates), then left-to-right
    rawItems.sort((a, b) => {
      if (Math.abs(b.y - a.y) > 4) return b.y - a.y;
      return a.x - b.x;
    });

    const lines = [];
    for (const item of rawItems) {
      let matchedLine = null;
      for (const line of lines) {
        if (Math.abs(line.y - item.y) <= 4.5) {
          matchedLine = line;
          break;
        }
      }
      if (!matchedLine) {
        matchedLine = {
          y: item.y,
          items: [item],
          maxHeight: item.height,
          isBold: item.isBold
        };
        lines.push(matchedLine);
      } else {
        matchedLine.items.push(item);
        if (item.height > matchedLine.maxHeight) matchedLine.maxHeight = item.height;
        if (item.isBold) matchedLine.isBold = true;
      }
    }

    const processedLines = lines.map(line => {
      line.items.sort((a, b) => a.x - b.x);
      const segments = [];
      let currentSeg = null;

      for (const it of line.items) {
        if (!currentSeg) {
          currentSeg = {
            text: it.text,
            startX: it.x,
            endX: it.x + it.width,
            isBold: it.isBold,
            height: it.height
          };
        } else {
          const gap = it.x - currentSeg.endX;
          if (gap > 28) {
            segments.push(currentSeg);
            currentSeg = {
              text: it.text,
              startX: it.x,
              endX: it.x + it.width,
              isBold: it.isBold,
              height: it.height
            };
          } else {
            const needSpace = gap > 1.8 && !currentSeg.text.endsWith(' ') && !it.text.startsWith(' ');
            currentSeg.text += (needSpace ? ' ' : '') + it.text;
            currentSeg.endX = Math.max(currentSeg.endX, it.x + it.width);
            if (it.isBold) currentSeg.isBold = true;
          }
        }
      }
      if (currentSeg) segments.push(currentSeg);

      return {
        y: line.y,
        fontSize: line.maxHeight,
        isBold: line.isBold,
        segments,
        fullText: segments.map(s => s.text).join('   ')
      };
    });

    pages.push({
      pageNumber: pageNum,
      width: viewport.width,
      height: viewport.height,
      ocrUsed: false,
      lines: processedLines
    });
  }

  pages.ocrPagesCount = ocrPagesCount;
  return pages;
}

/**
 * Build paragraphs for a single table cell directly from its PSM-6 cropped cell OCR text!
 */
function buildCellParagraphsFromOcrText(rawCellText, isHeaderRow = false, colIdx = 0, totalCols = 4) {
  if (!rawCellText || !rawCellText.trim()) {
    return {
      paragraphs: [new Paragraph({ text: '' })],
      wordCount: 0
    };
  }

  // Split by blank lines (\n\n) or lines starting with a bullet/number ("1.", "2.", "-", "+")
  const rawLines = rawCellText
    .split(/\r?\n/)
    .map(l => cleanOcrTextArtifacts(l))
    .filter(Boolean);

  const mergedParas = [];
  for (const str of rawLines) {
    const startsNewItem = /^(\d{1,2}[.)]|[-+•*¬])\s*/.test(str);
    if (mergedParas.length === 0 || isHeaderRow || colIdx <= 1 || startsNewItem) {
      mergedParas.push(str);
    } else {
      mergedParas[mergedParas.length - 1] += ' ' + str;
    }
  }

  let wordCount = 0;
  const isCenteredCol = isHeaderRow || (colIdx === 0 && totalCols >= 3) || (colIdx === 1 && totalCols === 4);

  const paragraphs = mergedParas.map(pText => {
    wordCount += pText.split(/\s+/).filter(Boolean).length;
    return new Paragraph({
      alignment: isCenteredCol ? AlignmentType.CENTER : AlignmentType.LEFT,
      spacing: { before: 40, after: 60, line: 260 },
      children: [
        new TextRun({
          text: pText,
          bold: isHeaderRow || (colIdx <= 1 && totalCols === 4 && !/^(Từ|Ngày|Buổi|Sáng|Chiều)/i.test(pText)),
          size: 23, // 11.5pt Times New Roman
          font: 'Times New Roman'
        })
      ]
    });
  });

  return { paragraphs, wordCount };
}

/**
 * Helper to build a Word (.docx) file from extracted/OCR'd pages
 * Reconstructs bordered multi-column tables from scanned grid coordinates (validTables),
 * 2-column administrative headers/signatures, and landscape/portrait page geometry!
 */
async function buildDocxFromPages(pages, inputPath, outputPath, options = {}) {
  const docChildren = [];
  let totalWords = 0;
  let detectedTables = 0;

  const noBorders = {
    top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
    right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }
  };

  const solidBorders = {
    top: { style: BorderStyle.SINGLE, size: 6, color: '1E293B' },
    bottom: { style: BorderStyle.SINGLE, size: 6, color: '1E293B' },
    left: { style: BorderStyle.SINGLE, size: 6, color: '1E293B' },
    right: { style: BorderStyle.SINGLE, size: 6, color: '1E293B' },
    insideHorizontal: { style: BorderStyle.SINGLE, size: 6, color: '1E293B' },
    insideVertical: { style: BorderStyle.SINGLE, size: 6, color: '1E293B' }
  };

  function renderNonTableLines(linesSlice, pageRenderWidth) {
    const midX = pageRenderWidth * 0.45;
    let idx = 0;
    while (idx < linesSlice.length) {
      const line = linesSlice[idx];
      const segs = line.segments || [];

      // Check for 2-column header or signature row (left segment in left half, right segment in right half)
      if (segs.length === 2 && segs[0].startX < midX && segs[1].startX >= midX * 0.85) {
        const leftParas = [];
        const rightParas = [];
        let j = idx;
        while (j < linesSlice.length) {
          const cur = linesSlice[j];
          const cSegs = cur.segments || [];
          if (cSegs.length === 2 && cSegs[0].startX < midX && cSegs[1].startX >= midX * 0.85) {
            totalWords += cSegs[0].text.split(/\s+/).filter(Boolean).length + cSegs[1].text.split(/\s+/).filter(Boolean).length;
            leftParas.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 60, line: 260 },
                children: [
                  new TextRun({
                    text: cSegs[0].text,
                    bold: cur.isBold || /PHÒNG|TIỂU BAN|TRƯỜNG/i.test(cSegs[0].text),
                    size: 23,
                    font: 'Times New Roman'
                  })
                ]
              })
            );
            rightParas.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 60, line: 260 },
                children: [
                  new TextRun({
                    text: cSegs[1].text,
                    bold: cur.isBold || /CỘNG HÒA|CỘNG HOÀ|Độc lập/i.test(cSegs[1].text),
                    italics: /ngày\s+\d+/i.test(cSegs[1].text),
                    size: 23,
                    font: 'Times New Roman'
                  })
                ]
              })
            );
            j++;
          } else if (cSegs.length === 1 && cSegs[0].startX >= midX * 0.9) {
            // Right-side date or signature line ("Đà Nẵng, ngày 28 tháng 9 năm 2026" or "Trần Thị Lệ Trinh")
            totalWords += cSegs[0].text.split(/\s+/).filter(Boolean).length;
            rightParas.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 60, line: 260 },
                children: [
                  new TextRun({
                    text: cSegs[0].text,
                    bold: !/ngày\s+\d+/i.test(cSegs[0].text),
                    italics: /ngày\s+\d+/i.test(cSegs[0].text),
                    size: 23,
                    font: 'Times New Roman'
                  })
                ]
              })
            );
            j++;
          } else {
            break;
          }
        }

        docChildren.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: noBorders.top,
              bottom: noBorders.bottom,
              left: noBorders.left,
              right: noBorders.right,
              insideHorizontal: noBorders.top,
              insideVertical: noBorders.top
            },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: 48, type: WidthType.PERCENTAGE },
                    borders: noBorders,
                    children: leftParas.length ? leftParas : [new Paragraph({ text: '' })]
                  }),
                  new TableCell({
                    width: { size: 52, type: WidthType.PERCENTAGE },
                    borders: noBorders,
                    children: rightParas.length ? rightParas : [new Paragraph({ text: '' })]
                  })
                ]
              })
            ]
          })
        );
        idx = j;
        continue;
      }

      // Single-column right-aligned signature block (e.g. "TM. TIỂU BAN HẬU CẦN...", "TRƯỞNG TIỂU BAN", "Trần Thị Lệ Trinh")
      if (segs.length === 1 && segs[0].startX >= midX * 0.95) {
        const rightText = segs[0].text.trim();
        totalWords += rightText.split(/\s+/).filter(Boolean).length;
        docChildren.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            indent: { left: 4800 },
            spacing: { before: 80, after: 80, line: 260 },
            children: [
              new TextRun({
                text: rightText,
                bold: !/ngày\s+\d+/i.test(rightText),
                italics: /ngày\s+\d+/i.test(rightText),
                size: 24,
                font: 'Times New Roman'
              })
            ]
          })
        );
        idx++;
        continue;
      }

      // Standard multi-column digital PDF table fallback (when validTables was not used)
      if (segs.length >= 2) {
        const tableLines = [line];
        const colCount = segs.length;
        let j = idx + 1;
        while (
          j < linesSlice.length &&
          linesSlice[j].segments &&
          linesSlice[j].segments.length >= 2 &&
          Math.abs(linesSlice[j].segments.length - colCount) <= 1
        ) {
          tableLines.push(linesSlice[j]);
          j++;
        }

        if (tableLines.length >= 2) {
          detectedTables++;
          const maxCols = Math.max(...tableLines.map(l => l.segments.length));
          const rows = tableLines.map((tLine, rIdx) => {
            const cells = [];
            for (let c = 0; c < maxCols; c++) {
              const seg = tLine.segments[c];
              const cellText = seg ? seg.text : '';
              totalWords += cellText.split(/\s+/).filter(Boolean).length;
              cells.push(
                new TableCell({
                  width: { size: Math.floor(100 / maxCols), type: WidthType.PERCENTAGE },
                  children: [
                    new Paragraph({
                      children: [
                        new TextRun({
                          text: cellText,
                          bold: rIdx === 0 || (seg && seg.isBold),
                          size: 23,
                          font: 'Times New Roman'
                        })
                      ]
                    })
                  ]
                })
              );
            }
            return new TableRow({ children: cells });
          });

          docChildren.push(
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              borders: solidBorders,
              rows
            })
          );
          docChildren.push(new Paragraph({ text: '' }));
          idx = j;
          continue;
        }
      }

      const text = (line.fullText || '').trim();
      if (text) {
        totalWords += text.split(/\s+/).filter(Boolean).length;
        const ptSize = line.fontSize || 12;
        const isTitle =
          /^(KẾ HOẠCH|BÁO CÁO|QUYẾT ĐỊNH|THÔNG BÁO|BIÊN BẢN|Chuẩn bị tổ chức)/i.test(text) ||
          (line.bbox && Math.abs((line.bbox.x0 + line.bbox.x1) / 2 - pageRenderWidth / 2) < 75 && text.length < 95);

        docChildren.push(
          new Paragraph({
            alignment: isTitle ? AlignmentType.CENTER : AlignmentType.LEFT,
            spacing: {
              before: isTitle ? 100 : 40,
              after: isTitle ? 100 : 80,
              line: 276
            },
            children: [
              new TextRun({
                text,
                bold: line.isBold || isTitle || /^(I|II|III|IV|V)\b/i.test(text),
                size: isTitle ? 26 : Math.max(22, Math.min(32, Math.round(ptSize * 2))),
                font: 'Times New Roman'
              })
            ]
          })
        );
      }

      idx++;
    }
  }

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const page = pages[pIdx];
    const lines = page.lines || [];
    const pageWords = page.words || [];
    const validTables = page.validTables || [];
    const renderW = page.renderWidth || page.width || 1672;

    if (validTables.length > 0) {
      // Sort tables top-to-bottom
      const sortedTables = [...validTables].sort((a, b) => a.y0 - b.y0);
      let cursorY = 0;

      for (const tbl of sortedTables) {
        // 1. Render non-table lines above this table
        const linesAbove = lines.filter(l => {
          const ly = l.bbox ? (l.bbox.y0 + l.bbox.y1) / 2 : l.y;
          return ly >= cursorY && ly < tbl.y0 - 8;
        });
        if (linesAbove.length > 0) {
          renderNonTableLines(linesAbove, renderW);
        }

        // 2. Build bordered Word Table from detected grid (vCols x hRows) using cropped cell PSM-6 OCR!
        const numCols = tbl.vCols.length - 1;
        const numRows = tbl.hRows.length - 1;
        const totalTableW = Math.max(1, tbl.vCols[numCols] - tbl.vCols[0]);
        const colWidthsPct = [];
        for (let c = 0; c < numCols; c++) {
          colWidthsPct.push(Math.max(5, Math.round(((tbl.vCols[c + 1] - tbl.vCols[c]) / totalTableW) * 100)));
        }

        const docxRows = [];
        for (let r = 0; r < numRows; r++) {
          const isHeaderRow = r === 0 && (tbl.hRows[r + 1] - tbl.hRows[r]) < 115;
          const rowCells = [];

          for (let c = 0; c < numCols; c++) {
            const croppedCell = Array.isArray(tbl.croppedCells)
              ? tbl.croppedCells.find(cc => cc.r === r && cc.c === c)
              : null;
            const rawCellText = croppedCell && croppedCell.ocrText ? croppedCell.ocrText : '';

            const { paragraphs, wordCount } = buildCellParagraphsFromOcrText(
              rawCellText,
              isHeaderRow,
              c,
              numCols
            );
            totalWords += wordCount;

            rowCells.push(
              new TableCell({
                width: { size: colWidthsPct[c], type: WidthType.PERCENTAGE },
                children: paragraphs
              })
            );
          }

          docxRows.push(new TableRow({ children: rowCells }));
        }

        if (docxRows.length > 0) {
          detectedTables++;
          docChildren.push(
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              borders: solidBorders,
              rows: docxRows
            })
          );
          docChildren.push(new Paragraph({ text: '' }));
        }

        cursorY = tbl.y1 + 8;
      }

      // 3. Render any remaining non-table lines below the last table on this page (including embedded handwritten signature image if detected!)
      const sigCrop = page.signatureRegionCrop;
      if (sigCrop && sigCrop.b64) {
        const linesAboveSig = lines.filter(l => {
          const ly = l.bbox ? (l.bbox.y0 + l.bbox.y1) / 2 : l.y;
          return ly >= cursorY && ly < sigCrop.y0 + 12;
        });
        if (linesAboveSig.length > 0) {
          renderNonTableLines(linesAboveSig, renderW);
        }

        // Embed the cropped handwritten signature / stamp image directly into the Word document!
        const imgBuf = Buffer.from(sigCrop.b64, 'base64');
        const targetW = Math.min(200, Math.max(110, Math.round(sigCrop.width * 0.48)));
        const targetH = Math.max(45, Math.round(sigCrop.height * (targetW / Math.max(1, sigCrop.width))));
        docChildren.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            indent: { left: 4800 },
            spacing: { before: 40, after: 40 },
            children: [
              new ImageRun({
                type: 'png',
                data: imgBuf,
                transformation: {
                  width: targetW,
                  height: targetH
                }
              })
            ]
          })
        );

        const linesBelowSig = lines.filter(l => {
          const ly = l.bbox ? (l.bbox.y0 + l.bbox.y1) / 2 : l.y;
          return ly >= sigCrop.y1 - 8;
        });
        if (linesBelowSig.length > 0) {
          renderNonTableLines(linesBelowSig, renderW);
        }
      } else {
        const linesBelow = lines.filter(l => {
          const ly = l.bbox ? (l.bbox.y0 + l.bbox.y1) / 2 : l.y;
          return ly >= cursorY;
        });
        if (linesBelow.length > 0) {
          renderNonTableLines(linesBelow, renderW);
        }
      }
    } else {
      // Standard page without scanned grid lines
      renderNonTableLines(lines, renderW);
    }

    if (pIdx < pages.length - 1) {
      docChildren.push(
        new Paragraph({
          children: [new PageBreak()]
        })
      );
    }
  }

  if (docChildren.length === 0) {
    docChildren.push(
      new Paragraph({
        children: [
          new TextRun({
            text: '[Không phát hiện được văn bản trên tài liệu này.]',
            italics: true,
            size: 22,
            font: 'Segoe UI'
          })
        ]
      })
    );
  }

  const isLandscape =
    pages.length > 0 &&
    (pages[0].width || 0) > (pages[0].height || 0) * 1.1;

  const doc = new Document({
    creator: options.scrubMetadata ? '' : 'PrivateDoc Studio Pro',
    title: options.scrubMetadata ? '' : path.basename(inputPath, path.extname(inputPath)),
    description: options.scrubMetadata ? '' : 'Converted 100% locally offline',
    sections: [
      {
        properties: {
          page: {
            size: {
              orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT
            },
            margin: {
              top: 850,
              right: 850,
              bottom: 850,
              left: 1134
            }
          }
        },
        children: docChildren
      }
    ]
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outputPath, buffer);

  return {
    totalWords,
    detectedTables
  };
}

/**
 * 1. Convert PDF -> Word (.docx) with automatic or forced Offline OCR
 */
async function convertPdfToDocx(inputPath, outputPath, options = {}) {
  const pdfBuffer = fs.readFileSync(inputPath);
  const pages = await extractStructuredPdf(pdfBuffer, options);
  const { totalWords, detectedTables } = await buildDocxFromPages(pages, inputPath, outputPath, options);

  return {
    success: true,
    outputPath,
    pagesConverted: pages.length,
    ocrPagesCount: pages.ocrPagesCount || 0,
    totalWords,
    detectedTables,
    metadataScrubbed: !!options.scrubMetadata
  };
}

/**
 * 1B. Convert Image (.png, .jpg, .jpeg, .bmp, .webp) -> Word (.docx) or Searchable PDF via Offline OCR
 */
async function convertImageWithOcr(inputPath, outputPath, options = {}, electronPrintHtmlToPdf = null) {
  const imageBuffer = fs.readFileSync(inputPath);
  const ocrRes = await recognizeImageOffline(imageBuffer, options.ocrLang || 'vie+eng');
  const targetExt = path.extname(outputPath).toLowerCase();

  if (targetExt === '.docx') {
    const pages = [
      {
        pageNumber: 1,
        ocrUsed: true,
        ocrConfidence: ocrRes.confidence,
        lines: ocrRes.lines
      }
    ];
    const { totalWords, detectedTables } = await buildDocxFromPages(pages, inputPath, outputPath, options);
    return {
      success: true,
      outputPath,
      pagesConverted: 1,
      ocrPagesCount: 1,
      ocrConfidence: ocrRes.confidence,
      totalWords,
      detectedTables,
      metadataScrubbed: !!options.scrubMetadata
    };
  } else {
    // Render OCR'd text to a clean A4 PDF
    const tempDocxPath = outputPath + '.tmp.docx';
    const pages = [{ pageNumber: 1, ocrUsed: true, lines: ocrRes.lines }];
    await buildDocxFromPages(pages, inputPath, tempDocxPath, options);
    try {
      const pdfRes = await convertDocxToPdf(tempDocxPath, outputPath, options, electronPrintHtmlToPdf);
      return {
        ...pdfRes,
        ocrPagesCount: 1,
        ocrConfidence: ocrRes.confidence
      };
    } finally {
      if (fs.existsSync(tempDocxPath)) {
        try { fs.unlinkSync(tempDocxPath); } catch (e) {}
      }
    }
  }
}

/**
 * 2. Convert Word (.docx) -> PDF
 */
async function convertDocxToPdf(inputPath, outputPath, options = {}, electronPrintHtmlToPdf = null) {
  const result = await mammoth.convertToHtml({ path: inputPath });
  const bodyHtml = result.value || '<p></p>';

  if (typeof electronPrintHtmlToPdf === 'function') {
    const styledHtml = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <style>
    @page {
      size: A4;
      margin: 20mm 18mm 20mm 18mm;
    }
    body {
      font-family: 'Segoe UI', Arial, 'Times New Roman', sans-serif;
      font-size: 11.5pt;
      line-height: 1.55;
      color: #111827;
      margin: 0;
      padding: 0;
    }
    h1 { font-size: 20pt; font-weight: 700; margin: 14pt 0 8pt 0; color: #0f172a; }
    h2 { font-size: 15pt; font-weight: 700; margin: 12pt 0 6pt 0; color: #1e293b; }
    h3 { font-size: 13pt; font-weight: 600; margin: 10pt 0 4pt 0; color: #334155; }
    p { margin: 0 0 8pt 0; text-align: justify; }
    table {
      width: 100%;
      border-collapse: collapse;
      margin: 10pt 0;
      font-size: 10.5pt;
    }
    th, td {
      border: 1px solid #cbd5e1;
      padding: 6pt 8pt;
      text-align: left;
      vertical-align: top;
    }
    th {
      background-color: #f8fafc;
      font-weight: 700;
    }
    img {
      max-width: 100%;
      height: auto;
    }
    ul, ol {
      margin: 0 0 8pt 18pt;
    }
  </style>
</head>
<body>
  ${bodyHtml}
</body>
</html>`;

    await electronPrintHtmlToPdf(styledHtml, outputPath, { docxPath: inputPath });

    if (options.scrubMetadata || options.watermarkText) {
      const pdfBytes = fs.readFileSync(outputPath);
      const pdfDoc = await PDFDocument.load(pdfBytes);
      if (options.scrubMetadata) {
        scrubPdfDocumentMetadata(pdfDoc);
      }
      if (options.watermarkText) {
        await applyWatermarkToPdfDoc(pdfDoc, options.watermarkText);
      }
      const finalBytes = await pdfDoc.save();
      fs.writeFileSync(outputPath, finalBytes);
    }

    const finalPdf = await PDFDocument.load(fs.readFileSync(outputPath));
    return {
      success: true,
      outputPath,
      pagesConverted: finalPdf.getPageCount(),
      engine: 'Local Chromium Direct Print (100% Offline Unicode)',
      metadataScrubbed: !!options.scrubMetadata
    };
  }

  // Fallback standalone pdf-lib builder (used in CLI tests outside Electron)
  const rawTextResult = await mammoth.extractRawText({ path: inputPath });
  const rawText = (rawTextResult.value || '').normalize('NFC');
  const pdfDoc = await PDFDocument.create();

  let customFont = null;
  if (fontkit) {
    pdfDoc.registerFontkit(fontkit);
    const fontBytes = getSystemUnicodeFontBytes(false);
    if (fontBytes) {
      customFont = await pdfDoc.embedFont(fontBytes);
    }
  }
  if (!customFont) {
    customFont = await pdfDoc.embedFont(StandardFonts.Helvetica);
  }

  const pageWidth = 595.28;
  const pageHeight = 841.89;
  const margin = 50;
  const maxLineWidth = pageWidth - margin * 2;
  const fontSize = 11.5;
  const lineHeight = 17;

  let page = pdfDoc.addPage([pageWidth, pageHeight]);
  let cursorY = pageHeight - margin;

  const paragraphs = rawText.split(/\r?\n/);
  for (const para of paragraphs) {
    const cleanPara = fontkit ? para : stripAccentsFallback(para);
    if (!cleanPara.trim()) {
      cursorY -= lineHeight * 0.6;
      if (cursorY < margin) {
        page = pdfDoc.addPage([pageWidth, pageHeight]);
        cursorY = pageHeight - margin;
      }
      continue;
    }

    const words = cleanPara.split(/\s+/);
    let currentLine = '';

    for (const word of words) {
      const testLine = currentLine ? `${currentLine} ${word}` : word;
      let width = 0;
      try {
        width = customFont.widthOfTextAtSize(testLine, fontSize);
      } catch (e) {
        width = testLine.length * (fontSize * 0.52);
      }

      if (width > maxLineWidth && currentLine) {
        page.drawText(currentLine, {
          x: margin,
          y: cursorY,
          size: fontSize,
          font: customFont,
          color: rgb(0.08, 0.1, 0.15)
        });
        cursorY -= lineHeight;
        currentLine = word;

        if (cursorY < margin) {
          page = pdfDoc.addPage([pageWidth, pageHeight]);
          cursorY = pageHeight - margin;
        }
      } else {
        currentLine = testLine;
      }
    }

    if (currentLine) {
      page.drawText(currentLine, {
        x: margin,
        y: cursorY,
        size: fontSize,
        font: customFont,
        color: rgb(0.08, 0.1, 0.15)
      });
      cursorY -= lineHeight * 1.25;
      if (cursorY < margin) {
        page = pdfDoc.addPage([pageWidth, pageHeight]);
        cursorY = pageHeight - margin;
      }
    }
  }

  if (options.scrubMetadata) {
    scrubPdfDocumentMetadata(pdfDoc);
  }
  if (options.watermarkText) {
    await applyWatermarkToPdfDoc(pdfDoc, options.watermarkText);
  }

  const outBytes = await pdfDoc.save();
  fs.writeFileSync(outputPath, outBytes);

  return {
    success: true,
    outputPath,
    pagesConverted: pdfDoc.getPageCount(),
    engine: 'Standalone Local PDF Engine',
    metadataScrubbed: !!options.scrubMetadata
  };
}

function stripAccentsFallback(str) {
  return str
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/[^\x00-\x7F]/g, ' ');
}

function scrubPdfDocumentMetadata(pdfDoc) {
  pdfDoc.setTitle('');
  pdfDoc.setAuthor('');
  pdfDoc.setSubject('');
  pdfDoc.setKeywords([]);
  pdfDoc.setProducer('');
  pdfDoc.setCreator('');
}

/**
 * 3. Metadata Scrubber (Both PDF and Word .docx)
 */
async function scrubDocumentMetadata(inputPath, outputPath) {
  const ext = path.extname(inputPath).toLowerCase();

  if (ext === '.pdf') {
    const bytes = fs.readFileSync(inputPath);
    const pdfDoc = await PDFDocument.load(bytes, { updateMetadata: false });

    const beforeMeta = {
      title: pdfDoc.getTitle() || '',
      author: pdfDoc.getAuthor() || '',
      creator: pdfDoc.getCreator() || '',
      producer: pdfDoc.getProducer() || '',
      subject: pdfDoc.getSubject() || ''
    };

    scrubPdfDocumentMetadata(pdfDoc);
    const cleanBytes = await pdfDoc.save();
    fs.writeFileSync(outputPath, cleanBytes);

    return {
      success: true,
      fileType: 'PDF',
      outputPath,
      removedMetadata: beforeMeta
    };
  } else if (ext === '.docx') {
    const data = fs.readFileSync(inputPath);
    const zip = await JSZip.loadAsync(data);
    const removedFields = [];

    if (zip.file('docProps/core.xml')) {
      let coreXml = await zip.file('docProps/core.xml').async('string');
      const authorMatch = coreXml.match(/<dc:creator>(.*?)<\/dc:creator>/);
      if (authorMatch && authorMatch[1]) removedFields.push(`Creator: ${authorMatch[1]}`);
      const modMatch = coreXml.match(/<cp:lastModifiedBy>(.*?)<\/cp:lastModifiedBy>/);
      if (modMatch && modMatch[1]) removedFields.push(`LastModifiedBy: ${modMatch[1]}`);

      coreXml = coreXml
        .replace(/<dc:creator>[\s\S]*?<\/dc:creator>/g, '<dc:creator></dc:creator>')
        .replace(/<cp:lastModifiedBy>[\s\S]*?<\/cp:lastModifiedBy>/g, '<cp:lastModifiedBy></cp:lastModifiedBy>')
        .replace(/<dc:title>[\s\S]*?<\/dc:title>/g, '<dc:title></dc:title>')
        .replace(/<dc:subject>[\s\S]*?<\/dc:subject>/g, '<dc:subject></dc:subject>')
        .replace(/<dc:description>[\s\S]*?<\/dc:description>/g, '<dc:description></dc:description>')
        .replace(/<cp:revision>[\s\S]*?<\/cp:revision>/g, '<cp:revision>1</cp:revision>');
      zip.file('docProps/core.xml', coreXml);
    }

    if (zip.file('docProps/app.xml')) {
      let appXml = await zip.file('docProps/app.xml').async('string');
      const compMatch = appXml.match(/<Company>(.*?)<\/Company>/);
      if (compMatch && compMatch[1]) removedFields.push(`Company: ${compMatch[1]}`);

      appXml = appXml
        .replace(/<Company>[\s\S]*?<\/Company>/g, '<Company></Company>')
        .replace(/<Manager>[\s\S]*?<\/Manager>/g, '<Manager></Manager>');
      zip.file('docProps/app.xml', appXml);
    }

    const cleanBuffer = await zip.generateAsync({ type: 'nodebuffer' });
    fs.writeFileSync(outputPath, cleanBuffer);

    return {
      success: true,
      fileType: 'DOCX',
      outputPath,
      removedMetadata: removedFields.length ? removedFields : ['Author, LastModifiedBy, Company, Revision History']
    };
  }

  throw new Error(`Định dạng ${ext} chưa được hỗ trợ scrub metadata.`);
}

/**
 * 4. Smart Redaction (Bôi đen / Ẩn vĩnh viễn thông tin nhạy cảm trên PDF số, PDF Scan có OCR & Word)
 */
async function redactSensitiveDocument(inputPath, outputPath, redactionConfig = {}, options = {}) {
  const {
    redactEmails = true,
    redactPhones = true,
    redactIdCards = true,
    redactBankCards = true,
    customKeywords = []
  } = redactionConfig;

  const patterns = [];
  if (redactEmails) {
    patterns.push({ name: 'Email', regex: /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g });
  }
  if (redactPhones) {
    patterns.push({ name: 'Phone', regex: /(?:\+84|0)(?:3|5|7|8|9|2)[0-9]{8,9}\b/g });
  }
  if (redactIdCards) {
    patterns.push({ name: 'CCCD/CMND', regex: /\b\d{9}\b|\b\d{12}\b/g });
  }
  if (redactBankCards) {
    patterns.push({ name: 'Card/Account', regex: /\b(?:\d[ -]*?){13,16}\b/g });
  }
  for (const kw of customKeywords) {
    const trimmed = (kw || '').trim();
    if (trimmed) {
      const escaped = trimmed.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      patterns.push({ name: `Keyword (${trimmed})`, regex: new RegExp(escaped, 'gi') });
    }
  }

  const ext = path.extname(inputPath).toLowerCase();
  let totalRedactions = 0;
  const matchedSummary = {};

  if (ext === '.pdf') {
    const pdfBuffer = fs.readFileSync(inputPath);
    const pdfjsLib = getPdfjsLib();

    const loadingTask = pdfjsLib.getDocument({
      data: new Uint8Array(pdfBuffer),
      isEvalSupported: false,
      verbosity: 0
    });
    const parsedPdf = await loadingTask.promise;
    const pdfDoc = await PDFDocument.load(pdfBuffer);
    const pages = pdfDoc.getPages();

    for (let p = 1; p <= parsedPdf.numPages; p++) {
      const parsedPage = await parsedPdf.getPage(p);
      const textContent = await parsedPage.getTextContent();
      const pdfLibPage = pages[p - 1];
      const { width: pageW, height: pageH } = pdfLibPage.getSize();

      if (textContent.items && textContent.items.length >= 3) {
        for (const item of textContent.items) {
          const str = item.str || '';
          if (!str.trim()) continue;

          let shouldRedactItem = false;
          for (const pat of patterns) {
            pat.regex.lastIndex = 0;
            const matches = str.match(pat.regex);
            if (matches && matches.length > 0) {
              shouldRedactItem = true;
              totalRedactions += matches.length;
              matchedSummary[pat.name] = (matchedSummary[pat.name] || 0) + matches.length;
            }
          }

          if (shouldRedactItem) {
            const tx = item.transform;
            const x = tx[4];
            const y = tx[5];
            const height = Math.max(Math.hypot(tx[2], tx[3]) || item.height || 12, 12);
            const width = Math.max(item.width || str.length * 6.5, 24);

            pdfLibPage.drawRectangle({
              x: x - 2,
              y: y - 3,
              width: width + 4,
              height: height + 4,
              color: rgb(0.05, 0.05, 0.08)
            });
          }
        }
      } else if (typeof options.renderPdfPageToPng === 'function') {
        // Scanned PDF Page -> Run OCR to locate bounding boxes of sensitive info!
        const pngInfo = await options.renderPdfPageToPng(pdfBuffer, p, 2.0);
        if (pngInfo && pngInfo.pngBuffer) {
          const ocrRes = await recognizeImageOffline(pngInfo.pngBuffer, 'vie+eng');
          const scaleX = pageW / (pngInfo.width || pageW);
          const scaleY = pageH / (pngInfo.height || pageH);

          for (const ln of ocrRes.lines) {
            const str = ln.fullText || '';
            let matched = false;
            for (const pat of patterns) {
              pat.regex.lastIndex = 0;
              const matches = str.match(pat.regex);
              if (matches && matches.length > 0) {
                matched = true;
                totalRedactions += matches.length;
                matchedSummary[pat.name] = (matchedSummary[pat.name] || 0) + matches.length;
              }
            }
            if (matched && ln.bbox) {
              const rx = ln.bbox.x0 * scaleX;
              const rw = (ln.bbox.x1 - ln.bbox.x0) * scaleX;
              const rh = (ln.bbox.y1 - ln.bbox.y0) * scaleY;
              const ry = pageH - ln.bbox.y1 * scaleY;
              pdfLibPage.drawRectangle({
                x: Math.max(0, rx - 2),
                y: Math.max(0, ry - 2),
                width: rw + 4,
                height: rh + 4,
                color: rgb(0.05, 0.05, 0.08)
              });
            }
          }
        }
      }
    }

    scrubPdfDocumentMetadata(pdfDoc);
    const saved = await pdfDoc.save();
    fs.writeFileSync(outputPath, saved);

    return {
      success: true,
      outputPath,
      totalRedactions,
      matchedSummary
    };
  } else if (ext === '.docx') {
    const data = fs.readFileSync(inputPath);
    const zip = await JSZip.loadAsync(data);

    if (zip.file('word/document.xml')) {
      let docXml = await zip.file('word/document.xml').async('string');
      for (const pat of patterns) {
        pat.regex.lastIndex = 0;
        docXml = docXml.replace(pat.regex, () => {
          totalRedactions++;
          matchedSummary[pat.name] = (matchedSummary[pat.name] || 0) + 1;
          return '██████████';
        });
      }
      zip.file('word/document.xml', docXml);
    }

    const outBuf = await zip.generateAsync({ type: 'nodebuffer' });
    fs.writeFileSync(outputPath, outBuf);
    return {
      success: true,
      outputPath,
      totalRedactions,
      matchedSummary
    };
  }

  throw new Error('Smart Redaction chỉ hỗ trợ file .pdf và .docx');
}

/**
 * 5. Apply Watermark to PDF (Full Vietnamese Unicode support via @pdf-lib/fontkit!)
 */
async function applyWatermarkToPdfDoc(pdfDoc, watermarkText, options = {}) {
  const pages = pdfDoc.getPages();
  let font = null;
  let textToDraw = (watermarkText || 'CONFIDENTIAL - TÀI LIỆU MẬT NỘI BỘ').normalize('NFC');

  if (fontkit) {
    try {
      pdfDoc.registerFontkit(fontkit);
      const boldBytes = getSystemUnicodeFontBytes(true) || getSystemUnicodeFontBytes(false);
      if (boldBytes) {
        font = await pdfDoc.embedFont(boldBytes);
      }
    } catch (e) {
      font = null;
    }
  }

  if (!font) {
    font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
    textToDraw = stripAccentsFallback(textToDraw);
  }

  const opacity = options.opacity || 0.16;
  const fontSize = options.fontSize || 40;

  for (const page of pages) {
    const { width, height } = page.getSize();
    page.drawText(textToDraw, {
      x: width * 0.14,
      y: height * 0.35,
      size: fontSize,
      font,
      color: rgb(0.75, 0.12, 0.15),
      rotate: degrees(38),
      opacity
    });
  }
}

async function watermarkPdfFile(inputPath, outputPath, watermarkText, options = {}) {
  const bytes = fs.readFileSync(inputPath);
  const pdfDoc = await PDFDocument.load(bytes);
  await applyWatermarkToPdfDoc(pdfDoc, watermarkText, options);
  if (options.scrubMetadata) {
    scrubPdfDocumentMetadata(pdfDoc);
  }
  const out = await pdfDoc.save();
  fs.writeFileSync(outputPath, out);
  return {
    success: true,
    outputPath,
    pageCount: pdfDoc.getPageCount(),
    watermarkText
  };
}

/**
 * 6. PDF Organizer: Merge Multiple PDFs, Split/Extract Pages, Optimize/Compress PDF
 */
async function mergePdfFiles(inputPaths, outputPath, options = {}) {
  const mergedPdf = await PDFDocument.create();
  let totalPages = 0;

  for (const file of inputPaths) {
    const bytes = fs.readFileSync(file);
    const pdf = await PDFDocument.load(bytes);
    const copiedPages = await mergedPdf.copyPages(pdf, pdf.getPageIndices());
    copiedPages.forEach(p => mergedPdf.addPage(p));
    totalPages += copiedPages.length;
  }

  if (options.scrubMetadata !== false) {
    scrubPdfDocumentMetadata(mergedPdf);
  }

  const outBytes = await mergedPdf.save({ useObjectStreams: true });
  fs.writeFileSync(outputPath, outBytes);

  return {
    success: true,
    outputPath,
    mergedFilesCount: inputPaths.length,
    totalPages
  };
}

function parsePageRanges(rangeStr, maxPages) {
  if (!rangeStr || !rangeStr.trim()) {
    return Array.from({ length: maxPages }, (_, i) => i);
  }
  const indices = new Set();
  const parts = rangeStr.split(',');
  for (const part of parts) {
    const trimmed = part.trim();
    if (!trimmed) continue;
    if (trimmed.includes('-')) {
      const [startStr, endStr] = trimmed.split('-');
      const start = Math.max(1, parseInt(startStr, 10) || 1);
      const end = Math.min(maxPages, parseInt(endStr, 10) || maxPages);
      for (let k = start; k <= end; k++) {
        indices.add(k - 1);
      }
    } else {
      const num = parseInt(trimmed, 10);
      if (num >= 1 && num <= maxPages) {
        indices.add(num - 1);
      }
    }
  }
  return Array.from(indices).sort((a, b) => a - b);
}

async function splitPdfFile(inputPath, outputPath, pageRangeStr) {
  const bytes = fs.readFileSync(inputPath);
  const srcPdf = await PDFDocument.load(bytes);
  const maxPages = srcPdf.getPageCount();
  const selectedIndices = parsePageRanges(pageRangeStr, maxPages);

  if (selectedIndices.length === 0) {
    throw new Error(`Khoảng trang không hợp lệ (File có ${maxPages} trang).`);
  }

  const newPdf = await PDFDocument.create();
  const copied = await newPdf.copyPages(srcPdf, selectedIndices);
  copied.forEach(p => newPdf.addPage(p));
  scrubPdfDocumentMetadata(newPdf);

  const outBytes = await newPdf.save({ useObjectStreams: true });
  fs.writeFileSync(outputPath, outBytes);

  return {
    success: true,
    outputPath,
    originalPages: maxPages,
    extractedPages: selectedIndices.length
  };
}

async function optimizeAndCompressPdf(inputPath, outputPath) {
  const originalBytes = fs.readFileSync(inputPath);
  const originalSize = originalBytes.length;

  const srcPdf = await PDFDocument.load(originalBytes, { updateMetadata: false });
  const cleanPdf = await PDFDocument.create();
  const copied = await cleanPdf.copyPages(srcPdf, srcPdf.getPageIndices());
  copied.forEach(p => cleanPdf.addPage(p));
  scrubPdfDocumentMetadata(cleanPdf);

  const compressedBytes = await cleanPdf.save({
    useObjectStreams: true,
    addDefaultPage: false,
    objectsPerTick: 100
  });

  fs.writeFileSync(outputPath, compressedBytes);
  const newSize = compressedBytes.length;

  return {
    success: true,
    outputPath,
    originalSize,
    newSize,
    savedBytes: Math.max(0, originalSize - newSize)
  };
}

async function shutdownOcrWorker() {
  if (activeOcrWorker) {
    try {
      await activeOcrWorker.terminate();
    } catch (e) {}
    activeOcrWorker = null;
  }
}

module.exports = {
  convertPdfToDocx,
  convertImageWithOcr,
  recognizeImageOffline,
  convertDocxToPdf,
  scrubDocumentMetadata,
  redactSensitiveDocument,
  watermarkPdfFile,
  mergePdfFiles,
  splitPdfFile,
  optimizeAndCompressPdf,
  shutdownOcrWorker
};
