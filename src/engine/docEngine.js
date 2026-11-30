const fs = require('fs');
const path = require('path');
const { PDFDocument, rgb, degrees, StandardFonts } = require('pdf-lib');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  AlignmentType,
  BorderStyle,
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

async function getOfflineOcrWorker(lang = 'vie+eng', onProgress = null) {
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

/**
 * Run offline OCR on an image buffer or image path and return structured lines + bounding boxes
 */
async function recognizeImageOffline(imageInput, lang = 'vie+eng', onProgress = null) {
  const worker = await getOfflineOcrWorker(lang, onProgress);
  const { data } = await worker.recognize(imageInput);
  const lines = [];

  if (data && Array.isArray(data.lines) && data.lines.length > 0) {
    for (const ln of data.lines) {
      const cleanText = (ln.text || '').replace(/\r?\n/g, ' ').trim();
      if (!cleanText) continue;
      const bbox = ln.bbox || { x0: 0, y0: 0, x1: 200, y1: 20 };
      const boxHeight = Math.max(10, (bbox.y1 - bbox.y0) || 14);
      lines.push({
        y: bbox.y0,
        fontSize: boxHeight > 32 ? 17 : boxHeight > 24 ? 14 : 11.5,
        isBold: boxHeight > 26 || (ln.confidence > 85 && cleanText === cleanText.toUpperCase() && cleanText.length > 4 && cleanText.length < 80),
        segments: [
          {
            text: cleanText.normalize('NFC'),
            startX: bbox.x0,
            endX: bbox.x1,
            isBold: false,
            height: boxHeight
          }
        ],
        fullText: cleanText.normalize('NFC'),
        bbox,
        words: (ln.words || []).map(w => ({
          text: (w.text || '').trim(),
          bbox: w.bbox
        }))
      });
    }
  } else if (data && data.text) {
    const rawLines = data.text.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
    rawLines.forEach((txt, idx) => {
      lines.push({
        y: idx * 20,
        fontSize: 11.5,
        isBold: false,
        segments: [{ text: txt.normalize('NFC'), startX: 0, endX: 400, isBold: false, height: 12 }],
        fullText: txt.normalize('NFC')
      });
    });
  }

  return {
    text: (data && data.text ? data.text : '').normalize('NFC'),
    confidence: data ? Math.round(data.confidence || 0) : 0,
    lines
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
        const fontHeight = Math.round(Math.hypot(tx[2], tx[3]) || item.height || 12);
        const fontName = item.fontName || '';
        const isBold = /bold|black|heavy|demi/i.test(fontName);
        const isItalic = /italic|oblique/i.test(fontName);
        return {
          text: item.str.normalize('NFC'),
          x,
          y,
          width: item.width || 0,
          height: fontHeight,
          isBold,
          isItalic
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
      const pngInfo = await options.renderPdfPageToPng(pdfBuffer, pageNum, 2.0);
      if (pngInfo && pngInfo.pngBuffer) {
        const ocrRes = await recognizeImageOffline(
          pngInfo.pngBuffer,
          options.ocrLang || 'vie+eng'
        );
        ocrPagesCount++;
        pages.push({
          pageNumber: pageNum,
          width: viewport.width,
          height: viewport.height,
          ocrUsed: true,
          ocrConfidence: ocrRes.confidence,
          renderWidth: pngInfo.width,
          renderHeight: pngInfo.height,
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
          isBold: item.isBold,
          isItalic: item.isItalic
        };
        lines.push(matchedLine);
      } else {
        matchedLine.items.push(item);
        if (item.height > matchedLine.maxHeight) matchedLine.maxHeight = item.height;
        if (item.isBold) matchedLine.isBold = true;
        if (item.isItalic) matchedLine.isItalic = true;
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
            isItalic: it.isItalic,
            height: it.height
          };
        } else {
          const gap = it.x - currentSeg.endX;
          if (gap > 24) {
            segments.push(currentSeg);
            currentSeg = {
              text: it.text,
              startX: it.x,
              endX: it.x + it.width,
              isBold: it.isBold,
              isItalic: it.isItalic,
              height: it.height
            };
          } else {
            const needSpace = gap > 1.5 && !currentSeg.text.endsWith(' ') && !it.text.startsWith(' ');
            currentSeg.text += (needSpace ? ' ' : '') + it.text;
            currentSeg.endX = Math.max(currentSeg.endX, it.x + it.width);
            if (it.isBold) currentSeg.isBold = true;
            if (it.isItalic) currentSeg.isItalic = true;
          }
        }
      }
      if (currentSeg) segments.push(currentSeg);

      return {
        y: line.y,
        fontSize: line.maxHeight,
        isBold: line.isBold,
        isItalic: line.isItalic,
        startX: segments.length ? segments[0].startX : 0,
        endX: segments.length ? segments[segments.length - 1].endX : 0,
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
 * Helper to build a Word (.docx) file from extracted/OCR'd pages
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

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const page = pages[pIdx];
    const lines = page.lines;
    const pageW = page.width || 595.28;
    const midX = pageW * 0.45;

    // Determine page left margin from minimum startX of normal lines
    const validStarts = lines
      .map(l => (l.segments && l.segments.length ? l.segments[0].startX : 0))
      .filter(x => x > 15 && x < pageW * 0.35);
    const baseLeftMargin = validStarts.length ? Math.min(...validStarts) : 56;

    let i = 0;
    while (i < lines.length) {
      const line = lines[i];

      // 1. Detect 2-column split rows OR multi-column tables!
      // A line is a 2-column split if it has 2 segments where segment[0] starts on the left and segment[1] starts past midX,
      // OR if it's part of a block where lines alternate/share left & right column positions (like "Nơi nhận:" on left and "KT. TRƯỞNG PHÒNG / Phạm Sỹ Hải" on right!)
      const hasTwoColumnSplit =
        line.segments &&
        line.segments.length === 2 &&
        line.segments[0].startX < midX &&
        line.segments[1].startX >= midX * 0.85;

      if (hasTwoColumnSplit) {
        const leftColParagraphs = [];
        const rightColParagraphs = [];
        let j = i;

        while (j < lines.length) {
          const cur = lines[j];
          const segs = cur.segments || [];
          if (segs.length === 0) {
            j++;
            continue;
          }

          // Check vertical gap to previous line in block - if huge gap (> 130pt), stop block unless it's the signature name line!
          if (j > i) {
            const prevY = lines[j - 1].y;
            const dy = Math.abs(prevY - cur.y);
            if (dy > 130) break;

            // If we hit a normal full-width paragraph (starts on left and extends past 65% of page width as a single segment), end the 2-column block
            if (segs.length === 1 && segs[0].startX < midX * 0.8 && segs[0].endX > pageW * 0.65) {
              break;
            }
          }

          if (segs.length === 2 && segs[0].startX < midX && segs[1].startX >= midX * 0.85) {
            // Both left and right column on this row
            const leftSeg = segs[0];
            const rightSeg = segs[1];
            totalWords += leftSeg.text.split(/\s+/).filter(Boolean).length + rightSeg.text.split(/\s+/).filter(Boolean).length;

            leftColParagraphs.push(
              new Paragraph({
                spacing: { after: 80, line: 260 },
                children: [
                  new TextRun({
                    text: leftSeg.text,
                    bold: leftSeg.isBold,
                    italics: leftSeg.isItalic || /^nơi nhận/i.test(leftSeg.text.trim()),
                    size: Math.max(20, Math.min(28, Math.round((leftSeg.height || cur.fontSize || 12) * 2))),
                    font: 'Times New Roman'
                  })
                ]
              })
            );

            rightColParagraphs.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 80, line: 260 },
                children: [
                  new TextRun({
                    text: rightSeg.text,
                    bold: rightSeg.isBold || /^[A-ZÀÁẠẢÃÂẦẤẬẨẪĂẰẮẶẲẴÈÉẸẺẼÊỀẾỆỂỄÌÍỊỈĨÒÓỌỎÕÔỒỐỘỔỖƠỜỚỢỞỠÙÚỤỦŨƯỪỨỰỬỮỲÝỴỶỸĐ\s.]+$/.test(rightSeg.text.trim()),
                    italics: rightSeg.isItalic,
                    size: Math.max(22, Math.min(28, Math.round((rightSeg.height || cur.fontSize || 12) * 2))),
                    font: 'Times New Roman'
                  })
                ]
              })
            );
            j++;
          } else if (segs.length === 1 && segs[0].startX >= midX * 0.85) {
            // Right-column only line (e.g. signer's name "Phạm Sỹ Hải" or title below)
            const rightSeg = segs[0];
            const dy = j > i ? Math.abs(lines[j - 1].y - cur.y) : 14;
            const beforeSpace = dy > 35 ? Math.min(1400, Math.round(dy * 15)) : 0;
            totalWords += rightSeg.text.split(/\s+/).filter(Boolean).length;

            rightColParagraphs.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: beforeSpace, after: 80, line: 260 },
                children: [
                  new TextRun({
                    text: rightSeg.text,
                    bold: rightSeg.isBold || true,
                    italics: rightSeg.isItalic,
                    size: Math.max(22, Math.min(28, Math.round((rightSeg.height || cur.fontSize || 12) * 2))),
                    font: 'Times New Roman'
                  })
                ]
              })
            );
            j++;
          } else if (segs.length === 1 && segs[0].startX < midX * 0.85 && segs[0].endX <= pageW * 0.65) {
            // Left-column only short line (e.g., "- Các Khoa, Phòng...", "- Lưu: TTPC.")
            const leftSeg = segs[0];
            totalWords += leftSeg.text.split(/\s+/).filter(Boolean).length;

            leftColParagraphs.push(
              new Paragraph({
                spacing: { after: 80, line: 260 },
                children: [
                  new TextRun({
                    text: leftSeg.text,
                    bold: leftSeg.isBold,
                    italics: leftSeg.isItalic,
                    size: Math.max(20, Math.min(26, Math.round((leftSeg.height || cur.fontSize || 11) * 2))),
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

        detectedTables++;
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
                    width: { size: 52, type: WidthType.PERCENTAGE },
                    borders: noBorders,
                    children: leftColParagraphs.length ? leftColParagraphs : [new Paragraph({ text: '' })]
                  }),
                  new TableCell({
                    width: { size: 48, type: WidthType.PERCENTAGE },
                    borders: noBorders,
                    children: rightColParagraphs.length ? rightColParagraphs : [new Paragraph({ text: '' })]
                  })
                ]
              })
            ]
          })
        );
        docChildren.push(new Paragraph({ text: '' }));
        i = j;
        continue;
      }

      // 2. Standard 3+ column data table detection
      if (line.segments && line.segments.length >= 2) {
        const tableLines = [line];
        const colCount = line.segments.length;
        let j = i + 1;
        while (
          j < lines.length &&
          lines[j].segments &&
          lines[j].segments.length >= 2 &&
          Math.abs(lines[j].segments.length - colCount) <= 1
        ) {
          tableLines.push(lines[j]);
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
                          italics: seg && seg.isItalic,
                          size: Math.max(20, Math.min(28, Math.round((tLine.fontSize || 12) * 2))),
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
              rows
            })
          );
          docChildren.push(new Paragraph({ text: '' }));
          i = j;
          continue;
        }
      }

      // 3. Merge wrapped lines of the same paragraph OR preserve distinct alignment/indentation!
      const text = (line.fullText || '').trim();
      if (text) {
        const ptSize = line.fontSize || 12;
        const isHeading1 = ptSize >= 16.5;
        const isHeading2 = ptSize >= 14 && ptSize < 16.5;
        const lineStartX = line.startX || (line.segments && line.segments[0] ? line.segments[0].startX : baseLeftMargin);
        const lineEndX = line.endX || (line.segments && line.segments.length ? line.segments[line.segments.length - 1].endX : pageW - baseLeftMargin);
        const lineWidth = Math.max(10, lineEndX - lineStartX);

        // Determine horizontal alignment & indentation from X coordinates
        let alignment = AlignmentType.LEFT;
        let indentLeftTwips = 0;
        const centerOffset = Math.abs((lineStartX + lineEndX) / 2 - pageW / 2);

        if (lineStartX >= pageW * 0.48) {
          // Right-side signature block or title that wasn't part of a 2-col row
          indentLeftTwips = Math.round((lineStartX - baseLeftMargin) * 18);
          alignment = AlignmentType.CENTER;
        } else if (centerOffset < 28 && lineStartX > baseLeftMargin + 35 && lineWidth < pageW * 0.72) {
          alignment = AlignmentType.CENTER;
        } else if (lineStartX > baseLeftMargin + 14) {
          indentLeftTwips = Math.min(4500, Math.round((lineStartX - baseLeftMargin) * 15));
        }

        // Group wrapped lines belonging to the same paragraph
        let combinedText = text;
        let k = i + 1;
        while (
          k < lines.length &&
          !isHeading1 &&
          !isHeading2 &&
          alignment === AlignmentType.LEFT &&
          lines[k].segments &&
          lines[k].segments.length === 1
        ) {
          const nextLine = lines[k];
          const nextText = (nextLine.fullText || '').trim();
          if (!nextText) break;
          const dy = Math.abs(lines[k - 1].y - nextLine.y);
          const nextStartX = nextLine.startX || nextLine.segments[0].startX;
          const prevEndX = lines[k - 1].endX || (lines[k - 1].segments[0] ? lines[k - 1].segments[0].endX : 0);

          // Stop merging if next line starts a new bullet/dash/number item, or vertical gap is large, or previous line didn't reach near right margin
          if (
            dy > (ptSize * 1.85) ||
            /^[-+•*]|\d+[.)]/.test(nextText) ||
            /^nơi nhận/i.test(nextText) ||
            prevEndX < pageW * 0.72 ||
            nextStartX > baseLeftMargin + 30
          ) {
            break;
          }
          combinedText += ' ' + nextText;
          k++;
        }

        totalWords += combinedText.split(/\s+/).filter(Boolean).length;
        const isJustified = combinedText.length > 95 && alignment === AlignmentType.LEFT;

        docChildren.push(
          new Paragraph({
            heading: isHeading1
              ? HeadingLevel.HEADING_1
              : isHeading2
              ? HeadingLevel.HEADING_2
              : undefined,
            alignment: isJustified ? AlignmentType.JUSTIFIED : alignment,
            indent: indentLeftTwips > 0 ? { firstLine: indentLeftTwips } : undefined,
            spacing: {
              after: isHeading1 ? 200 : isHeading2 ? 150 : 100,
              line: 276
            },
            children: [
              new TextRun({
                text: combinedText,
                bold: line.isBold || isHeading1 || isHeading2,
                italics: line.isItalic || /^nơi nhận/i.test(combinedText),
                size: Math.max(22, Math.min(48, Math.round(ptSize * 2))),
                font: 'Times New Roman'
              })
            ]
          })
        );

        i = k;
        continue;
      }

      i++;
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

  const doc = new Document({
    creator: options.scrubMetadata ? '' : 'PrivateDoc Studio Pro',
    title: options.scrubMetadata ? '' : path.basename(inputPath, path.extname(inputPath)),
    description: options.scrubMetadata ? '' : 'Converted 100% locally offline',
    sections: [
      {
        properties: {},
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

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getAttr(tagStr, attrName) {
  const regex = new RegExp(`(?:^|\\s)${attrName}="([^"]*)"`, 'i');
  const m = tagStr.match(regex);
  return m ? m[1] : null;
}

/**
 * High-Fidelity OpenXML (.docx) -> HTML Layout Renderer
 * Preserves Word Tab Stops (<w:tab/> -> 2-column left/right split for administrative signatures!),
 * Paragraph Alignment (center/right/both/left), Left/Right/FirstLine Indentations,
 * Font Family (Times New Roman/Arial), Font Sizes, Bold/Italic/Underline, and Bordered/Borderless Tables!
 */
async function convertDocxXmlToFidelityHtml(docxPath) {
  const data = fs.readFileSync(docxPath);
  const zip = await JSZip.loadAsync(data);
  if (!zip.file('word/document.xml')) return null;

  const docXml = await zip.file('word/document.xml').async('string');

  // Extract body inner XML
  const bodyMatch = docXml.match(/<w:body[^>]*>([\s\S]*?)<\/w:body>/);
  const bodyXml = bodyMatch ? bodyMatch[1] : docXml;

  function renderRunXml(rXml) {
    const rPrMatch = rXml.match(/<w:rPr>([\s\S]*?)<\/w:rPr>/);
    const rPr = rPrMatch ? rPrMatch[1] : '';

    const isBold = /<w:b(?:\s|\/|>)/.test(rPr) && !/<w:b\s+w:val="(?:0|false)"/.test(rPr);
    const isItalic = /<w:i(?:\s|\/|>)/.test(rPr) && !/<w:i\s+w:val="(?:0|false)"/.test(rPr);
    const isUnderline = /<w:u(?:\s|\/|>)/.test(rPr) && !/<w:u\s+w:val="none"/.test(rPr);

    let fontSizePt = null;
    const szMatch = rPr.match(/<w:sz\s+w:val="(\d+)"/);
    if (szMatch) {
      fontSizePt = parseInt(szMatch[1], 10) / 2;
    }

    let fontFamily = null;
    const fontMatch = rPr.match(/<w:rFonts[^>]*w:ascii="([^"]+)"/);
    if (fontMatch) {
      fontFamily = fontMatch[1];
    }

    // Tokenize run content: <w:t> (which may also contain literal '\t'!), <w:tab/>, <w:br/>
    const tokenRegex = /<w:t(?:\s+[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab(?:\s+[^>]*)?\/>|<w:br(?:\s+[^>]*)?\/>|<w:cr(?:\s+[^>]*)?\/>/g;
    let tok;
    let pieces = [];
    while ((tok = tokenRegex.exec(rXml)) !== null) {
      if (tok[0].startsWith('<w:tab')) {
        pieces.push({ type: 'tab' });
      } else if (tok[0].startsWith('<w:br') || tok[0].startsWith('<w:cr')) {
        pieces.push({ type: 'br' });
      } else {
        const rawTxt = tok[1] || '';
        if (rawTxt.includes('\t')) {
          const tabParts = rawTxt.split('\t');
          tabParts.forEach((part, idx) => {
            if (part) pieces.push({ type: 'text', text: part });
            if (idx < tabParts.length - 1) pieces.push({ type: 'tab' });
          });
        } else {
          pieces.push({ type: 'text', text: rawTxt });
        }
      }
    }

    const styles = [];
    if (isBold) styles.push('font-weight:700');
    if (isItalic) styles.push('font-style:italic');
    if (isUnderline) styles.push('text-decoration:underline');
    if (fontSizePt) styles.push(`font-size:${fontSizePt}pt`);
    if (fontFamily) styles.push(`font-family:'${fontFamily}', 'Times New Roman', serif`);

    const styleAttr = styles.length ? ` style="${styles.join(';')}"` : '';

    return pieces.map(p => {
      if (p.type === 'tab') {
        return { isTab: true, html: '<span class="docx-tab"></span>' };
      }
      if (p.type === 'br') {
        return { isTab: false, html: '<br/>' };
      }
      const txt = escapeHtml(p.text);
      return {
        isTab: false,
        rawText: p.text,
        html: styleAttr ? `<span${styleAttr}>${txt}</span>` : txt
      };
    });
  }

  function parseParagraphInfo(pXml) {
    const pPrMatch = pXml.match(/<w:pPr>([\s\S]*?)<\/w:pPr>/);
    const pPr = pPrMatch ? pPrMatch[1] : '';

    let align = 'left';
    const jcMatch = pPr.match(/<w:jc\s+w:val="([^"]+)"/);
    if (jcMatch) {
      const val = jcMatch[1];
      if (val === 'center') align = 'center';
      else if (val === 'right' || val === 'end') align = 'right';
      else if (val === 'both' || val === 'distribute') align = 'justify';
    }

    let indentLeftPt = 0;
    let firstLinePt = 0;
    let hangingPt = 0;
    const indMatch = pPr.match(/<w:ind\s+([^>]+)\/>/);
    if (indMatch) {
      const attrs = indMatch[1];
      const leftVal = getAttr(attrs, 'w:left') || getAttr(attrs, 'w:start');
      const firstLineVal = getAttr(attrs, 'w:firstLine');
      const hangingVal = getAttr(attrs, 'w:hanging');
      if (leftVal) indentLeftPt = Math.round(parseInt(leftVal, 10) / 20);
      if (firstLineVal) firstLinePt = Math.round(parseInt(firstLineVal, 10) / 20);
      if (hangingVal) hangingPt = Math.round(parseInt(hangingVal, 10) / 20);
    }

    let spaceBeforePt = 0;
    let spaceAfterPt = 4;
    const spacingMatch = pPr.match(/<w:spacing\s+([^>]+)\/>/);
    if (spacingMatch) {
      const attrs = spacingMatch[1];
      const bef = getAttr(attrs, 'w:before');
      const aft = getAttr(attrs, 'w:after');
      if (bef) spaceBeforePt = Math.min(36, Math.round(parseInt(bef, 10) / 20));
      if (aft) spaceAfterPt = Math.min(36, Math.round(parseInt(aft, 10) / 20));
    }

    // Extract runs
    const runRegex = /<w:r(?:\s+[^>]*)?>([\s\S]*?)<\/w:r>/g;
    let rMatch;
    const tokens = [];
    while ((rMatch = runRegex.exec(pXml)) !== null) {
      const runPieces = renderRunXml(rMatch[1]);
      tokens.push(...runPieces);
    }

    // Group tokens separated by tabs into columns!
    // (In Vietnamese documents, "Nơi nhận: [TAB] KT. TRƯỞNG PHÒNG" or "[TAB][TAB] Phạm Sỹ Hải" uses tabs to position the right signature block!)
    const tabSegments = [];
    let currentHtml = '';
    let currentRaw = '';
    let leadingTabs = 0;
    let seenNonTab = false;

    for (const t of tokens) {
      if (t.isTab) {
        if (!seenNonTab) {
          leadingTabs++;
        } else {
          if (currentHtml.trim()) {
            tabSegments.push({ html: currentHtml, raw: currentRaw.trim() });
            currentHtml = '';
            currentRaw = '';
          }
        }
      } else {
        seenNonTab = true;
        currentHtml += t.html;
        currentRaw += t.rawText || '';
      }
    }
    if (currentHtml.trim()) {
      tabSegments.push({ html: currentHtml, raw: currentRaw.trim() });
    }

    // Detect if a single paragraph uses multiple spaces (8+ spaces) to separate left & right signature columns
    if (tabSegments.length === 1 && /\s{8,}/.test(tabSegments[0].raw)) {
      const parts = tabSegments[0].raw.split(/\s{8,}/).filter(Boolean);
      if (parts.length === 2) {
        // Split into 2 segments
        const splitHtml = tabSegments[0].html.split(/\s{8,}/);
        if (splitHtml.length >= 2) {
          return {
            align,
            indentLeftPt,
            firstLinePt,
            hangingPt,
            spaceBeforePt,
            spaceAfterPt,
            leadingTabs,
            isTwoColumnRow: true,
            leftHtml: splitHtml[0],
            rightHtml: splitHtml.slice(1).join(' ')
          };
        }
      }
    }

    const isTwoColumnRow = tabSegments.length >= 2;
    const isRightColumnOnly =
      !isTwoColumnRow &&
      tabSegments.length === 1 &&
      (leadingTabs >= 2 || indentLeftPt >= 160 || (leadingTabs === 1 && indentLeftPt >= 90));

    return {
      align,
      indentLeftPt,
      firstLinePt,
      hangingPt,
      spaceBeforePt,
      spaceAfterPt,
      leadingTabs,
      isTwoColumnRow,
      isRightColumnOnly,
      leftHtml: isTwoColumnRow ? tabSegments[0].html : (!isRightColumnOnly && tabSegments[0] ? tabSegments[0].html : ''),
      rightHtml: isTwoColumnRow
        ? tabSegments.slice(1).map(s => s.html).join(' &nbsp; ')
        : (isRightColumnOnly && tabSegments[0] ? tabSegments[0].html : ''),
      fullHtml: tabSegments.map(s => s.html).join('&emsp;&emsp;'),
      rawText: tabSegments.map(s => s.raw).join(' ').trim()
    };
  }

  function renderTableXml(tblXml) {
    // Check if table has visible borders in tblPr
    const hasNoBorder = /<w:tblBorders>[\s\S]*?<w:top\s+w:val="(?:none|nil)"/i.test(tblXml);
    const borderClass = hasNoBorder ? ' class="borderless-table"' : '';

    const trRegex = /<w:tr(?:\s+[^>]*)?>([\s\S]*?)<\/w:tr>/g;
    let trMatch;
    const rowsHtml = [];

    while ((trMatch = trRegex.exec(tblXml)) !== null) {
      const trContent = trMatch[1];
      const tcRegex = /<w:tc(?:\s+[^>]*)?>([\s\S]*?)<\/w:tc>/g;
      let tcMatch;
      const cellsHtml = [];

      while ((tcMatch = tcRegex.exec(trContent)) !== null) {
        const tcContent = tcMatch[1];
        const cellNoBorder = /<w:tcBorders>[\s\S]*?<w:top\s+w:val="(?:none|nil)"/i.test(tcContent);
        const cellStyle = hasNoBorder || cellNoBorder ? ' style="border:none;padding:2pt 6pt;"' : '';

        const pRegex = /<w:p(?:\s+[^>]*)?>([\s\S]*?)<\/w:p>/g;
        let pMatch;
        const cellParas = [];
        while ((pMatch = pRegex.exec(tcContent)) !== null) {
          const pInfo = parseParagraphInfo(pMatch[1]);
          const pStyle = `text-align:${pInfo.align};margin:${pInfo.spaceBeforePt}pt 0 ${pInfo.spaceAfterPt}pt 0;`;
          cellParas.push(`<p style="${pStyle}">${pInfo.fullHtml || '&nbsp;'}</p>`);
        }
        cellsHtml.push(`<td${cellStyle}>${cellParas.join('')}</td>`);
      }
      rowsHtml.push(`<tr>${cellsHtml.join('')}</tr>`);
    }

    return `<table${borderClass}>${rowsHtml.join('')}</table>`;
  }

  // Parse top-level elements (<w:p> and <w:tbl>) in document order
  const topBlocks = [];
  const blockRegex = /<w:tbl(?:\s+[^>]*)?>[\s\S]*?<\/w:tbl>|<w:p(?:\s+[^>]*)?>([\s\S]*?)<\/w:p>/g;
  let bMatch;
  while ((bMatch = blockRegex.exec(bodyXml)) !== null) {
    if (bMatch[0].startsWith('<w:tbl')) {
      topBlocks.push({ type: 'table', html: renderTableXml(bMatch[0]) });
    } else {
      topBlocks.push({ type: 'para', info: parseParagraphInfo(bMatch[1]) });
    }
  }

  // Group consecutive 2-column / signature tab-stop paragraphs into a clean 2-column borderless layout table!
  const htmlOut = [];
  let idx = 0;
  while (idx < topBlocks.length) {
    const blk = topBlocks[idx];
    if (blk.type === 'table') {
      htmlOut.push(blk.html);
      idx++;
      continue;
    }

    const pInfo = blk.info;
    if (pInfo.isTwoColumnRow) {
      const leftColLines = [];
      const rightColLines = [];
      let j = idx;

      while (j < topBlocks.length && topBlocks[j].type === 'para') {
        const cur = topBlocks[j].info;
        if (cur.isTwoColumnRow) {
          if (cur.leftHtml) leftColLines.push(`<p style="margin:2pt 0;text-align:left;">${cur.leftHtml}</p>`);
          if (cur.rightHtml) rightColLines.push(`<p style="margin:2pt 0;text-align:center;">${cur.rightHtml}</p>`);
          j++;
        } else if (cur.isRightColumnOnly) {
          rightColLines.push(`<p style="margin:6pt 0 2pt 0;text-align:center;">${cur.rightHtml}</p>`);
          j++;
        } else if (!cur.rawText) {
          // Blank line inside signature block -> adds vertical spacing for signature stamp!
          rightColLines.push(`<p style="margin:6pt 0;">&nbsp;</p>`);
          j++;
        } else if (cur.rawText.length < 68 && (/^[-+•*]/.test(cur.rawText) || /^lưu:/i.test(cur.rawText))) {
          // Left column recipient item ("- Các Khoa, Phòng...", "- Lưu: TTPC.")
          leftColLines.push(`<p style="margin:2pt 0;text-align:left;">${cur.fullHtml}</p>`);
          j++;
        } else if (j > idx && cur.rawText.length < 38 && rightColLines.length > 0) {
          // Likely the signer's full name ("Phạm Sỹ Hải") at the bottom of the signature block!
          rightColLines.push(`<p style="margin:14pt 0 2pt 0;text-align:center;font-weight:700;">${cur.fullHtml}</p>`);
          j++;
        } else {
          break;
        }
      }

      htmlOut.push(`
        <table class="borderless-table" style="width:100%;margin-top:8pt;border:none;">
          <tr>
            <td style="width:52%;border:none;vertical-align:top;padding:0 8pt 0 0;">${leftColLines.join('')}</td>
            <td style="width:48%;border:none;vertical-align:top;text-align:center;padding:0;">${rightColLines.join('')}</td>
          </tr>
        </table>
      `);
      idx = j;
      continue;
    }

    // Standard single-column paragraph with exact alignment & indentation preserved
    if (!pInfo.rawText) {
      htmlOut.push('<p style="margin:4pt 0;">&nbsp;</p>');
    } else {
      const styles = [
        `text-align:${pInfo.align}`,
        `margin:${pInfo.spaceBeforePt}pt 0 ${pInfo.spaceAfterPt}pt 0`
      ];
      if (pInfo.indentLeftPt > 0) {
        styles.push(`margin-left:${pInfo.indentLeftPt}pt`);
      }
      if (pInfo.firstLinePt > 0) {
        styles.push(`text-indent:${pInfo.firstLinePt}pt`);
      } else if (pInfo.hangingPt > 0) {
        styles.push(`text-indent:-${pInfo.hangingPt}pt`);
      } else if (pInfo.leadingTabs > 0) {
        styles.push(`text-indent:${pInfo.leadingTabs * 24}pt`);
      }
      htmlOut.push(`<p style="${styles.join(';')}">${pInfo.fullHtml}</p>`);
    }
    idx++;
  }

  return htmlOut.join('\n');
}

/**
 * 2. Convert Word (.docx) -> PDF
 */
async function convertDocxToPdf(inputPath, outputPath, options = {}, electronPrintHtmlToPdf = null) {
  let bodyHtml = null;
  try {
    bodyHtml = await convertDocxXmlToFidelityHtml(inputPath);
  } catch (e) {
    bodyHtml = null;
  }
  if (!bodyHtml) {
    const result = await mammoth.convertToHtml({ path: inputPath });
    bodyHtml = result.value || '<p></p>';
  }

  if (typeof electronPrintHtmlToPdf === 'function') {
    const styledHtml = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <style>
    @page {
      size: A4;
      margin: 20mm 18mm 20mm 22mm;
    }
    body {
      font-family: 'Times New Roman', 'Segoe UI', Arial, serif;
      font-size: 12.5pt;
      line-height: 1.45;
      color: #000000;
      margin: 0;
      padding: 0;
    }
    h1 { font-size: 16pt; font-weight: 700; margin: 10pt 0 6pt 0; }
    h2 { font-size: 14pt; font-weight: 700; margin: 8pt 0 4pt 0; }
    h3 { font-size: 13pt; font-weight: 700; margin: 6pt 0 4pt 0; }
    p { margin: 0 0 5pt 0; }
    table {
      width: 100%;
      border-collapse: collapse;
      margin: 8pt 0;
      font-size: 12pt;
    }
    th, td {
      border: 1px solid #64748b;
      padding: 5pt 7pt;
      text-align: left;
      vertical-align: top;
    }
    table.borderless-table,
    table.borderless-table tr,
    table.borderless-table td,
    table.borderless-table th {
      border: none !important;
      background: transparent !important;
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
      margin: 0 0 6pt 20pt;
    }
  </style>
</head>
<body>
  ${bodyHtml}
</body>
</html>`;

    await electronPrintHtmlToPdf(styledHtml, outputPath);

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
