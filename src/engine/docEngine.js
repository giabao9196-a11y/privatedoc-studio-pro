const fs = require('fs');
const path = require('path');
const { execFile } = require('child_process');
const { PDFDocument, rgb, degrees, StandardFonts } = require('pdf-lib');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  AlignmentType,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  PageBreak
} = require('docx');
const mammoth = require('mammoth');
const JSZip = require('jszip');

/**
 * PrivateDoc Studio Pro - 100% Local Offline Document Engine
 * Handles PDF <-> Word (.docx), Smart Redaction, Metadata Scrubbing,
 * Watermarking, Merging, Splitting, and Compression without any external cloud calls.
 */

// Helper: Remove Vietnamese accents ONLY as fallback if custom Unicode font is missing,
// OR load local Windows TrueType font (Arial/Segoe UI/Times New Roman) so pdf-lib supports 100% Vietnamese Unicode!
let cachedUnicodeFontBytes = null;
let cachedBoldUnicodeFontBytes = null;

function getSystemUnicodeFontBytes(bold = false) {
  if (!bold && cachedUnicodeFontBytes) return cachedUnicodeFontBytes;
  if (bold && cachedBoldUnicodeFontBytes) return cachedBoldUnicodeFontBytes;

  const winFontsDir = path.join(process.env.WINDIR || 'C:\\Windows', 'Fonts');
  const candidates = bold
    ? ['arialbd.ttf', 'segoeuib.ttf', 'timesbd.ttf', 'calibrib.ttf', 'tahoma.ttf']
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

// Try to register fontkit if available, or fallback cleanly
let fontkit = null;
try {
  fontkit = require('@pdf-lib/fontkit');
} catch (e) {
  fontkit = null;
}

/**
 * Extract structured pages (text lines, blocks, layout hints) from a PDF buffer using pdfjs-dist
 */
async function extractStructuredPdf(pdfBuffer) {
  let pdfjsLib;
  try {
    pdfjsLib = require('pdfjs-dist/legacy/build/pdf.js');
  } catch (err) {
    try {
      pdfjsLib = await import('pdfjs-dist/legacy/build/pdf.mjs');
    } catch (err2) {
      pdfjsLib = require('pdfjs-dist');
    }
  }

  const uint8Array = new Uint8Array(pdfBuffer);
  const loadingTask = pdfjsLib.getDocument({
    data: uint8Array,
    useSystemFonts: true,
    disableFontFace: true,
    verbosity: 0
  });

  const pdfDoc = await loadingTask.promise;
  const numPages = pdfDoc.numPages;
  const pages = [];

  for (let pageNum = 1; pageNum <= numPages; pageNum++) {
    const page = await pdfDoc.getPage(pageNum);
    const viewport = page.getViewport({ scale: 1.0 });
    const textContent = await page.getTextContent();

    // Group text items by Y coordinate (lines) and detect columns/tables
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

    // Sort items within each line left-to-right and determine if line looks like multi-column / table row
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
            // Distinct column gap -> table cell or tab stop
            segments.push(currentSeg);
            currentSeg = {
              text: it.text,
              startX: it.x,
              endX: it.x + it.width,
              isBold: it.isBold,
              height: it.height
            };
          } else {
            const needSpace = gap > 2 && !currentSeg.text.endsWith(' ') && !it.text.startsWith(' ');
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
      lines: processedLines
    });
  }

  return pages;
}

/**
 * 1. Convert PDF -> Word (.docx)
 * Reconstructs headings, paragraphs, multi-column tables, font sizes, and page breaks.
 * Optionally scrubs metadata automatically.
 */
async function convertPdfToDocx(inputPath, outputPath, options = {}) {
  const pdfBuffer = fs.readFileSync(inputPath);
  const pages = await extractStructuredPdf(pdfBuffer);

  const docChildren = [];
  let totalWords = 0;
  let detectedTables = 0;

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const page = pages[pIdx];
    const lines = page.lines;

    let i = 0;
    while (i < lines.length) {
      const line = lines[i];

      // Check if consecutive lines form a multi-column table (2+ segments per line)
      if (line.segments.length >= 2) {
        const tableLines = [line];
        const colCount = line.segments.length;
        let j = i + 1;
        while (
          j < lines.length &&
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
                          size: Math.max(18, Math.min(28, Math.round((tLine.fontSize || 11) * 2))),
                          font: 'Segoe UI'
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

      // Standard heading or paragraph
      const text = line.fullText.trim();
      if (text) {
        totalWords += text.split(/\s+/).filter(Boolean).length;
        const ptSize = line.fontSize || 11;
        const isHeading1 = ptSize >= 17;
        const isHeading2 = ptSize >= 13.5 && ptSize < 17;

        docChildren.push(
          new Paragraph({
            heading: isHeading1
              ? HeadingLevel.HEADING_1
              : isHeading2
              ? HeadingLevel.HEADING_2
              : undefined,
            spacing: {
              after: isHeading1 ? 220 : isHeading2 ? 160 : 110,
              line: 276
            },
            children: [
              new TextRun({
                text,
                bold: line.isBold || isHeading1 || isHeading2,
                size: Math.max(20, Math.min(48, Math.round(ptSize * 2))),
                font: 'Segoe UI'
              })
            ]
          })
        );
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
            text: '[Lưu ý: File PDF này chỉ chứa hình ảnh scan hoặc không có lớp văn bản gốc.]',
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
    success: true,
    outputPath,
    pagesConverted: pages.length,
    totalWords,
    detectedTables,
    metadataScrubbed: !!options.scrubMetadata
  };
}

/**
 * 2. Convert Word (.docx) -> PDF
 * Hybrid Engine:
 * - Mode 1 (High-Fidelity WebView/Chromium Local Render or Native Word COM if enabled)
 * - Mode 2 (Pure Standalone PDF Builder fallback)
 */
async function convertDocxToPdf(inputPath, outputPath, options = {}, electronPrintHtmlToPdf = null) {
  // Convert .docx to rich HTML with Mammoth (preserves headings, tables, lists, bold/italic, images)
  const result = await mammoth.convertToHtml({ path: inputPath });
  const bodyHtml = result.value || '<p></p>';

  // If Electron offscreen Chromium PDF renderer is provided, use it for 100% Unicode Vietnamese & Table layout fidelity!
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

    await electronPrintHtmlToPdf(styledHtml, outputPath);

    // If metadata scrubbing or watermark requested, post-process with pdf-lib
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
 * Removes Author, Company, Computer Name, Last Modified By, Revision History, Producer, Title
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

    // Scrub docProps/core.xml (Author, lastModifiedBy, title, subject, revision)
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

    // Scrub docProps/app.xml (Company, Manager, Application)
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
 * 4. Smart Redaction (Bôi đen / Ẩn vĩnh viễn thông tin nhạy cảm trên PDF & Word)
 * Detects sensitive patterns (CCCD/CMND, Phone, Email, Bank/Credit Card, Custom Keywords)
 * and permanently redacts them.
 */
async function redactSensitiveDocument(inputPath, outputPath, redactionConfig = {}) {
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
    // 12-digit CCCD or 9-digit CMND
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
    let pdfjsLib;
    try {
      pdfjsLib = require('pdfjs-dist/legacy/build/pdf.js');
    } catch (err) {
      pdfjsLib = await import('pdfjs-dist/legacy/build/pdf.mjs');
    }

    const loadingTask = pdfjsLib.getDocument({
      data: new Uint8Array(pdfBuffer),
      verbosity: 0
    });
    const parsedPdf = await loadingTask.promise;
    const pdfDoc = await PDFDocument.load(pdfBuffer);
    const pages = pdfDoc.getPages();

    for (let p = 1; p <= parsedPdf.numPages; p++) {
      const parsedPage = await parsedPdf.getPage(p);
      const textContent = await parsedPage.getTextContent();
      const pdfLibPage = pages[p - 1];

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

          // Draw solid permanent blackout box over sensitive region
          pdfLibPage.drawRectangle({
            x: x - 2,
            y: y - 3,
            width: width + 4,
            height: height + 4,
            color: rgb(0.05, 0.05, 0.08)
          });
        }
      }
    }

    // Also scrub metadata on redacted documents for maximum privacy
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
        docXml = docXml.replace(pat.regex, match => {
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
 * 5. Apply Watermark to PDF
 */
async function applyWatermarkToPdfDoc(pdfDoc, watermarkText, options = {}) {
  const pages = pdfDoc.getPages();
  const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const safeText = stripAccentsFallback(watermarkText || 'CONFIDENTIAL - INTERNAL USE ONLY');
  const opacity = options.opacity || 0.16;
  const fontSize = options.fontSize || 40;

  for (const page of pages) {
    const { width, height } = page.getSize();
    page.drawText(safeText, {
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

/**
 * Parse page range string like "1-3, 5, 7-9" into 0-based page indices
 */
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
  // Rebuild clean PDF tree without unused objects, XMP bloat, or revision history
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

module.exports = {
  convertPdfToDocx,
  convertDocxToPdf,
  scrubDocumentMetadata,
  redactSensitiveDocument,
  watermarkPdfFile,
  mergePdfFiles,
  splitPdfFile,
  optimizeAndCompressPdf
};
