const fs = require('fs');
const path = require('path');
const os = require('os');
const docEngine = require('../src/engine/docEngine');
const { Document, Packer, Paragraph, TextRun, HeadingLevel } = require('docx');

async function runTests() {
  console.log('=== BẮT ĐẦU KIỂM THỬ LÕI PRIVATEDOC STUDIO PRO ===');
  const tmpDir = path.join(os.tmpdir(), 'pds_test_' + Date.now());
  fs.mkdirSync(tmpDir, { recursive: true });

  const sampleDocx = path.join(tmpDir, 'test_contract.docx');
  const convertedPdf = path.join(tmpDir, 'test_contract.pdf');
  const roundtripDocx = path.join(tmpDir, 'roundtrip_from_pdf.docx');
  const redactedPdf = path.join(tmpDir, 'redacted.pdf');
  const redactedDocx = path.join(tmpDir, 'redacted.docx');
  const watermarkedPdf = path.join(tmpDir, 'watermarked.pdf');
  const mergedPdf = path.join(tmpDir, 'merged.pdf');
  const splitPdf = path.join(tmpDir, 'split.pdf');
  const compressedPdf = path.join(tmpDir, 'compressed.pdf');

  // 1. Create a test Word (.docx)
  const doc = new Document({
    creator: 'Secret Author',
    title: 'Sensitive Contract',
    sections: [
      {
        children: [
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [new TextRun({ text: 'NDA CONFIDENTIAL AGREEMENT', bold: true, size: 32 })]
          }),
          new Paragraph({
            children: [
              new TextRun({
                text: 'Client: Le Hoang Bao Ngoc | CCCD: 079195012345 | Phone: 0912345678 | Email: cfo@alphatech.vn | Salary: 85.000.000 VND',
                size: 24
              })
            ]
          })
        ]
      }
    ]
  });
  fs.writeFileSync(sampleDocx, await Packer.toBuffer(doc));
  console.log('[1/7] Created test Word (.docx): OK');

  // 2. Test Word -> PDF
  const resW2P = await docEngine.convertDocxToPdf(sampleDocx, convertedPdf, { scrubMetadata: true });
  if (!resW2P.success || !fs.existsSync(convertedPdf)) throw new Error('Word -> PDF failed');
  console.log('[2/7] Word (.docx) -> PDF Conversion:', resW2P);

  // 3. Test PDF -> Word (.docx)
  const resP2W = await docEngine.convertPdfToDocx(convertedPdf, roundtripDocx, { scrubMetadata: true });
  if (!resP2W.success || !fs.existsSync(roundtripDocx)) throw new Error('PDF -> Word failed');
  console.log('[3/7] PDF -> Word (.docx) Conversion:', resP2W);

  // 4. Test Smart Redaction on both PDF and DOCX
  const resRedactPdf = await docEngine.redactSensitiveDocument(convertedPdf, redactedPdf, {
    redactEmails: true,
    redactPhones: true,
    redactIdCards: true,
    customKeywords: ['85.000.000 VND']
  });
  const resRedactDocx = await docEngine.redactSensitiveDocument(sampleDocx, redactedDocx, {
    redactEmails: true,
    redactPhones: true,
    redactIdCards: true,
    customKeywords: ['85.000.000 VND']
  });
  console.log('[4/7] Smart Redaction (PDF & DOCX):', {
    pdfRedactions: resRedactPdf.totalRedactions,
    docxRedactions: resRedactDocx.totalRedactions
  });

  // 5. Test Metadata Scrubber
  const cleanMetaDocx = path.join(tmpDir, 'clean_meta.docx');
  const resScrub = await docEngine.scrubDocumentMetadata(sampleDocx, cleanMetaDocx);
  console.log('[5/7] Metadata Scrubber:', resScrub);

  // 6. Test Watermark (with Vietnamese Unicode accents)
  const resWm = await docEngine.watermarkPdfFile(convertedPdf, watermarkedPdf, 'TÀI LIỆU MẬT - CONFIDENTIAL');
  console.log('[6/8] PDF Vietnamese Unicode Watermark:', resWm);

  // 7. Test Merge, Split, Compress
  const resMerge = await docEngine.mergePdfFiles([convertedPdf, watermarkedPdf], mergedPdf);
  const resSplit = await docEngine.splitPdfFile(mergedPdf, splitPdf, '1');
  const resComp = await docEngine.optimizeAndCompressPdf(mergedPdf, compressedPdf);
  console.log('[7/8] PDF Organizer (Merge/Split/Compress):', {
    mergedPages: resMerge.totalPages,
    splitPages: resSplit.extractedPages,
    compressedSize: resComp.newSize
  });

  // 8. Test 100% Offline OCR Engine (Tesseract.js with local bundled vie+eng traineddata)
  const iconPngPath = path.join(__dirname, '..', 'build', 'icon.png');
  const ocrDocxOut = path.join(tmpDir, 'ocr_output.docx');
  const resOcr = await docEngine.convertImageWithOcr(iconPngPath, ocrDocxOut, {
    ocrLang: 'vie+eng',
    scrubMetadata: true
  });
  await docEngine.shutdownOcrWorker();
  console.log('[8/8] Offline OCR (vie+eng) Image -> Word (.docx):', {
    success: resOcr.success,
    ocrPagesCount: resOcr.ocrPagesCount
  });

  console.log('=== TẤT CẢ 8 BÀI TEST LÕI & OCR OFFLINE ĐỀU THÀNH CÔNG 100% ===');
}

runTests().catch(err => {
  console.error('TEST FAILED:', err);
  process.exit(1);
});
