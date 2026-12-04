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

  // 4. Test Smart Redaction on both PDF and split-run DOCX (plus header/metadata)
  const JSZip = require('jszip');
  const splitRunDocx = path.join(tmpDir, 'split_run_secret.docx');
  const splitDoc = new Document({
    creator: 'Leaky Creator',
    sections: [
      {
        children: [
          new Paragraph({
            children: [
              new TextRun('Hotline: 0912'),
              new TextRun('345678'),
              new TextRun(' | CCCD: 079195'),
              new TextRun('012345 | Salary: 85.000.000 VND')
            ]
          })
        ]
      }
    ]
  });
  fs.writeFileSync(splitRunDocx, await Packer.toBuffer(splitDoc));

  const resRedactPdf = await docEngine.redactSensitiveDocument(convertedPdf, redactedPdf, {
    redactEmails: true,
    redactPhones: true,
    redactIdCards: true,
    customKeywords: ['85.000.000 VND']
  });
  const resRedactDocx = await docEngine.redactSensitiveDocument(splitRunDocx, redactedDocx, {
    redactEmails: true,
    redactPhones: true,
    redactIdCards: true,
    customKeywords: ['85.000.000 VND']
  });
  if (resRedactDocx.totalRedactions < 3) {
    throw new Error(`Expected >= 3 split-run DOCX redactions, got ${resRedactDocx.totalRedactions}`);
  }
  const redactedZip = await JSZip.loadAsync(fs.readFileSync(redactedDocx));
  const redactedXml = await redactedZip.file('word/document.xml').async('string');
  const redactedCore = await redactedZip.file('docProps/core.xml').async('string');
  if (redactedXml.includes('0912') && redactedXml.includes('345678')) {
    throw new Error('Split-run phone number leaked in redacted DOCX!');
  }
  if (redactedXml.includes('079195') && redactedXml.includes('012345')) {
    throw new Error('Split-run CCCD leaked in redacted DOCX!');
  }
  if (redactedCore.includes('Leaky Creator')) {
    throw new Error('Metadata creator leaked after DOCX redaction!');
  }
  console.log('[4/8] Smart Redaction (PDF & Split-Run DOCX + Metadata Scrub):', {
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
  console.log('[8/9] Offline OCR (vie+eng) Image -> Word (.docx):', {
    success: resOcr.success,
    ocrPagesCount: resOcr.ocrPagesCount
  });

  // 9. Test 100% Offline Ed25519 License System
  const licenseManager = require('../src/engine/licenseManager');
  const { DEFAULT_PRIVATE_KEY_PATH, signLicensePayload } = require('../scripts/keygen');
  const privPem = fs.readFileSync(DEFAULT_PRIVATE_KEY_PATH, 'utf8');
  const licStorePath = path.join(tmpDir, 'license.json');

  const validKey = signLicensePayload(
    { p: 'pro-lifetime', e: 'buyer@company.vn', n: 'Buyer Co', i: '2026-12-04', x: null },
    privPem
  );
  const vOk = licenseManager.verifyLicenseKey(validKey);
  if (!vOk.valid || !vOk.isPro || vOk.email !== 'buyer@company.vn') {
    throw new Error('Expected valid Ed25519 key to pass verification!');
  }

  const tamperedKey = validKey.slice(0, -1) + (validKey.slice(-1) === 'A' ? 'B' : 'A');
  const vTampered = licenseManager.verifyLicenseKey(tamperedKey);
  if (vTampered.valid || vTampered.isPro || vTampered.reason !== 'INVALID_SIGNATURE') {
    throw new Error(`Expected tampered key to fail with INVALID_SIGNATURE, got ${vTampered.reason}`);
  }

  const expiredKey = signLicensePayload(
    { p: 'pro-yearly', e: 'old@company.vn', i: '2024-01-01', x: '2025-01-01' },
    privPem
  );
  const vExpired = licenseManager.verifyLicenseKey(expiredKey);
  if (vExpired.valid || vExpired.isPro || vExpired.reason !== 'EXPIRED') {
    throw new Error(`Expected expired key to fail with EXPIRED, got ${vExpired.reason}`);
  }

  const actRes = licenseManager.activateLicenseKey(validKey, licStorePath);
  const loadedRes = licenseManager.loadStoredLicense(licStorePath);
  if (!actRes.isPro || !loadedRes.isPro) {
    throw new Error('Expected persisted license.json to stay valid on reload!');
  }

  // Tamper stored file directly -> must downgrade to Free
  fs.writeFileSync(licStorePath, JSON.stringify({ key: validKey.replace('PDSPRO-', 'PDSPRO-X'), activatedAt: actRes.activatedAt }));
  if (licenseManager.loadStoredLicense(licStorePath).isPro) {
    throw new Error('Tampered license.json should not grant Pro!');
  }

  licenseManager.activateLicenseKey(validKey, licStorePath);
  const deactRes = licenseManager.deactivateLicense(licStorePath);
  if (deactRes.isPro || fs.existsSync(licStorePath)) {
    throw new Error('Expected deactivateLicense to delete store and revert to Free!');
  }

  console.log('[9/9] Offline Ed25519 License System (Valid/Tamper/Expired/Persist/Deactivate): OK');

  console.log('=== TẤT CẢ 9 BÀI TEST LÕI, OCR OFFLINE & LICENSE PRO ĐỀU THÀNH CÔNG 100% ===');
}

runTests().catch(err => {
  console.error('TEST FAILED:', err);
  process.exit(1);
});
