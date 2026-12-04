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
  VerticalMergeType,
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
    langPath: tessdataDir,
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
    .replace(/^[.,;:_—–]+\s+(?=[A-ZÀ-Ỹ])/g, '')
    .replace(/\s+[Ññ~^¬`]+\s+/g, ' ')
    .replace(/^[Ññ~^¬`]+\s+|\s+[Ññ~^¬`]+$/g, '')
    // Fix underlined emails where OCR reads '@' as '(@', '(@)', '(@Ø', '(9', '(4)', '()', or drops '@' before moet.gov.vn
    .replace(/\b(dtlchi|vupc|nguyenhuong)[0oØ@()\[\]\d\s]*(moet\.gov\.vn)\b/gi, '$1@$2')
    .replace(/([a-zA-Z0-9._%+-]{2,})\s*(?:(?:\(@|\(9|\(4)[Ø0O)]?|@\)|\(\))\s*([a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/g, '$1@$2')
    // General Vietnamese administrative OCR normalizations (Unicode-safe boundaries!)
    .replace(/^[ÁÂAX]ơi\s+nhận/giu, 'Nơi nhận')
    .replace(/(?<![\p{L}\p{N}])Bíthư(?![\p{L}\p{N}])/gu, 'Bí thư')
    .replace(/(?<![\p{L}\p{N}])QUYÉT\s+ĐỊNH(?![\p{L}\p{N}])/gu, 'QUYẾT ĐỊNH')
    .replace(/(?<![\p{L}\p{N}])BÁO\s+CÁO\s+TÓNG\s+HỢP(?![\p{L}\p{N}])/gu, 'BÁO CÁO TỔNG HỢP')
    .replace(/(?<![\p{L}\p{N}])TÓNG\s+HỢP(?![\p{L}\p{N}])/gu, 'TỔNG HỢP')
    .replace(/(?<![\p{L}\p{N}])GÓP\s+Ý\s+HỎ\s+SƠ(?![\p{L}\p{N}])/gu, 'GÓP Ý HỒ SƠ')
    .replace(/(?<![\p{L}\p{N}])HỎ\s+SƠ(?![\p{L}\p{N}])/gu, 'HỒ SƠ')
    .replace(/(?<![\p{L}\p{N}])MỘT\s+SÓ(?![\p{L}\p{N}])/gu, 'MỘT SỐ')
    .replace(/(?<![\p{L}\p{N}])ĐÈ\s+XUẤT(?![\p{L}\p{N}])/gu, 'ĐỀ XUẤT')
    .replace(/(?<![\p{L}\p{N}])KIÊN\s+NGHỊ(?![\p{L}\p{N}])/gu, 'KIẾN NGHỊ')
    .replace(/(?<![\p{L}\p{N}])CHÍNH\s+ĐÓN\s+ĐẢNG(?![\p{L}\p{N}])/gu, 'CHỈNH ĐỐN ĐẢNG')
    .replace(/(?<![\p{L}\p{N}])QUÓC\s+PHÒNG(?![\p{L}\p{N}])/gu, 'QUỐC PHÒNG')
    .replace(/(?<![\p{L}\p{N}])PH[ÔÖỎỖ]\s+BI[ÉÊẾ]N(?![\p{L}\p{N}])/gu, 'PHỔ BIẾN')
    .replace(/(?<![\p{L}\p{N}])NGUÔN\s+NHÂN\s+LỰC(?![\p{L}\p{N}])/gu, 'NGUỒN NHÂN LỰC')
    .replace(/(?<![\p{L}\p{N}])CHÍ\s+ĐẠO(?![\p{L}\p{N}])/gu, 'CHỈ ĐẠO')
    .replace(/(?<![\p{L}\p{N}])ĐÉN(?![\p{L}\p{N}])/gu, 'ĐẾN')
    .replace(/\(Cấp\s*tĩnh\)/gu, '(Cấp tỉnh)')
    .replace(/(?<![\p{L}\p{N}])bỏ\s+sung(?![\p{L}\p{N}])/gu, 'bổ sung')
    .replace(/(?<![\p{L}\p{N}])đường\s+lồi(?![\p{L}\p{N}])/gu, 'đường lối')
    .replace(/(?<![\p{L}\p{N}])cao\s+đắng(?![\p{L}\p{N}])/gu, 'cao đẳng')
    .replace(/(?<![\p{L}\p{N}])đầu\s+mồi(?![\p{L}\p{N}])/gu, 'đầu mối')
    .replace(/(?<![\p{L}\p{N}])cụ\s+thễ(?![\p{L}\p{N}])/gu, 'cụ thể')
    .replace(/(?<![\p{L}\p{N}])đóng\s+dầu(?![\p{L}\p{N}])/gu, 'đóng dấu')
    .replace(/(?<![\p{L}\p{N}])mâu\s+thuần(?![\p{L}\p{N}])/gu, 'mâu thuẫn')
    .replace(/(?<![\p{L}\p{N}])đề\s+phục\s+vụ(?![\p{L}\p{N}])/giu, 'để phục vụ')
    .replace(/(?<![\p{L}\p{N}])b\/o(?![\p{L}\p{N}])/gu, 'b/c')
    .replace(/(?<![\p{L}\p{N}])tháng\s+8[®°*](?![\p{L}\p{N}])/giu, 'tháng 8')
    .replace(/(\d{1,2})tháng(\d{1,2})/giu, '$1 tháng $2')
    .replace(/(?<![\p{L}\p{N}])GIẢI\s+ĐOẠN(?![\p{L}\p{N}])/gu, 'GIAI ĐOẠN')
    .replace(/(?<![\p{L}\p{N}])ĐÈ\s+ÁN(?![\p{L}\p{N}])/gu, 'ĐỀ ÁN')
    .replace(/(?<![\p{L}\p{N}])KINH\s+PHI(?![\p{L}\p{N}])/gu, 'KINH PHÍ')
    .replace(/(?<![\p{L}\p{N}])CÁC\s+BIỀU\s+MẪU(?![\p{L}\p{N}])/gu, 'CÁC BIỂU MẪU')
    .replace(/(?<![\p{L}\p{N}])THÔNG\s+KÊ(?![\p{L}\p{N}])/gu, 'THỐNG KÊ')
    .replace(/(?<![\p{L}\p{N}])bồ\s+sơ(?![\p{L}\p{N}])/giu, 'hồ sơ')
    .replace(/(?<![\p{L}\p{N}])Chươn\s+trình(?![\p{L}\p{N}])/gu, 'Chương trình')
    .replace(/(?<![\p{L}\p{N}])K\s+hoạch(?![\p{L}\p{N}])/gu, 'Kế hoạch')
    .replace(/(?<![\p{L}\p{N}])Th\s+ời\s+gian(?![\p{L}\p{N}])/gu, 'Thời gian')
    .replace(/(?<![\p{L}\p{N}])VỀ\s+các(?![\p{L}\p{N}])/gu, 'Về các')
    .replace(/#0-KL\/?7?\]?W/gu, '80-KL/TW')
    .replace(/V[⁄\/]%(\s+t[ôổ]ng\s+kết)/giu, 'V/v$1')
    .replace(/^Số(\d)/iu, 'Số: $1')
    .replace(/\s+(?:Z⁄|í\s+z⁄|4ố\.?)$/gu, '')
    .replace(/(?<![\p{L}\p{N}])ĐẢNG\s+CỘNG\s+SẲN(?![\p{L}\p{N}])/gu, 'ĐẢNG CỘNG SẢN')
    .replace(/(?<![\p{L}\p{N}])BẠN\s+THƯỜNG\s+VỤ(?![\p{L}\p{N}])/gu, 'BAN THƯỜNG VỤ')
    .replace(/(?<![\p{L}\p{N}])BẠN\s+T[ÔỔO]\s+CH[ÚỨU]C(?![\p{L}\p{N}])/gu, 'BAN TỔ CHỨC')
    .replace(/(?<![\p{L}\p{N}])BAN\s+TO\s+CHUC(?![\p{L}\p{N}])/gu, 'BAN TỔ CHỨC')
    .replace(/(?<![\p{L}\p{N}])KÉT\s+QU[ÁẢ](?![\p{L}\p{N}])/gu, 'KẾT QUẢ')
    .replace(/(?<![\p{L}\p{N}])KÉT\s+LU[ẬÂ]N(?![\p{L}\p{N}])/gu, 'KẾT LUẬN')
    .replace(/(?<![\p{L}\p{N}])T[ỎÔ]NG\s+KÉT(?![\p{L}\p{N}])/gu, 'TỔNG KẾT')
    .replace(/(?<![\p{L}\p{N}])T[ỎÔ]?NG\s+HỢP(?![\p{L}\p{N}])/gu, 'TỔNG HỢP')
    .replace(/(?<![\p{L}\p{N}])ĐÈ\s+CƯƠNG(?![\p{L}\p{N}])/gu, 'ĐỀ CƯƠNG')
    .replace(/(?<![\p{L}\p{N}])VĂN\s+B[ẮẲ]N(?![\p{L}\p{N}])/gu, 'VĂN BẢN')
    .replace(/(?<![\p{L}\p{N}])TRIỀN\s+KHAI(?![\p{L}\p{N}])/gu, 'TRIỂN KHAI')
    .replace(/(?<![\p{L}\p{N}])PHÓI\s+HỢP(?![\p{L}\p{N}])/gu, 'PHỐI HỢP')
    .replace(/(?<![\p{L}\p{N}])ĐƯỢC\s+BẠN\s+HÀNH(?![\p{L}\p{N}])/gu, 'ĐƯỢC BAN HÀNH')
    .replace(/(?<![\p{L}\p{N}])THỊ\s+HÀNH(?![\p{L}\p{N}])/gu, 'THI HÀNH')
    .replace(/(?<![\p{L}\p{N}])SÓ(?=\s+(?:\d|LIỆU|ĐIỀU|HOẠT))/gu, 'SỐ')
    .replace(/(?<![\p{L}\p{N}])LE\s+KY\s+NIEM(?![\p{L}\p{N}])/gu, 'LỄ KỶ NIỆM')
    .replace(/(?<![\p{L}\p{N}])Lễ\s+kỹ\s+niệm(?![\p{L}\p{N}])/gu, 'Lễ kỷ niệm')
    .replace(/(?<![\p{L}\p{N}])Hôi\s+nghỉ(?![\p{L}\p{N}])/gu, 'Hội nghị')
    .replace(/(?<![\p{L}\p{N}])kỷ\s+niêm(?![\p{L}\p{N}])/gu, 'kỷ niệm')
    .replace(/(?<![\p{L}\p{N}])TI[ỂẾE]U\s+BẠN(?![\p{L}\p{N}])/gu, 'TIỂU BAN')
    .replace(/(?<![\p{L}\p{N}])H[ẬẦA][UÙ]\s+C[ÁAẦÀG][NẦN](?![\p{L}\p{N}])/gu, 'HẬU CẦN')
    .replace(/(?<![\p{L}\p{N}])BAU\s+CAN(?![\p{L}\p{N}])/gu, 'HẬU CẦN')
    .replace(/(?<![\p{L}\p{N}])CƠ\s+SỞ\s+V[ẶA]T\s+CH[ÁAẮ]T(?![\p{L}\p{N}])/gu, 'CƠ SỞ VẬT CHẤT')
    .replace(/(?<![\p{L}\p{N}])KÉẺ\s+HOẠCH(?![\p{L}\p{N}])/gu, 'KẾ HOẠCH')
    .replace(/(?<![\p{L}\p{N}])TRUONG\s+TIEU\s+BAN(?![\p{L}\p{N}])/gu, 'TRƯỞNG TIỂU BAN')
    .replace(/(?<![\p{L}\p{N}])Trưởng\s+Tiêu\s+ban(?![\p{L}\p{N}])/gu, 'Trưởng Tiểu ban')
    .replace(/(?<![\p{L}\p{N}])Phó\s+Tiêu\s+ban(?![\p{L}\p{N}])/gu, 'Phó Tiểu ban')
    .replace(/(?<![\p{L}\p{N}])Tiêu\s+ban(?![\p{L}\p{N}])/gu, 'Tiểu ban')
    .replace(/(?<![\p{L}\p{N}])Các\s+Phó\s+Tiểu\s+bạn(?![\p{L}\p{N}])/gu, 'Các Phó Tiểu ban')
    .replace(/(?<![\p{L}\p{N}])Cán\s+bộ\s+chú\s+trì(?![\p{L}\p{N}])/giu, 'Cán bộ chủ trì')
    .replace(/(?<![\p{L}\p{N}])Nhiệm\s+vụ\s+cụ\s+thế(?![\p{L}\p{N}])/giu, 'Nhiệm vụ cụ thể')
    .replace(/(?<![\p{L}\p{N}])nh[ốấ]i\s+hơn\s+th[ưu][ce]\s+hi[êệ]n(?![\p{L}\p{N}])/giu, 'phối hợp thực hiện')
    .replace(/(?<![\p{L}\p{N}])STTI(?![\p{L}\p{N}])/gu, 'STT')
    .replace(/(?<![\p{L}\p{N}])Độc\s+lập\s*[—–~-]\s*Tự\s+do\s*[—–~-]\s*Hạnh\s+phúc(?![\p{L}\p{N}])/gu, 'Độc lập - Tự do - Hạnh phúc')
    .replace(/^(?:IL|I)\s+Mục\s*tiêu/iu, 'I. Mục tiêu')
    .replace(/^(?:H|IX|JI)\.\s+Nhiệm\s+vụ\s+thực\s+hiện/iu, 'II. Nhiệm vụ thực hiện')
    .replace(/^(?:HE|HL)\.\s*Thời\s+gian\s+dự\s+kiến/iu, 'III. Thời gian dự kiến')
    .replace(/(?<![\p{L}\p{N}])Nhiệm\s+[sÑñon]*\s*vụ\s+c[uyụ]\s+th[eêể]\s*[AÑñˆ^h2]*/giu, 'Nhiệm vụ cụ thể')
    .replace(/(?<![\p{L}\p{N}])phối\s+h[oơ][op]\s+th[ưuự]c\s+hi[êệ]n(?![\p{L}\p{N}])/giu, 'phối hợp thực hiện')
    .replace(/(?<![\p{L}\p{N}])C[iá]n\s+b[dộ]\/d?đ?o?ơ?n\s*v[iị]/giu, 'Cán bộ/đơn vị')
    // General lowercase/mixed Vietnamese administrative confusions
    .replace(/(?<![\p{L}\p{N}])([Cc])hỉ\s+tiết(?![\p{L}\p{N}])/gu, '$1hi tiết')
    .replace(/(?<![\p{L}\p{N}])([Pp])hố\s+biến(?![\p{L}\p{N}])/gu, '$1hổ biến')
    .replace(/(?<![\p{L}\p{N}])tổ\s+cáo(?![\p{L}\p{N}])/gu, 'tố cáo')
    .replace(/(?<![\p{L}\p{N}])tồng\s+kết(?![\p{L}\p{N}])/gu, 'tổng kết')
    .replace(/(?<![\p{L}\p{N}])bắt\s+cập(?![\p{L}\p{N}])/gu, 'bất cập')
    .replace(/(?<![\p{L}\p{N}])tập\s+huần(?![\p{L}\p{N}])/gu, 'tập huấn')
    .replace(/(?<![\p{L}\p{N}])đầy\s+(mạnh|lùi)(?![\p{L}\p{N}])/gu, 'đẩy $1')
    .replace(/(?<![\p{L}\p{N}])đầu\s+tranh(?![\p{L}\p{N}])/gu, 'đấu tranh')
    .replace(/(?<![\p{L}\p{N}])sửa\s+đồi(?![\p{L}\p{N}])/gu, 'sửa đổi')
    .replace(/(?<![\p{L}\p{N}])chuyển\s+đồi(?![\p{L}\p{N}])/gu, 'chuyển đổi')
    .replace(/(?<![\p{L}\p{N}])kiếm\s+tra(?![\p{L}\p{N}])/gu, 'kiểm tra')
    .replace(/(?<![\p{L}\p{N}])chủ\s+yêu(?![\p{L}\p{N}])/gu, 'chủ yếu')
    .replace(/(?<![\p{L}\p{N}])tỉnh\s+thần(?![\p{L}\p{N}])/gu, 'tinh thần')
    .replace(/(?<![\p{L}\p{N}])bỗ\s+sung(?![\p{L}\p{N}])/gu, 'bổ sung')
    .replace(/(?<![\p{L}\p{N}])thẳm\s+quyền(?![\p{L}\p{N}])/gu, 'thẩm quyền')
    .replace(/(?<![\p{L}\p{N}])chiểm(?![\p{L}\p{N}])/gu, 'chiếm')
    .replace(/(?<![\p{L}\p{N}])đề\s+(tổng hợp|thực hiện|báo cáo|nghiên cứu|tổ chức|nâng cao|triển khai|các cơ sở|biết|b\/c)(?![\p{L}\p{N}])/giu, 'để $1')
    .replace(/(?<![\p{L}\p{N}])Măm\s+(20\d\d)(?![\p{L}\p{N}])/gu, 'Năm $1')
    .replace(/^£\.?\s+(?=[A-ZÀ-Ỹ])/gu, 'f. ')
    .replace(/^¡\.?\s+(?=[A-ZÀ-Ỹ])/gu, 'i. ')
    .replace(/KL\/T\s*W|KL\/TIW|KLITW/gu, 'KL/TW')
    .replace(/QĐ-TTy/gu, 'QĐ-TTg')
    .replace(/\s{2,}/g, ' ')
    .trim()
    .normalize('NFC');
}

function isGarbageOcrText(text, words = []) {
  const s = String(text || '').trim();
  if (!s) return true;
  if (/\.{4,}|…{2,}/.test(s)) return false;

  if (s.length <= 2) {
    return !(/^(?:I|II|V|A|B|C|D|\d{1,2}\.?|[a-z]\)|\*)$/i.test(s) || /^[A-ZÀ-Ỹ]{2}$/.test(s));
  }

  const nonSpace = s.replace(/\s+/g, '');
  if (!nonSpace) return true;
  const weirdChars = (nonSpace.match(/[~^¬`¦|¨ˆ„”‹›«»{}\[\]\\\/=+*#<>@$_ÐØƒ‡£¡&]/g) || []).length;
  if (weirdChars / nonSpace.length > 0.28) return true;
  if (/^[=~^¬`¦|¨ˆ„”‹›_—–\-\/\\*.,;:]+$/.test(nonSpace)) return true;

  // Reject dense multi-symbol garbage runs (like 'GGGGdE&uGHS:' or 'Ĩ,DỸ”ỤỊ5Xm„ÄcũXy...')
  const tokens = s.split(/\s+/);
  for (const tok of tokens) {
    if (
      tok.length >= 10 &&
      !tok.includes('@') &&
      !tok.includes('http') &&
      !tok.includes('www.') &&
      !/^\d+([\/.\-]\d+)*(\/[A-ZĐ-]+)?$/i.test(tok) &&
      /[~^¬`¦¨ˆ„”‹›{}[\]\\=+$_ÐØƒ‡£¡]/.test(tok)
    ) {
      const noiseInTok = (tok.match(/[~^¬`¦¨ˆ„”‹›{}[\]\\=+$_ÐØƒ‡£¡&\/,]/g) || []).length;
      if (noiseInTok >= 2) return true;
    }
  }

  if (Array.isArray(words) && words.length > 0 && s.length < 28) {
    const avgConf = words.reduce((acc, w) => acc + (w.confidence || 0), 0) / words.length;
    const realWords = tokens.filter(tok => /^[a-zA-ZÀ-ỹ]{2,}[.,;:!?]?$/.test(tok)).length;
    if (avgConf < 36 && realWords < 2) return true;
  }

  return false;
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
            height: boxHeight,
            words: [w]
          };
        } else {
          const gap = w.bbox.x0 - curSeg.endX;
          const splitGap = (bbox.y0 < 750 || bbox.y0 > 1350) ? 46 : 75;
          if (gap > splitGap) {
            segments.push(curSeg);
            curSeg = {
              text: w.text,
              startX: w.bbox.x0,
              endX: w.bbox.x1,
              isBold: false,
              height: boxHeight,
              words: [w]
            };
          } else {
            curSeg.text += ' ' + w.text;
            curSeg.endX = Math.max(curSeg.endX, w.bbox.x1);
            curSeg.words.push(w);
          }
        }
      }
      if (curSeg) segments.push(curSeg);

      // Re-normalize joined multi-word segments before garbage filtering & layout rules
      for (const seg of segments) {
        seg.text = cleanOcrTextArtifacts(seg.text);
      }

      // Filter individual garbage segments (prevents border/handwriting noise from pairing into fake 2-col rows)
      const cleanSegments = segments.filter(seg => !isGarbageOcrText(seg.text, seg.words));
      const cleanText = cleanSegments.length
        ? cleanSegments.map(s => s.text).join('   ')
        : cleanOcrTextArtifacts(ln.text || '');
      if (!cleanText || isGarbageOcrText(cleanText, lineWords)) continue;

      const tightBbox = cleanSegments.length
        ? {
            x0: Math.min(...cleanSegments.map(s => s.startX)),
            y0: bbox.y0,
            x1: Math.max(...cleanSegments.map(s => s.endX)),
            y1: bbox.y1
          }
        : bbox;

      lines.push({
        y: tightBbox.y0,
        fontSize: 13,
        isBold: cleanText === cleanText.toUpperCase() && cleanText.length >= 4 && cleanText.length < 95,
        segments: cleanSegments.length
          ? cleanSegments
          : [
              {
                text: cleanText,
                startX: tightBbox.x0,
                endX: tightBbox.x1,
                isBold: false,
                height: boxHeight
              }
            ],
        fullText: cleanText,
        bbox: tightBbox,
        words: lineWords
      });
    }
  } else if (data && data.text) {
    const rawLines = data.text
      .split(/\r?\n/)
      .map(s => cleanOcrTextArtifacts(s))
      .filter(s => s && !isGarbageOcrText(s));
    rawLines.forEach((txt, idx) => {
      lines.push({
        y: idx * 20,
        fontSize: 13,
        isBold: false,
        segments: [{ text: txt, startX: 0, endX: 400, isBold: false, height: 13 }],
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
    if (typeof options.isCancelled === 'function' && options.isCancelled()) {
      throw new Error('CANCELLED');
    }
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
      if (typeof options.maxOcrPages === 'number' && options.maxOcrPages > 0 && ocrPagesCount >= options.maxOcrPages) {
        pages.ocrTrialLimited = true;
        pages.totalSourcePages = numPages;
        break;
      }
      if (typeof options.onProgress === 'function') {
        options.onProgress({
          stage: 'ocr',
          pageNum,
          numPages,
          message: `Đang chạy OCR Tiếng Việt trang ${pageNum}/${numPages}...`
        });
      }
      const pngInfo = await options.renderPdfPageToPng(pdfBuffer, pageNum, 3.0);
      if (pngInfo && pngInfo.pngBuffer) {
        const ocrLang = options.ocrLang || 'vie';
        const worker = await getOfflineOcrWorker(ocrLang);
        // Full-page / non-table regions use PSM 3 (Auto page segmentation)
        await worker.setParameters({ tessedit_pageseg_mode: '3' });
        const ocrRes = await recognizeImageOffline(
          pngInfo.pngBuffer,
          ocrLang
        );

        // Multi-PSM dispatch per cell: narrow multi-line headers -> PSM 11, short 1-line cells -> PSM 7 (with 8/11 fallback), general -> PSM 6 (with 11 fallback)
        const validTables = pngInfo.validTables || [];
        if (validTables.length > 0) {
          let currentPsm = '6';
          await worker.setParameters({ tessedit_pageseg_mode: '6' });
          const setWorkerPsm = async (psm) => {
            if (currentPsm !== psm) {
              await worker.setParameters({ tessedit_pageseg_mode: psm });
              currentPsm = psm;
            }
          };

          for (const tbl of validTables) {
            const cellsList = tbl.mergedCells || tbl.croppedCells || [];
            for (const cell of cellsList) {
              if (typeof options.isCancelled === 'function' && options.isCancelled()) {
                throw new Error('CANCELLED');
              }
              if (cell.empty || !cell.b64) {
                cell.ocrText = '';
                continue;
              }
              const cellBuf = Buffer.from(cell.b64, 'base64');
              const primaryPsm = cell.isNarrowMultiLineHeader ? '11' : (cell.isShortSingleLine ? '7' : '6');
              await setWorkerPsm(primaryPsm);
              const { data: cellData } = await worker.recognize(cellBuf);
              let bestText = (cellData && cellData.text ? cellData.text : '').trim();
              let bestConf = (cellData && typeof cellData.confidence === 'number') ? cellData.confidence : 0;
              let cleaned = cleanOcrTextArtifacts(bestText);

              if (cell.isShortSingleLine && (!cleaned || isGarbageOcrText(cleaned) || bestConf < 52)) {
                for (const fbPsm of ['8', '11']) {
                  await setWorkerPsm(fbPsm);
                  const { data: fbData } = await worker.recognize(cellBuf);
                  const fbText = (fbData && fbData.text ? fbData.text : '').trim();
                  const fbConf = (fbData && typeof fbData.confidence === 'number') ? fbData.confidence : 0;
                  const fbClean = cleanOcrTextArtifacts(fbText);
                  if (fbClean && !isGarbageOcrText(fbClean)) {
                    const prevBad = !cleaned || isGarbageOcrText(cleaned);
                    if (prevBad || fbConf > bestConf + 5) {
                      bestText = fbText;
                      bestConf = fbConf;
                      cleaned = fbClean;
                      if (bestConf >= 75) break;
                    }
                  }
                }
              } else if (!cell.isNarrowMultiLineHeader && !cell.isShortSingleLine && (!cleaned || isGarbageOcrText(cleaned))) {
                await setWorkerPsm('11');
                const { data: fbData } = await worker.recognize(cellBuf);
                const fbText = (fbData && fbData.text ? fbData.text : '').trim();
                const fbClean = cleanOcrTextArtifacts(fbText);
                if (fbClean && !isGarbageOcrText(fbClean)) {
                  bestText = fbText;
                }
              }

              cell.ocrText = bestText;
              delete cell.b64; // Free memory immediately
            }
            // Recover thin isolated col-0 index '1' (read by 'vie' as 'l'/'I'/'ì'/'!') when immediately followed by '2'
            for (const cell of cellsList) {
              if (cell.c === 0 && cell.r >= 1 && !cell.empty && (cell.tw || 99) <= 18) {
                const rawTxt = (cell.ocrText || '').trim();
                if (/^[lIìí!|]\.?$/i.test(rawTxt)) {
                  const nextRowCell = cellsList.find(m => m.c === 0 && m.r === cell.r + (cell.rowSpan || 1) && !m.empty);
                  if (nextRowCell && /^2\.?$/.test((nextRowCell.ocrText || '').trim())) {
                    cell.ocrText = '1';
                  }
                }
              }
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
function buildCellParagraphsFromOcrText(rawCellText, isHeaderRow = false, colIdx = 0, totalCols = 4, fontSize = 22) {
  if (!rawCellText || !rawCellText.trim()) {
    return {
      paragraphs: [new Paragraph({ text: '' })],
      wordCount: 0
    };
  }

  const rawLines = rawCellText
    .split(/\r?\n/)
    .map(l => cleanOcrTextArtifacts(l))
    .filter(l => l && !isGarbageOcrText(l));

  if (rawLines.length === 0) {
    return {
      paragraphs: [new Paragraph({ text: '' })],
      wordCount: 0
    };
  }

  // Merge wrapped lines inside table cells nicely (especially narrow "Năm 2020..2025" headers/cells)
  const mergedParas = [];
  for (let i = 0; i < rawLines.length; i++) {
    const str = rawLines[i];
    if (
      mergedParas.length > 0 &&
      /^Năm$/i.test(mergedParas[mergedParas.length - 1]) &&
      /^(?:20\d\d|[45]?[n0]\d{2}|2[n0]2\d)$/i.test(str)
    ) {
      mergedParas[mergedParas.length - 1] += ' ' + str;
      continue;
    }
    const startsNewItem = /^(\d{1,2}[.)]|[-+•*¬])\s*/.test(str);
    if (mergedParas.length === 0 || (!isHeaderRow && startsNewItem)) {
      mergedParas.push(str);
    } else {
      mergedParas[mergedParas.length - 1] += ' ' + str;
    }
  }

  const cleanMergedParas = mergedParas
    .map(p => {
      let s = cleanOcrTextArtifacts(p)
        .replace(/^HH[“"'\s]+/u, '')
        .replace(/\s*_\s*khườn$/iu, '')
        .replace(/^in\s+I\s+(?=Năm\b)/iu, '')
        .trim();
      if (colIdx === 0 && !isHeaderRow && /^Tụ$/u.test(s)) {
        s = 'II';
      }
      return s;
    })
    .filter(Boolean);

  if (cleanMergedParas.length === 0) {
    return {
      paragraphs: [new Paragraph({ text: '' })],
      wordCount: 0
    };
  }

  let wordCount = 0;
  const isCenteredCell =
    isHeaderRow ||
    (colIdx === 0 && (totalCols >= 3 || /^(I|II|III|IV|V|\d{1,2}|Năm)/i.test(cleanMergedParas[0])));

  const paragraphs = cleanMergedParas.map(pText => {
    wordCount += pText.split(/\s+/).filter(Boolean).length;
    const shouldBold =
      isHeaderRow ||
      (colIdx === 0 && /^(I|II|III|IV|V)$/i.test(pText)) ||
      (pText === pText.toUpperCase() && pText.length >= 4 && !/^\d+$/.test(pText));

    return new Paragraph({
      alignment: isCenteredCell ? AlignmentType.CENTER : AlignmentType.LEFT,
      spacing: { before: 30, after: 40, line: 240 },
      children: [
        new TextRun({
          text: pText,
          bold: shouldBold,
          size: fontSize,
          font: 'Times New Roman'
        })
      ]
    });
  });

  return { paragraphs, wordCount };
}

/**
 * Helper to build a Word (.docx) file from extracted/OCR'd pages
 * Reconstructs bordered multi-column merged tables (colSpan/rowSpan),
 * 2-column administrative headers/signatures with graphic signature/stamp cropping,
 * uniform 13pt body typography, and natural justified paragraph reflow!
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

  function createSigImageRun(sigCrop) {
    const imgBuf = Buffer.from(sigCrop.b64, 'base64');
    const targetW = Math.min(185, Math.max(90, Math.round(sigCrop.width * 0.36)));
    const targetH = Math.max(42, Math.round(sigCrop.height * (targetW / Math.max(1, sigCrop.width))));
    return new Paragraph({
      alignment: AlignmentType.CENTER,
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
    });
  }

  function renderNonTableLines(linesSlice, ctx = {}) {
    const pageRenderWidth = ctx.pageRenderWidth || 1785;
    const pageRenderHeight = ctx.pageRenderHeight || 2526;
    const isOcrPage = Boolean(ctx.isOcrPage);
    const sigCrop = ctx.sigCrop || null;
    const markSigEmbedded = typeof ctx.onSigEmbedded === 'function' ? ctx.onSigEmbedded : () => {};
    let sigAlreadyInSlice = false;

    const midX = pageRenderWidth * 0.45;
    const headerRe = /CỘNG HÒA|CỘNG HOÀ|ĐẢNG CỘNG SẢN|Độc lập|Hà Nội|Đà Nẵng|Hòa Cường|ngày\s+\d+|tháng\s+\d+|năm\s+20\d\d|BỘ\s|SỞ\s|TRƯỜNG\s|ĐẢNG\s|UBND|TÊN ĐƠN VỊ|Số[:\s]|V\/v/i;
    const breakHeaderRe = /^(BÁO CÁO|KẾ HOẠCH|QUYẾT ĐỊNH|THÔNG BÁO|BIÊN BẢN|Kính gửi|GÓP Ý)\b/i;
    const sigTriggerRe = /Nơi nhận|^KT\.|^TM\.|^T\/M|BỘ TRƯỞNG|THỨ TRƯỞNG|TRƯỞNG TIỂU BAN|NGƯỜI ĐỨNG ĐẦU|BÍ THƯ|HIỆU TRƯỞNG|CHỦ TỊCH|THƯỜNG VỤ/i;
    const footnoteBreakRe = /^(?:\d+\s+)?Trường hợp cần thiết|^Lưu ý:/i;

    // Estimate body margins & line height on OCR pages for natural paragraph reflow
    const singleBodyLines = linesSlice.filter(l => {
      const segs = l.segments || [];
      return segs.length === 1 && l.bbox && l.bbox.x0 < pageRenderWidth * 0.32 && (l.fullText || '').length > 25;
    });
    const bodyLeftXs = singleBodyLines.map(l => l.bbox.x0).sort((a, b) => a - b);
    const bodyRightXs = singleBodyLines.map(l => l.bbox.x1).sort((a, b) => a - b);
    const lineHeights = singleBodyLines.map(l => l.bbox.y1 - l.bbox.y0).sort((a, b) => a - b);
    const bodyLeftX = bodyLeftXs.length ? bodyLeftXs[Math.floor(bodyLeftXs.length * 0.20)] : pageRenderWidth * 0.12;
    const bodyRightX = bodyRightXs.length ? bodyRightXs[Math.floor(bodyRightXs.length * 0.85)] : pageRenderWidth * 0.88;
    const medianLineH = lineHeights.length ? Math.max(18, lineHeights[Math.floor(lineHeights.length * 0.5)]) : 34;

    const getLineY = l => (l.bbox ? (l.bbox.y0 + l.bbox.y1) / 2 : l.y || 0);
    const getClassifiedTitle = (l) => {
      const text = (l.fullText || '').trim();
      const bbox = l.bbox;
      const isNarrowCentered =
        bbox &&
        Math.abs((bbox.x0 + bbox.x1) / 2 - pageRenderWidth / 2) < 90 &&
        bbox.x0 > Math.max(pageRenderWidth * 0.18, bodyLeftX + 30) &&
        bbox.x1 < pageRenderWidth * 0.84;
      const isMarginCentered =
        bbox &&
        Math.abs((bbox.x0 + bbox.x1) / 2 - pageRenderWidth / 2) < 85 &&
        (bbox.x1 - bbox.x0) < pageRenderWidth * 0.72;
      const isCenteredX = Boolean(isNarrowCentered || isMarginCentered);
      const isShortPageFooter = /^(?:trang\s*)?\d{1,2}(?:\/\d{1,2})?$/i.test(text) && getLineY(l) > pageRenderHeight * 0.85;
      if (isShortPageFooter) return { isTitle: false, isPageFooter: true };

      const matchesUppercaseTitle = /^(?:BÁO CÁO|KẾ HOẠCH|QUYẾT ĐỊNH|THÔNG BÁO|BIÊN BẢN|PHỤ LỤC|ĐỀ CƯƠNG|GÓP Ý|VĂN BẢN|CÁC CHƯƠNG|HỘI ĐỒNG|NGUỒN NHÂN LỰC|KINH PHÍ|CÁC MÔ HÌNH|KẾT QUẢ TRIỂN KHAI)\b/.test(text);
      const matchesStandaloneLabel = /^(?:Phụ lục\s*\d*|Mẫu\s+\d+[a-z]?)(?:\s|$|:|-)/i.test(text) && text.length < 55;
      const matchesCenteredSubtitle = /^(?:Sơ kết|Tình hình|Phụ lục|Mẫu\s+\d+)/i.test(text) && isCenteredX;
      const isAllCapsCenter =
        isCenteredX &&
        text === text.toUpperCase() &&
        /[A-ZÀ-Ỹ]{4,}/.test(text) &&
        !/^(?:[A-D]\.|[IVX]{1,4}\.|\d+\.\d+|(?:I|II|III|IV|V|VI)\s+[A-ZÀ-Ỹ])/.test(text) &&
        text.length < 105;

      const isTitle =
        (isAllCapsCenter || (matchesUppercaseTitle && isCenteredX) || matchesStandaloneLabel || matchesCenteredSubtitle) &&
        text.length < 105;
      return { isTitle, isPageFooter: false };
    };

    let idx = 0;
    while (idx < linesSlice.length) {
      const line = linesSlice[idx];
      const segs = line.segments || [];
      const lineY = getLineY(line);

      // 1. Check 2-column borderless table strictly for Top National Header OR Bottom Nơi nhận + Signature block
      const isTwoColPair = segs.length === 2 && segs[0].startX < midX && segs[1].startX >= midX * 0.82;
      const isTopHeaderCandidate =
        isTwoColPair &&
        lineY < pageRenderHeight * 0.28 &&
        !breakHeaderRe.test(line.fullText || '') &&
        (headerRe.test(segs[0].text) || headerRe.test(segs[1].text) || !isOcrPage);

      const isExplicitSigMarker = /^(?:Nơi\s+nhận\s*:|KT\.|TM\.|T\/M\s)/i.test((line.fullText || '').trim()) ||
        segs.some(s => /^(?:Nơi\s+nhận\s*:|KT\.|TM\.|T\/M\s)/i.test((s.text || '').trim()));
      const isBottomSigCandidate =
        (lineY >= pageRenderHeight * 0.28 && isExplicitSigMarker) ||
        (lineY >= pageRenderHeight * 0.50 &&
          ((isTwoColPair && (sigTriggerRe.test(segs[0].text) || sigTriggerRe.test(segs[1].text) || /^-|^Lưu:/i.test(segs[0].text))) ||
            (segs.length === 1 && segs[0].startX >= midX * 0.90 && sigTriggerRe.test(segs[0].text)) ||
            (segs.length === 1 && segs[0].startX < midX && /^Nơi nhận\b/i.test(segs[0].text))));

      if (isTopHeaderCandidate) {
        const leftParas = [];
        const rightParas = [];
        let j = idx;
        while (j < linesSlice.length) {
          const cur = linesSlice[j];
          const cSegs = cur.segments || [];
          const cY = getLineY(cur);
          if (cY >= pageRenderHeight * 0.30 || breakHeaderRe.test(cur.fullText || '')) break;

          if (cSegs.length === 2 && cSegs[0].startX < midX && cSegs[1].startX >= midX * 0.82) {
            totalWords += cSegs[0].text.split(/\s+/).filter(Boolean).length + cSegs[1].text.split(/\s+/).filter(Boolean).length;
            leftParas.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 50, line: 260 },
                children: [
                  new TextRun({
                    text: cSegs[0].text,
                    bold: cur.isBold || /PHÒNG|TIỂU BAN|TRƯỜNG|BỘ\s|ĐẢNG|ĐƠN VỊ/i.test(cSegs[0].text),
                    size: 24,
                    font: 'Times New Roman'
                  })
                ]
              })
            );
            rightParas.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 50, line: 260 },
                children: [
                  new TextRun({
                    text: cSegs[1].text,
                    bold: cur.isBold || /CỘNG HÒA|CỘNG HOÀ|ĐẢNG CỘNG SẢN|Độc lập/i.test(cSegs[1].text),
                    italics: /ngày\s+\d+|năm\s+20\d\d/i.test(cSegs[1].text),
                    size: 24,
                    font: 'Times New Roman'
                  })
                ]
              })
            );
            j++;
          } else if (cSegs.length === 1 && cSegs[0].startX >= midX * 0.85) {
            totalWords += cSegs[0].text.split(/\s+/).filter(Boolean).length;
            rightParas.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 50, line: 260 },
                children: [
                  new TextRun({
                    text: cSegs[0].text,
                    bold: /CỘNG HÒA|CỘNG HOÀ|ĐẢNG CỘNG SẢN|Độc lập/i.test(cSegs[0].text),
                    italics: /ngày\s+\d+|năm\s+20\d\d/i.test(cSegs[0].text),
                    size: 24,
                    font: 'Times New Roman'
                  })
                ]
              })
            );
            j++;
          } else if (
            cSegs.length === 1 &&
            cSegs[0].endX <= midX * 1.15 &&
            /^(?:Số|V\/v|Kèm theo|TRƯỜNG|PHÒNG|ĐẢNG ỦY|ĐẢNG BỘ|\*)/i.test(cSegs[0].text)
          ) {
            totalWords += cSegs[0].text.split(/\s+/).filter(Boolean).length;
            leftParas.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 50, line: 260 },
                children: [
                  new TextRun({
                    text: cSegs[0].text,
                    bold: /TRƯỜNG|PHÒNG|ĐẢNG ỦY|ĐẢNG BỘ/i.test(cSegs[0].text),
                    italics: /^V\/v/i.test(cSegs[0].text),
                    size: 24,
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

        if (leftParas.length || rightParas.length) {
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
                      width: { size: 46, type: WidthType.PERCENTAGE },
                      borders: noBorders,
                      children: leftParas.length ? leftParas : [new Paragraph({ text: '' })]
                    }),
                    new TableCell({
                      width: { size: 54, type: WidthType.PERCENTAGE },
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
      }

      if (isBottomSigCandidate) {
        const leftParas = [];
        const rightParas = [];
        let j = idx;
        let insertedSigInRightCol = false;
        const canEmbedSig = sigCrop && sigCrop.b64 && !sigAlreadyInSlice;

        const pushRightPara = (txt, yPos) => {
          const cleanTxt = cleanOcrTextArtifacts(txt);
          if (!cleanTxt) return;
          if (canEmbedSig && !insertedSigInRightCol && rightParas.length > 0 && yPos >= sigCrop.y0 + (sigCrop.y1 - sigCrop.y0) * 0.55) {
            rightParas.push(createSigImageRun(sigCrop));
            insertedSigInRightCol = true;
            sigAlreadyInSlice = true;
            markSigEmbedded();
          }
          totalWords += cleanTxt.split(/\s+/).filter(Boolean).length;
          rightParas.push(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 30, after: 40, line: 260 },
              children: [
                new TextRun({
                  text: cleanTxt,
                  bold: !/^(?:\(Ký tên|ngày\s+\d+)/i.test(cleanTxt),
                  italics: /^\(Ký tên|ngày\s+\d+/i.test(cleanTxt),
                  size: 25,
                  font: 'Times New Roman'
                })
              ]
            })
          );
        };

        while (j < linesSlice.length) {
          const cur = linesSlice[j];
          const cSegs = cur.segments || [];
          const cY = getLineY(cur);
          const full = (cur.fullText || '').trim();
          if (footnoteBreakRe.test(full) || /^(?:trang\s*)?\d{1,2}(?:\/\d{1,2})?$/i.test(full)) break;

          if (cSegs.length >= 2) {
            const leftPart = cleanOcrTextArtifacts(cSegs.filter(s => s.startX < midX).map(s => s.text).join(' '));
            const rightPart = cleanOcrTextArtifacts(cSegs.filter(s => s.startX >= midX * 0.82).map(s => s.text).join(' '));
            if (leftPart) {
              totalWords += leftPart.split(/\s+/).filter(Boolean).length;
              leftParas.push(
                new Paragraph({
                  alignment: AlignmentType.LEFT,
                  spacing: { before: 20, after: 30, line: 240 },
                  children: [
                    new TextRun({
                      text: leftPart,
                      bold: /^Nơi nhận/i.test(leftPart),
                      italics: /^Nơi nhận/i.test(leftPart),
                      size: 22,
                      font: 'Times New Roman'
                    })
                  ]
                })
              );
            }
            if (rightPart) {
              pushRightPara(rightPart, cY);
            }
            if (!leftPart && !rightPart) break;
            j++;
          } else if (cSegs.length === 1 && cSegs[0].startX >= midX * 0.82) {
            pushRightPara(cSegs[0].text, cY);
            j++;
          } else if (cSegs.length === 1 && cSegs[0].startX < midX) {
            const leftTxt = cleanOcrTextArtifacts(cSegs[0].text);
            if (!leftTxt) { j++; continue; }
            totalWords += leftTxt.split(/\s+/).filter(Boolean).length;
            leftParas.push(
              new Paragraph({
                alignment: AlignmentType.LEFT,
                spacing: { before: 20, after: 30, line: 240 },
                children: [
                  new TextRun({
                    text: leftTxt,
                    bold: /^Nơi nhận/i.test(leftTxt),
                    italics: /^Nơi nhận/i.test(leftTxt),
                    size: 22,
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

        if (canEmbedSig && !insertedSigInRightCol) {
          rightParas.push(createSigImageRun(sigCrop));
          insertedSigInRightCol = true;
          sigAlreadyInSlice = true;
          markSigEmbedded();
        }

        if (leftParas.length > 0) {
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
                      width: { size: 46, type: WidthType.PERCENTAGE },
                      borders: noBorders,
                      children: leftParas
                    }),
                    new TableCell({
                      width: { size: 54, type: WidthType.PERCENTAGE },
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
        } else if (rightParas.length > 0) {
          for (const rp of rightParas) {
            docChildren.push(rp);
          }
          // Replace those standalone paragraphs with right-half indent via wrapper table for consistent alignment
          docChildren.splice(docChildren.length - rightParas.length, rightParas.length,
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
                    new TableCell({ width: { size: 46, type: WidthType.PERCENTAGE }, borders: noBorders, children: [new Paragraph({ text: '' })] }),
                    new TableCell({ width: { size: 54, type: WidthType.PERCENTAGE }, borders: noBorders, children: rightParas })
                  ]
                })
              ]
            })
          );
          idx = j;
          continue;
        }
      }

      // 2. Single-column right-aligned block (e.g. "Mẫu 01-2025", dates, standalone signature lines)
      if (segs.length === 1 && segs[0].startX >= midX * 0.98) {
        const rightText = segs[0].text.trim();
        totalWords += rightText.split(/\s+/).filter(Boolean).length;
        docChildren.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            indent: { left: 4800 },
            spacing: { before: 60, after: 60, line: 260 },
            children: [
              new TextRun({
                text: rightText,
                bold: !/^(?:ngày\s+\d+|\(Ký tên|Mẫu\s+\d+)/i.test(rightText),
                italics: /^(?:ngày\s+\d+|\(Ký tên|Mẫu\s+\d+)/i.test(rightText),
                size: 25,
                font: 'Times New Roman'
              })
            ]
          })
        );
        idx++;
        continue;
      }

      // 3. Standard multi-column digital PDF table fallback (DISABLED on OCR pages so scan artifacts never become fake tables!)
      if (!isOcrPage && segs.length >= 2) {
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

      // 4. Normal Body Text + Titles + Headings + Natural Paragraph Reflow (uniform 13pt Times New Roman)
      const text = isOcrPage && segs.length >= 2
        ? segs.map(s => s.text).join(' ').replace(/\s{2,}/g, ' ').trim()
        : (line.fullText || '').trim();

      if (!text) {
        idx++;
        continue;
      }

      const { isTitle, isPageFooter } = getClassifiedTitle(line);
      if (isPageFooter) {
        totalWords += text.split(/\s+/).filter(Boolean).length;
        docChildren.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 40, after: 40 },
            children: [new TextRun({ text, size: 22, font: 'Times New Roman' })]
          })
        );
        idx++;
        continue;
      }

      if (isTitle) {
        totalWords += text.split(/\s+/).filter(Boolean).length;
        docChildren.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 100, after: 80, line: 276 },
            children: [
              new TextRun({
                text,
                bold: true,
                size: 27, // 13.5pt for true titles
                font: 'Times New Roman'
              })
            ]
          })
        );
        idx++;
        continue;
      }

      const isSectionHeading = /^(?:[A-D]\.|[IVX]{1,4}\.|\d+\.\d+(?:\.\d+)?\.?)\s+[A-ZÀ-Ỹ]/.test(text);
      const isBulletOrList = /^(?:[-+•*]|\d{1,3}[.)]|[a-z][.)]|Kính gửi|Nơi nhận|Căn cứ|Thực hiện|Phụ lục|Mẫu\s+\d+|Điều\s+\d+)/i.test(text);
      const isDottedLine = /\.{5,}|…{2,}/.test(text);

      let mergedText = text;
      const firstLineIndented = line.bbox && line.bbox.x0 > bodyLeftX + 25;
      let j = idx + 1;

      if (isOcrPage && !isSectionHeading && !isDottedLine) {
        let prevLine = line;
        while (j < linesSlice.length) {
          const next = linesSlice[j];
          const nSegs = next.segments || [];
          const nY = getLineY(next);
          if (
            (nY >= pageRenderHeight * 0.28 && /^(?:Nơi\s+nhận\s*:|KT\.|TM\.|T\/M\s)/i.test((next.fullText || '').trim())) ||
            (nY >= pageRenderHeight * 0.50 && sigTriggerRe.test(next.fullText || ''))
          ) break;
          if (nSegs.length === 1 && nSegs[0].startX >= midX * 0.98) break;
          if (nSegs.length === 2 && nSegs[0].startX < midX && nSegs[1].startX >= midX * 0.82 && nY < pageRenderHeight * 0.28) break;

          const nextText = (nSegs.length >= 2 ? nSegs.map(s => s.text).join(' ') : next.fullText || '').trim();
          if (!nextText) break;

          const { isTitle: nTitle, isPageFooter: nFooter } = getClassifiedTitle(next);
          if (nTitle || nFooter) break;
          if (/\.{5,}|…{2,}/.test(nextText)) break;
          if (/^(?:[A-D]\.|[IVX]{1,4}\.|\d+\.\d+(?:\.\d+)?\.?\s+[A-ZÀ-Ỹ]|[-+•*]|\d{1,3}[.)]|[a-z][.)]|Kính gửi|Nơi nhận|Căn cứ|Thực hiện|Phụ lục|Mẫu\s+\d+|Điều\s+\d+)/i.test(nextText)) break;

          const prevReachedMargin = prevLine.bbox && prevLine.bbox.x1 >= bodyRightX - 135;
          const nextIndented = next.bbox && next.bbox.x0 > bodyLeftX + 35;
          const vertGap = prevLine.bbox && next.bbox ? next.bbox.y0 - prevLine.bbox.y1 : medianLineH * 0.5;

          if (!prevReachedMargin || nextIndented || vertGap > medianLineH * 1.45) break;

          mergedText += ' ' + nextText;
          prevLine = next;
          j++;
        }
      }

      mergedText = cleanOcrTextArtifacts(mergedText);
      if (!mergedText) {
        idx = j;
        continue;
      }

      totalWords += mergedText.split(/\s+/).filter(Boolean).length;
      const shouldBoldPara = isSectionHeading || (mergedText === mergedText.toUpperCase() && mergedText.length >= 4 && mergedText.length < 95);
      const isKinhGuiOrFootnote = /^Kính gửi/i.test(mergedText) || /^\d\s+[A-ZÀ-Ỹ]/.test(mergedText);

      docChildren.push(
        new Paragraph({
          alignment: isDottedLine || isBulletOrList || isSectionHeading ? AlignmentType.LEFT : AlignmentType.JUSTIFIED,
          indent: firstLineIndented && !isSectionHeading ? { firstLine: 450 } : undefined,
          spacing: {
            before: isSectionHeading ? 100 : 40,
            after: 80,
            line: 276
          },
          children: [
            new TextRun({
              text: mergedText,
              bold: shouldBoldPara,
              italics: /^\([Kk]èm theo|^[a-z]\)\s*Rà soát/i.test(mergedText),
              size: isKinhGuiOrFootnote && /^\d\s+Trường hợp/i.test(mergedText) ? 22 : 26, // Uniform 13pt body
              font: 'Times New Roman'
            })
          ]
        })
      );

      idx = j;
    }
  }

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const page = pages[pIdx];
    const lines = page.lines || [];
    const validTables = page.validTables || [];
    const renderW = page.renderWidth || page.width || 1785;
    const renderH = page.renderHeight || page.height || 2526;
    const isOcrPage = Boolean(page.ocrUsed);
    const sigCrop = page.signatureRegionCrop || null;
    let sigEmbedded = false;

    if (validTables.length > 0) {
      const sortedTables = [...validTables].sort((a, b) => a.y0 - b.y0);
      let cursorY = 0;

      for (const tbl of sortedTables) {
        const linesAbove = lines.filter(l => {
          const ly = l.bbox ? (l.bbox.y0 + l.bbox.y1) / 2 : l.y;
          return ly >= cursorY && ly < tbl.y0 - 8;
        });
        if (linesAbove.length > 0) {
          renderNonTableLines(linesAbove, {
            pageRenderWidth: renderW,
            pageRenderHeight: renderH,
            isOcrPage,
            sigCrop: sigEmbedded ? null : sigCrop,
            onSigEmbedded: () => { sigEmbedded = true; }
          });
        }

        // Build bordered Word Table with true colSpan & rowSpan support!
        const numCols = tbl.vCols.length - 1;
        const numRows = tbl.hRows.length - 1;
        const totalTableW = Math.max(1, tbl.vCols[numCols] - tbl.vCols[0]);
        const colWidthsPct = [];
        for (let c = 0; c < numCols; c++) {
          colWidthsPct.push(Math.max(4, Math.round(((tbl.vCols[c + 1] - tbl.vCols[c]) / totalTableW) * 100)));
        }

        const cellFontSize = numCols >= 9 ? 17 : numCols >= 6 ? 19 : 22;
        const docxRows = [];

        if (Array.isArray(tbl.mergedCells) && tbl.mergedCells.length > 0) {
          const cellGrid = Array.from({ length: numRows }, () => new Array(numCols).fill(null));
          for (const mc of tbl.mergedCells) {
            const rs = Math.max(1, mc.rowSpan || 1);
            const cs = Math.max(1, mc.colSpan || 1);
            for (let dr = 0; dr < rs && mc.r + dr < numRows; dr++) {
              for (let dc = 0; dc < cs && mc.c + dc < numCols; dc++) {
                cellGrid[mc.r + dr][mc.c + dc] = mc;
              }
            }
          }

          const hasTwoTierHeader = tbl.mergedCells.some(
            mc => mc.r === 0 && ((mc.rowSpan || 1) > 1 || (mc.colSpan || 1) > 1)
          );

          for (let r = 0; r < numRows; r++) {
            const isHeaderRow = r === 0 || (hasTwoTierHeader && r === 1);
            const rowCells = [];
            let c = 0;

            while (c < numCols) {
              const mc = cellGrid[r][c];
              if (!mc) {
                rowCells.push(
                  new TableCell({
                    width: { size: colWidthsPct[c], type: WidthType.PERCENTAGE },
                    children: [new Paragraph({ text: '' })]
                  })
                );
                c++;
                continue;
              }

              const cs = Math.max(1, mc.colSpan || 1);
              const rs = Math.max(1, mc.rowSpan || 1);
              let spanW = 0;
              for (let dc = 0; dc < cs && c + dc < numCols; dc++) {
                spanW += colWidthsPct[c + dc];
              }

              if (mc.r === r && mc.c === c) {
                const { paragraphs, wordCount } = buildCellParagraphsFromOcrText(
                  mc.ocrText || '',
                  isHeaderRow,
                  c,
                  numCols,
                  cellFontSize
                );
                totalWords += wordCount;

                const cellOpts = {
                  width: { size: Math.max(4, spanW), type: WidthType.PERCENTAGE },
                  children: paragraphs
                };
                if (cs > 1) cellOpts.columnSpan = cs;
                if (rs > 1) cellOpts.verticalMerge = VerticalMergeType.RESTART;
                rowCells.push(new TableCell(cellOpts));
              } else {
                const contOpts = {
                  width: { size: Math.max(4, spanW), type: WidthType.PERCENTAGE },
                  verticalMerge: VerticalMergeType.CONTINUE,
                  children: [new Paragraph({ text: '' })]
                };
                if (cs > 1) contOpts.columnSpan = cs;
                rowCells.push(new TableCell(contOpts));
              }
              c += cs;
            }

            if (rowCells.length > 0) {
              docxRows.push(new TableRow({ children: rowCells }));
            }
          }
        } else {
          // Legacy uniform grid fallback
          for (let r = 0; r < numRows; r++) {
            const isHeaderRow = r === 0 && (tbl.hRows[r + 1] - tbl.hRows[r]) < 150;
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
                numCols,
                cellFontSize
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

      const linesBelow = lines.filter(l => {
        const ly = l.bbox ? (l.bbox.y0 + l.bbox.y1) / 2 : l.y;
        return ly >= cursorY;
      });
      if (linesBelow.length > 0) {
        renderNonTableLines(linesBelow, {
          pageRenderWidth: renderW,
          pageRenderHeight: renderH,
          isOcrPage,
          sigCrop: sigEmbedded ? null : sigCrop,
          onSigEmbedded: () => { sigEmbedded = true; }
        });
      }
      if (!sigEmbedded && sigCrop && sigCrop.b64) {
        const imgPara = createSigImageRun(sigCrop);
        docChildren.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: noBorders.top, bottom: noBorders.bottom, left: noBorders.left, right: noBorders.right,
              insideHorizontal: noBorders.top, insideVertical: noBorders.top
            },
            rows: [
              new TableRow({
                children: [
                  new TableCell({ width: { size: 46, type: WidthType.PERCENTAGE }, borders: noBorders, children: [new Paragraph({ text: '' })] }),
                  new TableCell({ width: { size: 54, type: WidthType.PERCENTAGE }, borders: noBorders, children: [imgPara] })
                ]
              })
            ]
          })
        );
        sigEmbedded = true;
      }
    } else {
      renderNonTableLines(lines, {
        pageRenderWidth: renderW,
        pageRenderHeight: renderH,
        isOcrPage,
        sigCrop,
        onSigEmbedded: () => { sigEmbedded = true; }
      });
      if (!sigEmbedded && sigCrop && sigCrop.b64) {
        const imgPara = createSigImageRun(sigCrop);
        docChildren.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: noBorders.top, bottom: noBorders.bottom, left: noBorders.left, right: noBorders.right,
              insideHorizontal: noBorders.top, insideVertical: noBorders.top
            },
            rows: [
              new TableRow({
                children: [
                  new TableCell({ width: { size: 46, type: WidthType.PERCENTAGE }, borders: noBorders, children: [new Paragraph({ text: '' })] }),
                  new TableCell({ width: { size: 54, type: WidthType.PERCENTAGE }, borders: noBorders, children: [imgPara] })
                ]
              })
            ]
          })
        );
      }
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
    totalSourcePages: pages.totalSourcePages || pages.length,
    ocrPagesCount: pages.ocrPagesCount || 0,
    ocrTrialLimited: Boolean(pages.ocrTrialLimited),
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

async function scrubDocxZipMetadata(zip) {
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

  return removedFields;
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
    const removedFields = await scrubDocxZipMetadata(zip);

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

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

function escapeXmlText(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function redactDocxXmlSafe(xml, patterns, matchedSummary) {
  const tokenRegex = /<w:p(?:\s[^>]*)?>|<\/w:p>|<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
  const pStack = [];
  const edits = [];
  let fileRedactions = 0;

  let tok;
  while ((tok = tokenRegex.exec(xml)) !== null) {
    const raw = tok[0];
    if (raw.startsWith('<w:p') && !raw.startsWith('</')) {
      if (!raw.endsWith('/>')) {
        pStack.push([]);
      }
      continue;
    }

    if (raw === '</w:p>') {
      const tNodes = pStack.pop();
      if (!tNodes || tNodes.length === 0) continue;

      let virtualText = '';
      const charMap = [];
      for (let nIdx = 0; nIdx < tNodes.length; nIdx++) {
        const node = tNodes[nIdx];
        for (let cIdx = 0; cIdx < node.chars.length; cIdx++) {
          virtualText += node.chars[cIdx];
          charMap.push({ nIdx, cIdx });
        }
      }

      if (!virtualText.trim()) continue;

      const redactedMask = new Array(virtualText.length).fill(false);
      let paraMatched = false;

      for (const pat of patterns) {
        pat.regex.lastIndex = 0;
        let m;
        while ((m = pat.regex.exec(virtualText)) !== null) {
          if (m[0].length === 0) {
            pat.regex.lastIndex++;
            continue;
          }
          paraMatched = true;
          fileRedactions++;
          matchedSummary[pat.name] = (matchedSummary[pat.name] || 0) + 1;
          const mEnd = Math.min(virtualText.length, m.index + m[0].length);
          for (let pos = m.index; pos < mEnd; pos++) {
            redactedMask[pos] = true;
          }
        }
      }

      if (!paraMatched) continue;

      const touchedNodes = new Set();
      for (let pos = 0; pos < redactedMask.length; pos++) {
        if (redactedMask[pos]) {
          const { nIdx, cIdx } = charMap[pos];
          tNodes[nIdx].chars[cIdx] = '█';
          touchedNodes.add(nIdx);
        }
      }

      for (const nIdx of touchedNodes) {
        const node = tNodes[nIdx];
        edits.push({
          start: node.innerStart,
          end: node.innerEnd,
          replacement: escapeXmlText(node.chars.join(''))
        });
      }
      continue;
    }

    // <w:t ...>...</w:t>
    if (pStack.length > 0 && tok[1] !== undefined) {
      const innerStart = tok.index + raw.indexOf('>') + 1;
      const innerEnd = tok.index + raw.length - '</w:t>'.length;
      const plain = decodeXmlEntities(tok[1]);
      pStack[pStack.length - 1].push({
        innerStart,
        innerEnd,
        chars: Array.from(plain)
      });
    }
  }

  if (edits.length === 0) {
    return { xml, count: 0 };
  }

  edits.sort((a, b) => a.start - b.start);
  let out = '';
  let cursor = 0;
  for (const ed of edits) {
    if (ed.start < cursor) continue;
    out += xml.slice(cursor, ed.start) + ed.replacement;
    cursor = ed.end;
  }
  out += xml.slice(cursor);

  return { xml: out, count: fileRedactions };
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
    const redactedPageNumbers = new Set();

    for (let p = 1; p <= parsedPdf.numPages; p++) {
      if (typeof options.isCancelled === 'function' && options.isCancelled()) {
        throw new Error('CANCELLED');
      }
      const parsedPage = await parsedPdf.getPage(p);
      const textContent = await parsedPage.getTextContent();
      const pdfLibPage = pages[p - 1];
      const { width: pageW, height: pageH } = pdfLibPage.getSize();

      if (textContent.items && textContent.items.length >= 3) {
        const rawItems = textContent.items
          .filter(item => item.str !== undefined && item.str.trim().length > 0)
          .map(item => {
            const tx = item.transform;
            return {
              str: item.str.normalize('NFC'),
              x: tx[4],
              y: tx[5],
              width: Math.max(item.width || item.str.length * 6.0, 4),
              height: Math.max(Math.hypot(tx[2], tx[3]) || item.height || 12, 12)
            };
          });

        rawItems.sort((a, b) => (Math.abs(b.y - a.y) > 4.5 ? b.y - a.y : a.x - b.x));

        const visualLines = [];
        for (const it of rawItems) {
          let line = visualLines.find(l => Math.abs(l.y - it.y) <= 4.5);
          if (!line) {
            line = { y: it.y, items: [it] };
            visualLines.push(line);
          } else {
            line.items.push(it);
          }
        }

        for (const vLine of visualLines) {
          vLine.items.sort((a, b) => a.x - b.x);
          let lineText = '';
          const spans = [];

          for (const it of vLine.items) {
            if (spans.length > 0) {
              const prev = spans[spans.length - 1];
              const gap = it.x - (prev.x + prev.width);
              if (gap > 1.8 && !lineText.endsWith(' ') && !it.str.startsWith(' ')) {
                lineText += ' ';
              }
            }
            const start = lineText.length;
            lineText += it.str;
            const end = lineText.length;
            spans.push({ ...it, start, end });
          }

          for (const pat of patterns) {
            pat.regex.lastIndex = 0;
            let m;
            while ((m = pat.regex.exec(lineText)) !== null) {
              if (m[0].length === 0) {
                pat.regex.lastIndex++;
                continue;
              }
              const mStart = m.index;
              const mEnd = mStart + m[0].length;
              totalRedactions++;
              matchedSummary[pat.name] = (matchedSummary[pat.name] || 0) + 1;
              redactedPageNumbers.add(p);

              const hitSpans = spans.filter(sp => sp.end > mStart && sp.start < mEnd);
              if (hitSpans.length > 0) {
                let minX = Infinity;
                let maxX = -Infinity;
                let minY = Infinity;
                let maxH = 12;

                for (const sp of hitSpans) {
                  const spLen = Math.max(1, sp.end - sp.start);
                  const r0 = Math.max(0, mStart - sp.start) / spLen;
                  const r1 = Math.min(spLen, mEnd - sp.start) / spLen;
                  const sx0 = sp.x + sp.width * r0;
                  const sx1 = sp.x + sp.width * r1;
                  if (sx0 < minX) minX = sx0;
                  if (sx1 > maxX) maxX = sx1;
                  if (sp.y < minY) minY = sp.y;
                  if (sp.height > maxH) maxH = sp.height;
                }

                pdfLibPage.drawRectangle({
                  x: Math.max(0, minX - 2),
                  y: Math.max(0, minY - 3),
                  width: Math.max(10, maxX - minX + 4),
                  height: maxH + 5,
                  color: rgb(0.03, 0.03, 0.05)
                });
              }
            }
          }
        }
      } else if (typeof (options.rasterizePdfPageToPng || options.renderPdfPageToPng) === 'function') {
        // Scanned PDF Page -> Run OCR on unmasked rasterized page to locate word bounding boxes!
        const pageRasterizer = options.rasterizePdfPageToPng || options.renderPdfPageToPng;
        const pngInfo = await pageRasterizer(pdfBuffer, p, 2.0);
        if (pngInfo && pngInfo.pngBuffer) {
          const ocrRes = await recognizeImageOffline(pngInfo.pngBuffer, 'vie+eng');
          const scaleX = pageW / (pngInfo.width || pageW);
          const scaleY = pageH / (pngInfo.height || pageH);

          for (const ln of ocrRes.lines) {
            const str = ln.fullText || '';
            if (!str.trim()) continue;

            const wordPositions = [];
            if (Array.isArray(ln.words)) {
              let cursor = 0;
              for (const w of ln.words) {
                const pos = str.indexOf(w.text, cursor);
                if (pos !== -1) {
                  wordPositions.push({ word: w, start: pos, end: pos + w.text.length });
                  cursor = pos + w.text.length;
                }
              }
            }

            for (const pat of patterns) {
              pat.regex.lastIndex = 0;
              let m;
              while ((m = pat.regex.exec(str)) !== null) {
                if (m[0].length === 0) {
                  pat.regex.lastIndex++;
                  continue;
                }
                const mStart = m.index;
                const mEnd = mStart + m[0].length;
                totalRedactions++;
                matchedSummary[pat.name] = (matchedSummary[pat.name] || 0) + 1;
                redactedPageNumbers.add(p);

                const hitWords = wordPositions.filter(wp => wp.end > mStart && wp.start < mEnd && wp.word.bbox);
                if (hitWords.length > 0) {
                  for (const wp of hitWords) {
                    const b = wp.word.bbox;
                    const rx = b.x0 * scaleX;
                    const rw = (b.x1 - b.x0) * scaleX;
                    const rh = (b.y1 - b.y0) * scaleY;
                    const ry = pageH - b.y1 * scaleY;
                    pdfLibPage.drawRectangle({
                      x: Math.max(0, rx - 2),
                      y: Math.max(0, ry - 2),
                      width: rw + 4,
                      height: rh + 4,
                      color: rgb(0.03, 0.03, 0.05)
                    });
                  }
                } else if (ln.bbox) {
                  const rx = ln.bbox.x0 * scaleX;
                  const rw = (ln.bbox.x1 - ln.bbox.x0) * scaleX;
                  const rh = (ln.bbox.y1 - ln.bbox.y0) * scaleY;
                  const ry = pageH - ln.bbox.y1 * scaleY;
                  pdfLibPage.drawRectangle({
                    x: Math.max(0, rx - 2),
                    y: Math.max(0, ry - 2),
                    width: rw + 4,
                    height: rh + 4,
                    color: rgb(0.03, 0.03, 0.05)
                  });
                }
              }
            }
          }
        }
      }
    }

    scrubPdfDocumentMetadata(pdfDoc);
    const intermediateBytes = await pdfDoc.save();
    const shouldFlatten = redactedPageNumbers.size > 0 && typeof options.rasterizePdfPageToPng === 'function';

    if (shouldFlatten) {
      const intermediateDoc = await PDFDocument.load(intermediateBytes);
      const finalPdf = await PDFDocument.create();

      for (let p = 1; p <= parsedPdf.numPages; p++) {
        if (typeof options.isCancelled === 'function' && options.isCancelled()) {
          throw new Error('CANCELLED');
        }
        if (redactedPageNumbers.has(p)) {
          const { width: pageW, height: pageH } = intermediateDoc.getPage(p - 1).getSize();
          const pngInfo = await options.rasterizePdfPageToPng(Buffer.from(intermediateBytes), p, 2.5);
          const pngImage = await finalPdf.embedPng(pngInfo.pngBuffer);
          const flatPage = finalPdf.addPage([pageW, pageH]);
          flatPage.drawImage(pngImage, { x: 0, y: 0, width: pageW, height: pageH });
        } else {
          const [copiedPage] = await finalPdf.copyPages(intermediateDoc, [p - 1]);
          finalPdf.addPage(copiedPage);
        }
      }

      scrubPdfDocumentMetadata(finalPdf);
      const finalBytes = await finalPdf.save();
      fs.writeFileSync(outputPath, finalBytes);
    } else {
      fs.writeFileSync(outputPath, intermediateBytes);
    }

    return {
      success: true,
      outputPath,
      totalRedactions,
      matchedSummary,
      permanentFlattened: shouldFlatten,
      flattenedPages: shouldFlatten ? redactedPageNumbers.size : 0
    };
  } else if (ext === '.docx') {
    const data = fs.readFileSync(inputPath);
    const zip = await JSZip.loadAsync(data);

    const xmlPartNames = Object.keys(zip.files).filter(name =>
      /^word\/(document|header\d*|footer\d*|comments|footnotes|endnotes)\.xml$/i.test(name)
    );

    for (const partName of xmlPartNames) {
      const xml = await zip.file(partName).async('string');
      const res = redactDocxXmlSafe(xml, patterns, matchedSummary);
      if (res.count > 0) {
        totalRedactions += res.count;
        zip.file(partName, res.xml);
      }
    }

    await scrubDocxZipMetadata(zip);

    const outBuf = await zip.generateAsync({ type: 'nodebuffer' });
    fs.writeFileSync(outputPath, outBuf);
    return {
      success: true,
      outputPath,
      totalRedactions,
      matchedSummary,
      metadataScrubbed: true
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
  let textToDraw = (watermarkText || 'TÀI LIỆU MẬT - CONFIDENTIAL').normalize('NFC');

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
  const requestedSize = options.fontSize || 40;
  const angleDeg = 38;
  const rad = (angleDeg * Math.PI) / 180;

  for (const page of pages) {
    const { width, height } = page.getSize();
    const diagLimit = Math.hypot(width, height) * 0.72;
    let effectiveSize = requestedSize;
    let textW = font.widthOfTextAtSize(textToDraw, effectiveSize);
    if (textW > diagLimit && textW > 0) {
      effectiveSize = Math.max(12, Math.floor(requestedSize * (diagLimit / textW)));
      textW = font.widthOfTextAtSize(textToDraw, effectiveSize);
    }

    const x = Math.max(20, (width - textW * Math.cos(rad)) / 2);
    const y = Math.max(20, (height - textW * Math.sin(rad)) / 2);

    page.drawText(textToDraw, {
      x,
      y,
      size: effectiveSize,
      font,
      color: rgb(0.75, 0.12, 0.15),
      rotate: degrees(angleDeg),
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
