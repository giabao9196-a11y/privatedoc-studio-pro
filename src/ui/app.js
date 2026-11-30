// PrivateDoc Studio Pro - Frontend Controller (Bilingual VI / EN)
let fileQueue = [];
let customOutputDir = null;
let currentLang = 'vi';

const i18nDict = {
  vi: {
    brandSub: 'Bộ Công Cụ Tài Liệu 100% Offline',
    airgapTitle: 'TƯỜNG LỬA AIR-GAP: ĐANG BẬT',
    airgapDesc: '0 byte gửi ra Internet • 100% Local CPU',
    navConvertTitle: 'Chuyển Đổi PDF ⇄ Word',
    navConvertSub: 'Batch PDF sang Word & ngược lại',
    navPrivacyTitle: 'Lá Chắn Bảo Mật',
    navPrivacySub: 'Che CCCD, SĐT, Lương & Xóa Metadata',
    navWatermarkTitle: 'Đóng Dấu Tài Liệu Mật',
    navWatermarkSub: 'Chèn Watermark bảo vệ bản quyền',
    navOrgTitle: 'Gộp • Tách • Nén PDF',
    navOrgSub: 'Bộ công cụ xử lý trang PDF',
    navAuditTitle: 'Chứng Nhận Air-Gap',
    navAuditSub: 'Kiểm tra tường lửa & Microsoft Store',
    btnSample: 'Tạo File Hợp Đồng Mẫu Để Test',
    outputFolderLabel: '📁 Thư mục lưu file:',
    btnChangeDir: 'Đổi thư mục...',
    btnClearList: 'Xóa danh sách',
    dropTitle: 'Kéo thả file PDF hoặc Word (.docx) vào đây',
    dropDesc: 'Xử lý hàng loạt 100% trên máy tính của bạn — Không giới hạn dung lượng, không tải lên mạng',
    btnBrowseFiles: 'Chọn File PDF / Word...',
    queueTitle: 'Danh sách tài liệu chờ xử lý',
    convertHeader: '🔄 Chuyển Đổi PDF ⇄ Word (.docx)',
    convertDesc: 'Giữ nguyên cấu trúc đoạn văn, tiêu đề, bảng biểu và font chữ Tiếng Việt Unicode.',
    btnRunConvert: 'Bắt Đầu Chuyển Đổi Ngay',
    btnRunPrivacy: 'Thực Thi Bảo Mật Tài Liệu',
    btnRunWatermark: 'Đóng Dấu Watermark Hàng Loạt',
    btnRunOrganizer: 'Thực Hiện Xử Lý PDF',
    resultsTitle: '✅ Kết quả xử lý gần nhất'
  },
  en: {
    brandSub: '100% Offline Document Suite',
    airgapTitle: 'AIR-GAP FIREWALL: ACTIVE',
    airgapDesc: '0 bytes sent to cloud • 100% Local CPU',
    navConvertTitle: 'Convert PDF ⇄ Word',
    navConvertSub: 'Batch PDF to Word & vice versa',
    navPrivacyTitle: 'Privacy Shield',
    navPrivacySub: 'Smart Redaction & Metadata Scrubber',
    navWatermarkTitle: 'Security Watermark',
    navWatermarkSub: 'Stamp CONFIDENTIAL across pages',
    navOrgTitle: 'Merge • Split • Compress',
    navOrgSub: 'All-in-one PDF page organizer',
    navAuditTitle: 'Air-Gap Certification',
    navAuditSub: 'Firewall telemetry & Store readiness',
    btnSample: 'Load Sample Confidential Files',
    outputFolderLabel: '📁 Output Folder:',
    btnChangeDir: 'Change folder...',
    btnClearList: 'Clear queue',
    dropTitle: 'Drag & Drop PDF or Word (.docx) files here',
    dropDesc: '100% Local Batch Processing on your PC — Unlimited size, zero cloud upload',
    btnBrowseFiles: 'Browse PDF / Word Files...',
    queueTitle: 'Document Processing Queue',
    convertHeader: '🔄 Convert PDF ⇄ Word (.docx)',
    convertDesc: 'Preserves headings, paragraphs, tables, and full Unicode fonts 100% offline.',
    btnRunConvert: 'Start Batch Conversion Now',
    btnRunPrivacy: 'Execute Privacy Shield',
    btnRunWatermark: 'Apply Batch Watermark',
    btnRunOrganizer: 'Run PDF Organizer',
    resultsTitle: '✅ Recent Processing Output'
  }
};

function formatBytes(bytes) {
  if (!bytes || bytes === 0) return '0 B';
  const k = 1024;
  const sizes = ['B', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(1)) + ' ' + sizes[i];
}

function addFilesToQueue(newFiles) {
  const allowedExts = ['.pdf', '.docx', '.png', '.jpg', '.jpeg', '.webp', '.bmp'];
  for (const f of newFiles) {
    if (!f || !f.path) continue;
    const ext = (f.ext || '').toLowerCase();
    if (!allowedExts.includes(ext)) continue;
    if (!fileQueue.some(existing => existing.path === f.path)) {
      fileQueue.push(f);
    }
  }
  renderFileQueue();
}

function renderFileQueue() {
  const listEl = document.getElementById('fileList');
  const badgeEl = document.getElementById('fileCountBadge');
  badgeEl.textContent = `${fileQueue.length} file`;

  if (fileQueue.length === 0) {
    listEl.innerHTML = `<div class="empty-result">Chưa có tài liệu nào trong hàng đợi. Hãy kéo thả file hoặc bấm nút Tạo File Mẫu ở góc trái!</div>`;
    return;
  }

  listEl.innerHTML = fileQueue
    .map((f, idx) => {
      const isPdf = f.ext === '.pdf';
      const isDocx = f.ext === '.docx';
      const badgeClass = isPdf ? 'ext-pdf' : isDocx ? 'ext-docx' : 'ext-pdf';
      const badgeLabel = isPdf ? 'PDF' : isDocx ? 'DOCX' : 'IMG•OCR';
      return `
        <div class="file-item">
          <div class="file-item-left">
            <span class="ext-badge ${badgeClass}">${badgeLabel}</span>
            <span class="file-name" title="${f.path}">${f.name}</span>
          </div>
          <div style="display:flex;align-items:center;gap:8px;">
            <span class="file-size">${formatBytes(f.size)}</span>
            <button class="btn-remove-file" data-idx="${idx}" title="Xóa khỏi danh sách">✕</button>
          </div>
        </div>
      `;
    })
    .join('');

  listEl.querySelectorAll('.btn-remove-file').forEach(btn => {
    btn.addEventListener('click', () => {
      const idx = parseInt(btn.getAttribute('data-idx'), 10);
      fileQueue.splice(idx, 1);
      renderFileQueue();
    });
  });
}

function renderResults(results, actionLabel) {
  const container = document.getElementById('resultsList');
  const badge = document.getElementById('resultSummaryBadge');

  const okCount = results.filter(r => r.success).length;
  badge.textContent = `${actionLabel}: ${okCount}/${results.length} hoàn tất`;

  container.innerHTML = results
    .map(r => {
      if (!r.success) {
        return `
          <div class="result-item error">
            <div class="result-meta">
              <strong>❌ ${r.fileName}</strong>
              <small style="color:#fca5a5;">Lỗi: ${r.error}</small>
            </div>
          </div>
        `;
      }

      let details = '';
      if (r.pagesConverted !== undefined) {
        details = `${r.pagesConverted} trang`;
        if (r.ocrPagesCount) details += ` • 👁️ Đã quét OCR ${r.ocrPagesCount} trang${r.ocrConfidence ? ` (${r.ocrConfidence}%)` : ''}`;
        if (r.totalWords) details += ` • ${r.totalWords} từ`;
        if (r.detectedTables) details += ` • ${r.detectedTables} bảng biểu`;
        if (r.metadataScrubbed) details += ` • Đã xóa Metadata ẩn`;
      } else if (r.totalRedactions !== undefined) {
        const sumKeys = Object.entries(r.matchedSummary || {})
          .map(([k, v]) => `${k}: ${v}`)
          .join(', ');
        details = `Đã bôi đen vĩnh viễn ${r.totalRedactions} thông tin nhạy cảm (${sumKeys || 'Clean'})`;
      } else if (r.removedMetadata !== undefined) {
        details = `Đã làm sạch toàn bộ Metadata ẩn (${r.fileType})`;
      } else if (r.watermarkText !== undefined) {
        details = `Đã đóng dấu "${r.watermarkText}" lên ${r.pageCount} trang`;
      } else if (r.mergedFilesCount !== undefined) {
        details = `Đã gộp ${r.mergedFilesCount} file PDF (${r.totalPages} trang)`;
      } else if (r.extractedPages !== undefined) {
        details = `Đã trích xuất ${r.extractedPages}/${r.originalPages} trang`;
      } else if (r.newSize !== undefined) {
        details = `Dung lượng mới: ${formatBytes(r.newSize)} (Tiết kiệm ${formatBytes(r.savedBytes)})`;
      }

      const safePath = (r.outputPath || '').replace(/\\/g, '\\\\');
      const outName = (r.outputPath || '').split(/[\\/]/).pop();

      return `
        <div class="result-item">
          <div class="result-meta">
            <strong>✅ ${outName}</strong>
            <small>${details}</small>
          </div>
          <div class="result-actions">
            <button class="btn-xs" onclick="window.privateDocAPI.openPath('${safePath}')">Mở File</button>
            <button class="btn-xs" onclick="window.privateDocAPI.showItemInFolder('${safePath}')">Mở Thư Mục</button>
          </div>
        </div>
      `;
    })
    .join('');
}

// Navigation tabs
document.querySelectorAll('.nav-item').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.nav-item').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    const tabId = btn.getAttribute('data-tab');
    document.getElementById(`tab-${tabId}`).classList.add('active');
  });
});

// Radio card highlight
document.querySelectorAll('.radio-cards').forEach(group => {
  group.querySelectorAll('input[type="radio"]').forEach(radio => {
    radio.addEventListener('change', () => {
      group.querySelectorAll('.radio-card').forEach(c => c.classList.remove('selected'));
      if (radio.checked) {
        radio.closest('.radio-card').classList.add('selected');
      }

      // Toggle sub-panels
      if (radio.name === 'privacyAction') {
        document.getElementById('redactionConfigBox').style.display =
          radio.value === 'redact' ? 'flex' : 'none';
      }
      if (radio.name === 'orgOperation') {
        document.getElementById('splitRangeBox').style.display =
          radio.value === 'split' ? 'flex' : 'none';
      }
    });
  });
});

// Watermark Sliders & Presets
const rngWmSize = document.getElementById('rngWmSize');
const rngWmOpacity = document.getElementById('rngWmOpacity');
rngWmSize.addEventListener('input', () => {
  document.getElementById('lblWmSize').textContent = rngWmSize.value;
});
rngWmOpacity.addEventListener('input', () => {
  document.getElementById('lblWmOpacity').textContent = rngWmOpacity.value;
});
document.querySelectorAll('.chip').forEach(chip => {
  chip.addEventListener('click', () => {
    document.getElementById('txtWatermarkContent').value = chip.getAttribute('data-wm');
  });
});

// Browse & Drag-Drop Files
document.getElementById('btnBrowseAll').addEventListener('click', async (e) => {
  e.stopPropagation();
  const files = await window.privateDocAPI.selectFiles({ type: 'all' });
  addFilesToQueue(files);
});

const dropZone = document.getElementById('dropZone');
dropZone.addEventListener('click', async () => {
  const files = await window.privateDocAPI.selectFiles({ type: 'all' });
  addFilesToQueue(files);
});

dropZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropZone.classList.add('dragover');
});
dropZone.addEventListener('dragleave', () => {
  dropZone.classList.remove('dragover');
});
dropZone.addEventListener('drop', async (e) => {
  e.preventDefault();
  dropZone.classList.remove('dragover');
  const droppedFiles = Array.from(e.dataTransfer.files || []);
  const paths = droppedFiles.map(f => window.privateDocAPI.getPathForFile(f)).filter(Boolean);
  if (paths.length) {
    const inspected = await window.privateDocAPI.inspectFiles(paths);
    addFilesToQueue(inspected);
  }
});

// Output directory picker
document.getElementById('btnSelectOutputDir').addEventListener('click', async () => {
  const dir = await window.privateDocAPI.selectOutputDir();
  if (dir) {
    customOutputDir = dir;
    document.getElementById('outputDirDisplay').textContent = dir;
  }
});
document.getElementById('btnResetOutputDir').addEventListener('click', () => {
  customOutputDir = null;
  document.getElementById('outputDirDisplay').textContent = 'Cùng thư mục với file gốc (Mặc định)';
});

document.getElementById('btnClearFiles').addEventListener('click', () => {
  fileQueue = [];
  renderFileQueue();
});

// 1-Click Sample Generator
document.getElementById('btnGenerateSample').addEventListener('click', async () => {
  const statusEl = document.getElementById('progressStatusText');
  statusEl.textContent = 'Đang tạo Hợp đồng Word & Báo cáo PDF mẫu...';
  try {
    const res = await window.privateDocAPI.generateSampleFiles();
    addFilesToQueue(res.files);
    statusEl.textContent = 'Đã nạp 2 file mẫu Tiếng Việt (PDF & DOCX)!';
  } catch (err) {
    statusEl.textContent = 'Lỗi tạo file mẫu: ' + err.message;
  }
});

// Progress Listener
window.privateDocAPI.onProgress((data) => {
  const statusEl = document.getElementById('progressStatusText');
  statusEl.textContent = `Đang xử lý (${data.current}/${data.total}): ${data.fileName}...`;
});

// ACTION 1: Batch Convert PDF <-> Word
document.getElementById('btnRunConvert').addEventListener('click', async () => {
  if (fileQueue.length === 0) {
    alert('Vui lòng chọn file PDF/Word hoặc bấm nút "✨ Tạo File Hợp Đồng Mẫu Để Test" ở góc trái bên dưới!');
    return;
  }
  const mode = document.querySelector('input[name="convertMode"]:checked').value;
  const ocrModeEl = document.getElementById('selOcrMode');
  const ocrLangEl = document.getElementById('selOcrLang');
  const ocrMode = ocrModeEl ? ocrModeEl.value : 'auto';
  const ocrLang = ocrLangEl ? ocrLangEl.value : 'vie+eng';
  const scrubMetadata = document.getElementById('chkConvertScrubMeta').checked;
  const watermarkText = document.getElementById('txtConvertWatermark').value.trim();

  const statusEl = document.getElementById('progressStatusText');
  statusEl.textContent = 'Đang chuyển đổi & quét OCR tài liệu Offline...';

  const results = await window.privateDocAPI.batchConvert({
    files: fileQueue,
    mode,
    ocrMode,
    ocrLang,
    outputDir: customOutputDir,
    scrubMetadata,
    watermarkText
  });

  statusEl.textContent = 'Hoàn tất chuyển đổi!';
  renderResults(results, 'Chuyển đổi');
});

// ACTION 2: Privacy Shield (Smart Redaction & Metadata Scrubber)
document.getElementById('btnRunPrivacy').addEventListener('click', async () => {
  if (fileQueue.length === 0) {
    alert('Vui lòng chọn file PDF/Word hoặc bấm nút "✨ Tạo File Hợp Đồng Mẫu Để Test" trước!');
    return;
  }
  const action = document.querySelector('input[name="privacyAction"]:checked').value;
  const customKeywords = document
    .getElementById('txtCustomKeywords')
    .value.split(',')
    .map(s => s.trim())
    .filter(Boolean);

  const redactionConfig = {
    redactIdCards: document.getElementById('chkRedactId').checked,
    redactPhones: document.getElementById('chkRedactPhone').checked,
    redactEmails: document.getElementById('chkRedactEmail').checked,
    redactBankCards: document.getElementById('chkRedactBank').checked,
    customKeywords
  };

  const statusEl = document.getElementById('progressStatusText');
  statusEl.textContent = 'Đang quét và bảo mật tài liệu...';

  const results = await window.privateDocAPI.privacyProcess({
    files: fileQueue,
    action,
    redactionConfig,
    outputDir: customOutputDir
  });

  statusEl.textContent = 'Hoàn tất bảo mật tài liệu!';
  renderResults(results, action === 'redact' ? 'Smart Redaction' : 'Xóa Metadata');
});

// ACTION 3: Watermark
document.getElementById('btnRunWatermark').addEventListener('click', async () => {
  const pdfFiles = fileQueue.filter(f => f.ext === '.pdf');
  if (pdfFiles.length === 0) {
    alert('Vui lòng thêm ít nhất 1 file PDF vào danh sách!');
    return;
  }
  const watermarkText = document.getElementById('txtWatermarkContent').value.trim() || 'CONFIDENTIAL';
  const fontSize = parseInt(rngWmSize.value, 10) || 38;
  const opacity = (parseInt(rngWmOpacity.value, 10) || 18) / 100;

  const statusEl = document.getElementById('progressStatusText');
  statusEl.textContent = 'Đang đóng dấu Watermark...';

  const results = await window.privateDocAPI.applyWatermark({
    files: pdfFiles,
    watermarkText,
    fontSize,
    opacity,
    scrubMetadata: true,
    outputDir: customOutputDir
  });

  statusEl.textContent = 'Hoàn tất đóng dấu Watermark!';
  renderResults(results, 'Watermark PDF');
});

// ACTION 4: PDF Organizer
document.getElementById('btnRunOrganizer').addEventListener('click', async () => {
  const pdfFiles = fileQueue.filter(f => f.ext === '.pdf');
  if (pdfFiles.length === 0) {
    alert('Vui lòng thêm ít nhất 1 file PDF vào danh sách!');
    return;
  }
  const operation = document.querySelector('input[name="orgOperation"]:checked').value;
  const pageRanges = document.getElementById('txtPageRanges').value.trim();

  const statusEl = document.getElementById('progressStatusText');
  statusEl.textContent = 'Đang xử lý cấu trúc PDF...';

  try {
    const results = await window.privateDocAPI.organizePdf({
      files: pdfFiles,
      operation,
      pageRanges,
      outputDir: customOutputDir
    });
    statusEl.textContent = 'Hoàn tất xử lý PDF!';
    renderResults(results, 'PDF Organizer');
  } catch (err) {
    statusEl.textContent = 'Lỗi: ' + err.message;
  }
});

// Language Toggle VI / EN
document.getElementById('btnLangToggle').addEventListener('click', () => {
  currentLang = currentLang === 'vi' ? 'en' : 'vi';
  const dict = i18nDict[currentLang];
  document.querySelectorAll('[data-i18n]').forEach(el => {
    const key = el.getAttribute('data-i18n');
    if (dict[key]) {
      el.textContent = dict[key];
    }
  });
});

// Initial render
renderFileQueue();
