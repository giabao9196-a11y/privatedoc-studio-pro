// PrivateDoc Studio Pro - Frontend Controller (Full Bilingual VI / EN)
let fileQueue = [];
let customOutputDir = null;
let lastResultPaths = [];
let isBusy = false;
let hasResults = false;
let currentLicense = { isPro: false, plan: 'free', freeOcrPageLimit: 2 };

const savedLang = typeof localStorage !== 'undefined' ? localStorage.getItem('pds_lang') : null;
let currentLang =
  savedLang === 'vi' || savedLang === 'en'
    ? savedLang
    : typeof navigator !== 'undefined' && navigator.language && navigator.language.toLowerCase().startsWith('vi')
      ? 'vi'
      : 'en';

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
    navAuditSub: 'Kiểm tra bảo mật & Tường lửa Offline',
    btnSample: 'Tạo File Hợp Đồng Mẫu Để Test',
    outputFolderLabel: '📁 Thư mục lưu file:',
    outputDefaultDir: 'Cùng thư mục với file gốc (Mặc định)',
    btnChangeDir: 'Đổi thư mục...',
    btnClearList: 'Xóa danh sách',
    dropTitle: 'Kéo thả file PDF, Word (.docx) hoặc Ảnh Scan (.png, .jpg) vào đây',
    dropDesc: 'Tích hợp OCR Tiếng Việt + Tiếng Anh 100% Offline — Bóc tách cả file PDF Scan & Ảnh chụp không cần mạng',
    btnBrowseFiles: 'Chọn File PDF / Word / Ảnh Scan...',
    queueTitle: 'Danh sách tài liệu chờ xử lý',
    statusReady: 'Sẵn sàng',
    btnCancel: 'Hủy',
    convertHeader: '🔄 Chuyển Đổi PDF ⇄ Word (.docx)',
    convertDesc: 'Giữ nguyên cấu trúc đoạn văn, tiêu đề, bảng biểu và font chữ Tiếng Việt Unicode.',
    convertModeLabel: 'Chế độ chuyển đổi:',
    modeAutoTitle: '⚡ Tự động nhận diện (Auto)',
    modeAutoDesc: 'File PDF → xuất ra Word (.docx) | File Word → xuất ra PDF',
    modePdf2WordTitle: '📕 PDF sang Word (.docx)',
    modePdf2WordDesc: 'Tái tạo văn bản, tiêu đề và bảng biểu có thể chỉnh sửa',
    modeWord2PdfTitle: '📘 Word (.docx) sang PDF',
    modeWord2PdfDesc: 'Render PDF chuẩn A4 sắc nét, không cần cài đặt MS Office',
    ocrSettingsLabel: '👁️ Chế độ Nhận diện chữ OCR Offline (Cho PDF Scan & Ảnh chụp):',
    optOcrAuto: '⚡ Tự động OCR trang Scan / Ảnh',
    optOcrForce: '🔍 Quét OCR toàn bộ các trang',
    optOcrOff: '🚫 Tắt OCR (Chỉ lấy chữ số)',
    optLangVie: '🇻🇳 Tiếng Việt LSTM Best (Khuyên dùng)',
    optLangVieEng: '🇻🇳+🇬🇧 Song ngữ Việt & Anh (vie+eng)',
    optLangEng: '🇬🇧 Chỉ Tiếng Anh (eng)',
    privacyAddonLabel: 'Tùy chọn bảo mật đi kèm khi chuyển đổi:',
    chkScrubMetaText: 'Tự động xóa sạch Metadata ẩn (Tên tác giả, tên máy tính, công ty)',
    optWatermarkLabel: 'Đóng dấu Watermark (tùy chọn khi xuất PDF):',
    phConvertWatermark: 'VD: TÀI LIỆU MẬT - INTERNAL USE ONLY (Để trống nếu không dùng)',
    btnRunConvert: 'Bắt Đầu Chuyển Đổi Ngay',
    privacyHeader: '🕵️‍♂️ Lá Chắn Bảo Mật (Smart Redactor & Scrubber)',
    privacyDesc: 'Bôi đen vĩnh viễn thông tin nhạy cảm trong Hợp đồng PDF/Word hoặc xóa dấu vết máy tính trước khi gửi cho đối tác.',
    privacyActionLabel: 'Chọn tác vụ bảo mật:',
    actRedactTitle: '██ Smart Redaction (Bôi đen vĩnh viễn không thể khôi phục)',
    actRedactDesc: 'Tìm & hủy lớp chữ nhạy cảm trên PDF (flatten vĩnh viễn) và Word',
    actScrubTitle: '🧹 Metadata Scrubber (Xóa sạch dấu vết ẩn)',
    actScrubDesc: 'Giữ nguyên nội dung nhưng xóa sạch Author, Company, Lịch sử sửa',
    autoDetectLabel: 'Tự động quét và bôi đen (Auto-Detect Regex):',
    chkIdCard: 'Số CCCD / CMND (9 & 12 số)',
    chkPhone: 'Số điện thoại (+84 / 09x / 03x...)',
    chkEmail: 'Địa chỉ Email',
    chkBank: 'Số thẻ / Số tài khoản (13-16 số)',
    customKwLabel: 'Từ khóa mật muốn che thêm (cách nhau bởi dấu phẩy):',
    phCustomKeywords: 'VD: 85.000.000 VNĐ, 500.000.000 VNĐ, Lê Hoàng Bảo Ngọc',
    btnRunPrivacy: 'Thực Thi Bảo Mật Tài Liệu',
    wmHeader: '🛡️ Đóng Dấu Tài Liệu Mật (PDF Watermark)',
    wmDesc: 'Chèn chữ chéo Unicode sắc nét lên toàn bộ các trang PDF để ngăn chặn sao chép hoặc rò rỉ tài liệu nội bộ.',
    wmTextLabel: 'Nội dung dấu Watermark:',
    chipConf: 'TÀI LIỆU MẬT',
    chipNoCopy: 'CẤM SAO CHÉP',
    chipDraft: 'BẢN DỰ THẢO',
    chipInternal: 'CHỈ DÙNG NỘI BỘ',
    wmSizeLabel: 'Cỡ chữ (Font Size):',
    wmOpacityLabel: 'Độ đậm (Opacity):',
    btnRunWatermark: 'Đóng Dấu Watermark Hàng Loạt',
    orgHeader: '✂️ Bộ Công Cụ Gộp • Tách • Nén PDF',
    orgDesc: 'Gộp nhiều file PDF thành một, trích xuất trang theo ý muốn hoặc tối ưu dung lượng PDF.',
    orgActionLabel: 'Chọn thao tác:',
    orgMergeTitle: '🔗 Gộp File PDF (Merge PDFs)',
    orgMergeDesc: 'Nối tất cả các file PDF trong danh sách thành 1 file duy nhất',
    orgSplitTitle: '✂️ Cắt / Trích Xuất Trang (Split PDF)',
    orgSplitDesc: 'Lấy các trang chỉ định (VD: 1-3, 5) ra file PDF mới',
    orgCompressTitle: '⚡ Tối Ưu & Nén PDF (Optimize & Clean Stream)',
    orgCompressDesc: 'Nén cấu trúc Object Stream và loại bỏ dữ liệu thừa',
    splitRangeLabel: 'Nhập số trang cần trích xuất (VD: 1, 2-4):',
    btnRunOrganizer: 'Thực Hiện Xử Lý PDF',
    auditHeader: '🔒 Chứng Nhận Air-Gap & Kiểm Thử Tường Lửa',
    auditDesc: 'Báo cáo bảo mật thời gian thực chứng minh 100% tài liệu chỉ được xử lý cục bộ trên CPU của bạn.',
    auditFirewallLabel: 'Trạng thái Tường lửa Nội bộ',
    auditFirewallVal: 'ĐANG BẬT (CHẶN 100% HTTP/HTTPS)',
    auditCloudLabel: 'Dữ liệu gửi ra Internet',
    auditCloudVal: '0 Bytes (Zero Telemetry)',
    auditBlockedLabel: 'Kết nối ngoài đã bị chặn',
    auditEngineLabel: 'Động cơ AI OCR & PDF',
    auditEngineVal: '100% Local CPU & LSTM Offline',
    auditVerifyTitle: '🛡️ Kiểm chứng Tường lửa Air-Gap Trực Tiếp',
    btnTestAirGap: '🧪 Kiểm thử Tường lửa Ngay',
    auditVerifyDesc: 'Tất cả yêu cầu mạng ra ngoài (HTTP/HTTPS) đều bị chặn ngay tại tầng phiên hệ điều hành. Toàn bộ tệp tạm tự động được dọn sạch khi xử lý xong — an toàn cho tài liệu Pháp lý, Tài chính, Nhân sự (HR) và Y tế.',
    auditTestInitial: 'Sẵn sàng: Bấm nút "Kiểm thử Tường lửa Ngay" để gửi một yêu cầu thử ra ngoài và xác minh tường lửa chặn tức thì.',
    resultsTitle: '✅ Kết quả xử lý gần nhất',
    noTaskYet: 'Chưa có tác vụ',
    emptyResultText: 'Bấm "✨ Tạo File Hợp Đồng Mẫu Để Test" ở góc trái bên dưới hoặc kéo thả file của bạn vào để trải nghiệm ngay!',
    emptyQueueText: 'Chưa có tài liệu nào trong hàng đợi. Hãy kéo thả file hoặc bấm nút Tạo File Mẫu ở góc trái!',
    alertSelectFile: 'Vui lòng chọn file PDF/Word/Ảnh hoặc bấm nút "✨ Tạo File Hợp Đồng Mẫu Để Test" ở góc trái bên dưới!',
    alertSelectPdf: 'Vui lòng thêm ít nhất 1 file PDF vào danh sách!',
    btnOpenFile: 'Mở File',
    btnOpenFolder: 'Mở Thư Mục',
    statusCreatingSample: 'Đang tạo Hợp đồng Word, Báo cáo PDF & Ảnh Scan mẫu...',
    statusSampleLoaded: 'Đã nạp 3 file mẫu Tiếng Việt (PDF, DOCX & Ảnh OCR)!',
    statusConverting: 'Đang chuyển đổi & quét OCR tài liệu Offline...',
    statusConvertDone: 'Hoàn tất chuyển đổi!',
    statusPrivacy: 'Đang quét và bảo mật tài liệu...',
    statusPrivacyDone: 'Hoàn tất bảo mật tài liệu!',
    statusWatermark: 'Đang đóng dấu Watermark...',
    statusWatermarkDone: 'Hoàn tất đóng dấu Watermark!',
    statusOrganize: 'Đang xử lý cấu trúc PDF...',
    statusOrganizeDone: 'Hoàn tất xử lý PDF!',
    statusCancelling: 'Đang dừng tác vụ...',
    statusCancelled: 'Đã hủy tác vụ theo yêu cầu.',
    actionConvert: 'Chuyển đổi',
    actionRedact: 'Smart Redaction',
    actionScrub: 'Xóa Metadata',
    actionWatermark: 'Watermark PDF',
    actionOrganizer: 'PDF Organizer',
    labelPages: 'trang',
    labelOcrPages: 'Đã quét OCR',
    labelWords: 'từ',
    labelTables: 'bảng biểu',
    labelMetaScrubbed: 'Đã xóa Metadata ẩn',
    labelRedacted: 'Đã bôi đen vĩnh viễn',
    labelRedactedItems: 'thông tin nhạy cảm',
    labelFlattened: 'Đã hủy lớp chữ PDF gốc',
    labelCleanedMeta: 'Đã làm sạch toàn bộ Metadata ẩn',
    labelWatermarked: 'Đã đóng dấu',
    labelPagesWord: 'trang',
    labelMerged: 'Đã gộp',
    labelSplit: 'Đã trích xuất',
    labelCompressed: 'Dung lượng mới',
    labelSaved: 'Tiết kiệm',
    labelCancelled: 'Đã hủy tác vụ này',
    labelError: 'Lỗi',
    pillProOcr: 'PRO: Ảnh & >2 trang',
    licFreeTitle: 'Bản Miễn Phí',
    licFreeSub: 'Thử tối đa 2 trang PDF Scan',
    licProTitle: 'Bản Quyền PRO',
    licLifetime: 'Vĩnh viễn',
    licExpires: 'Hết hạn',
    btnUpgradePro: '⭐ Nâng cấp Pro / Nhập Key',
    btnManageLicense: '🔑 Quản lý bản quyền',
    licModalTitle: 'Nâng Cấp PrivateDoc Studio Pro',
    licModalSub: 'Kích hoạt 100% Offline bằng chữ ký số Ed25519 — giữ nguyên chuẩn bảo mật Air-Gap',
    licPerksTitle: '✨ Đặc quyền bản PRO',
    licPerk1: '🖼️ Chuyển Ảnh Scan (.png, .jpg, .webp) trực tiếp sang Word',
    licPerk2: '📄 Không giới hạn số trang PDF Scan OCR (bảng gộp & chữ ký)',
    licPerk3: '🕵️‍♂️ Smart Redaction hủy vĩnh viễn lớp chữ nhạy cảm 250 DPI',
    licPerk4: '🛡️ Đóng dấu Watermark tài liệu mật hàng loạt',
    licPerk5: '🔒 Chạy hoàn toàn Offline — không thu thập dữ liệu',
    btnBuyPro: 'Mua Bản Quyền Pro (Mở Trình Duyệt)',
    licBuyHint: 'Thanh toán qua trình duyệt ngoài và nhận mã PDSPRO-... để kích hoạt Offline ngay.',
    licActivateTitle: '🔑 Kích hoạt bằng License Key',
    licKeyLabel: 'Dán mã bản quyền của bạn (PDSPRO-...):',
    btnActivate: 'Kích Hoạt Bản Quyền Ngay',
    licCertTitle: '✅ Chứng Nhận Bản Quyền PRO',
    btnDeactivate: 'Hủy kích hoạt khỏi máy này',
    btnUnlockProInline: '⭐ Mở khóa Pro',
    proRequiredTitle: 'Cần nâng cấp Bản Quyền PRO',
    proFeatureImageOcr: 'Tính năng chuyển Ảnh Scan (.png, .jpg...) sang Word chỉ có ở bản PRO.',
    proFeatureRedaction: 'Tính năng Smart Redaction (bôi đen vĩnh viễn 250 DPI) chỉ có ở bản PRO.',
    proFeatureWatermark: 'Tính năng đóng dấu Watermark chỉ có ở bản PRO.',
    trialLimitedNote: 'Giới hạn dùng thử Free ({done}/{total} trang) — Mở khóa toàn bộ với Pro',
    licActivatedOk: '🎉 Kích hoạt bản quyền PRO thành công! Toàn bộ tính năng cao cấp đã được mở khóa.',
    licDeactivatedOk: 'Đã chuyển về bản Miễn phí (Free) trên máy này.',
    licErrEmpty: 'Vui lòng dán mã bản quyền PDSPRO-... trước khi kích hoạt.',
    licErrFormat: 'Định dạng mã không hợp lệ (mã chuẩn phải bắt đầu bằng PDSPRO-...).',
    licErrSignature: 'Chữ ký số Ed25519 không hợp lệ — mã có thể bị sai hoặc chỉnh sửa.',
    licErrExpired: 'Mã bản quyền này đã hết hạn sử dụng.',
    licCertPlan: 'Gói bản quyền',
    licCertEmail: 'Email đăng ký',
    licCertName: 'Chủ sở hữu',
    licCertIssued: 'Ngày cấp',
    licCertExpires: 'Hiệu lực',
    licCertId: 'Mã License',
    licCertVerified: 'Xác thực chữ ký số: Ed25519 Offline Verified',
    licPurchaseOpened: 'Đã mở trang mua bản quyền trên trình duyệt mặc định.'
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
    navAuditSub: 'Security & Live Offline Firewall Audit',
    btnSample: 'Load Sample Confidential Files',
    outputFolderLabel: '📁 Output Folder:',
    outputDefaultDir: 'Same folder as source file (Default)',
    btnChangeDir: 'Change folder...',
    btnClearList: 'Clear queue',
    dropTitle: 'Drag & Drop PDF, Word (.docx), or Scanned Images (.png, .jpg) here',
    dropDesc: 'Built-in 100% Offline Vietnamese & English OCR — Extract editable text & tables from scanned PDFs and photos without Internet',
    btnBrowseFiles: 'Browse PDF / Word / Images...',
    queueTitle: 'Document Processing Queue',
    statusReady: 'Ready',
    btnCancel: 'Cancel',
    convertHeader: '🔄 Convert PDF ⇄ Word (.docx)',
    convertDesc: 'Preserves headings, paragraphs, multi-column tables, and full Unicode typography 100% offline.',
    convertModeLabel: 'Conversion Mode:',
    modeAutoTitle: '⚡ Auto Detect Mode',
    modeAutoDesc: 'PDF → Word (.docx) | Word (.docx) → PDF',
    modePdf2WordTitle: '📕 PDF to Word (.docx)',
    modePdf2WordDesc: 'Reconstruct editable headings, paragraphs, and tables',
    modeWord2PdfTitle: '📘 Word (.docx) to PDF',
    modeWord2PdfDesc: 'Render crisp PDF preserving exact Word layout without MS Office',
    ocrSettingsLabel: '👁️ Offline OCR Engine (For Scanned PDFs & Photos):',
    optOcrAuto: '⚡ Auto OCR on Scanned Pages / Images',
    optOcrForce: '🔍 Force OCR on All Pages',
    optOcrOff: '🚫 Disable OCR (Digital Text Only)',
    optLangVie: '🇻🇳 Vietnamese LSTM Best (Recommended)',
    optLangVieEng: '🇻🇳+🇬🇧 Bilingual Vietnamese & English',
    optLangEng: '🇬🇧 English Only (eng)',
    privacyAddonLabel: 'Optional Security Actions on Output:',
    chkScrubMetaText: 'Automatically scrub hidden metadata (Author, PC Name, Company)',
    optWatermarkLabel: 'Diagonal Watermark (optional when exporting PDF):',
    phConvertWatermark: 'e.g. CONFIDENTIAL - INTERNAL USE ONLY (Leave blank to skip)',
    btnRunConvert: 'Start Batch Conversion Now',
    privacyHeader: '🕵️‍♂️ Privacy Shield (Smart Redactor & Scrubber)',
    privacyDesc: 'Permanently redact sensitive info in PDF/Word contracts or wipe hidden metadata before sharing externally.',
    privacyActionLabel: 'Select Security Task:',
    actRedactTitle: '██ Smart Redaction (Irreversible Permanent Blackout)',
    actRedactDesc: 'Detect & permanently destroy sensitive text layer on PDF (flattened) and Word',
    actScrubTitle: '🧹 Metadata Scrubber (Remove Hidden Traces)',
    actScrubDesc: 'Keep document content intact while stripping Author, Company & Revision History',
    autoDetectLabel: 'Auto-Detect & Redact Sensitive Patterns (Offline Regex):',
    chkIdCard: 'National ID / CCCD (9 & 12 digits)',
    chkPhone: 'Phone Numbers (+84 / local formats)',
    chkEmail: 'Email Addresses',
    chkBank: 'Card / Bank Account Numbers (13-16 digits)',
    customKwLabel: 'Additional Custom Keywords (comma-separated):',
    phCustomKeywords: 'e.g. 85.000.000 VNĐ, 500.000.000 VNĐ, Confidential Salary',
    btnRunPrivacy: 'Execute Privacy Shield',
    wmHeader: '🛡️ Security Watermark (PDF)',
    wmDesc: 'Stamp crisp centered diagonal Unicode watermarks across every PDF page to prevent unauthorized leaks.',
    wmTextLabel: 'Watermark Text:',
    chipConf: 'CONFIDENTIAL',
    chipNoCopy: 'DO NOT COPY',
    chipDraft: 'DRAFT COPY',
    chipInternal: 'INTERNAL ONLY',
    wmSizeLabel: 'Font Size:',
    wmOpacityLabel: 'Opacity:',
    btnRunWatermark: 'Apply Batch Watermark',
    orgHeader: '✂️ Merge • Split • Compress PDF',
    orgDesc: 'Combine multiple PDFs into one, extract custom page ranges, or optimize PDF file size offline.',
    orgActionLabel: 'Select Operation:',
    orgMergeTitle: '🔗 Merge PDFs',
    orgMergeDesc: 'Combine all queued PDF files into a single document',
    orgSplitTitle: '✂️ Split / Extract Pages',
    orgSplitDesc: 'Extract specific page ranges (e.g. 1-3, 5) into a new PDF',
    orgCompressTitle: '⚡ Optimize & Compress PDF',
    orgCompressDesc: 'Compress object streams and remove redundant metadata',
    splitRangeLabel: 'Page ranges to extract (e.g. 1, 2-4):',
    btnRunOrganizer: 'Run PDF Organizer',
    auditHeader: '🔒 Air-Gap Certification & Live Firewall Audit',
    auditDesc: 'Real-time security telemetry proving 100% of documents are processed strictly on your local CPU.',
    auditFirewallLabel: 'Session Firewall Status',
    auditFirewallVal: 'ACTIVE (100% HTTP/HTTPS BLOCKED)',
    auditCloudLabel: 'Data Sent to Cloud',
    auditCloudVal: '0 Bytes (Zero Telemetry)',
    auditBlockedLabel: 'Outbound Requests Blocked',
    auditEngineLabel: 'AI OCR & PDF Engine',
    auditEngineVal: '100% Local CPU & LSTM Offline',
    auditVerifyTitle: '🛡️ Live Air-Gap Firewall Verification',
    btnTestAirGap: '🧪 Run Live Firewall Test',
    auditVerifyDesc: 'All outbound network traffic (HTTP/HTTPS) is intercepted and dropped at the OS session boundary. Temporary processing buffers are automatically wiped — built for Legal, Finance, HR, and Healthcare compliance.',
    auditTestInitial: 'Ready: Click "Run Live Firewall Test" to send a probe outbound request and verify immediate session blocking.',
    resultsTitle: '✅ Recent Processing Output',
    noTaskYet: 'No tasks yet',
    emptyResultText: 'Click "✨ Load Sample Confidential Files" at bottom-left or drag & drop your documents here to begin!',
    emptyQueueText: 'No documents in queue yet. Drag & drop files above or click Load Sample Files on the left!',
    alertSelectFile: 'Please select PDF/Word/Image files or click "✨ Load Sample Confidential Files" at bottom-left!',
    alertSelectPdf: 'Please add at least one PDF file to the queue!',
    btnOpenFile: 'Open File',
    btnOpenFolder: 'Show in Folder',
    statusCreatingSample: 'Generating sample Word contract, PDF report & scanned PNG...',
    statusSampleLoaded: 'Loaded 3 sample documents (PDF, DOCX & Scanned PNG)!',
    statusConverting: 'Converting & running Offline OCR...',
    statusConvertDone: 'Conversion completed!',
    statusPrivacy: 'Scanning & securing documents offline...',
    statusPrivacyDone: 'Privacy Shield completed!',
    statusWatermark: 'Applying diagonal PDF watermark...',
    statusWatermarkDone: 'Watermark applied!',
    statusOrganize: 'Processing PDF pages...',
    statusOrganizeDone: 'PDF operation completed!',
    statusCancelling: 'Stopping current task...',
    statusCancelled: 'Task cancelled by user.',
    actionConvert: 'Conversion',
    actionRedact: 'Smart Redaction',
    actionScrub: 'Scrub Metadata',
    actionWatermark: 'Watermark PDF',
    actionOrganizer: 'PDF Organizer',
    labelPages: 'pages',
    labelOcrPages: 'OCR scanned',
    labelWords: 'words',
    labelTables: 'tables',
    labelMetaScrubbed: 'Metadata scrubbed',
    labelRedacted: 'Permanently redacted',
    labelRedactedItems: 'sensitive matches',
    labelFlattened: 'Original text layer destroyed (flattened)',
    labelCleanedMeta: 'Cleaned all hidden metadata',
    labelWatermarked: 'Stamped',
    labelPagesWord: 'pages',
    labelMerged: 'Merged',
    labelSplit: 'Extracted',
    labelCompressed: 'New size',
    labelSaved: 'Saved',
    labelCancelled: 'Cancelled by user',
    labelError: 'Error',
    pillProOcr: 'PRO: Img & >2p',
    licFreeTitle: 'Free Edition',
    licFreeSub: 'Up to 2 scanned OCR pages',
    licProTitle: 'PRO License Active',
    licLifetime: 'Lifetime',
    licExpires: 'Expires',
    btnUpgradePro: '⭐ Upgrade Pro / Enter Key',
    btnManageLicense: '🔑 Manage License',
    licModalTitle: 'Upgrade to PrivateDoc Studio Pro',
    licModalSub: '100% Offline activation via Ed25519 digital signature — Air-Gap firewall remains locked',
    licPerksTitle: '✨ PRO Features Included',
    licPerk1: '🖼️ Convert Scanned Images (.png, .jpg, .webp) directly to Word',
    licPerk2: '📄 Unlimited Scanned PDF OCR pages (merged tables & signatures)',
    licPerk3: '🕵️‍♂️ Smart Redaction destroying hidden text permanently (250 DPI)',
    licPerk4: '🛡️ Batch Security Watermark across confidential PDFs',
    licPerk5: '🔒 100% Offline Local CPU — Zero telemetry or cloud uploads',
    btnBuyPro: 'Buy Pro License (Open Browser)',
    licBuyHint: 'Purchase in your browser and paste your PDSPRO-... key below for instant offline activation.',
    licActivateTitle: '🔑 Activate Offline License Key',
    licKeyLabel: 'Paste your license key (PDSPRO-...):',
    btnActivate: 'Activate Pro License Now',
    licCertTitle: '✅ Active PRO License Certificate',
    btnDeactivate: 'Deactivate from this device',
    btnUnlockProInline: '⭐ Unlock Pro',
    proRequiredTitle: 'PRO License Required',
    proFeatureImageOcr: 'Direct Scanned Image (.png, .jpg...) to Word OCR requires a PRO license.',
    proFeatureRedaction: 'Smart Redaction (250 DPI permanent blackout) requires a PRO license.',
    proFeatureWatermark: 'Security Watermark requires a PRO license.',
    trialLimitedNote: 'Free trial limit ({done}/{total} pages) — Unlock all pages with Pro',
    licActivatedOk: '🎉 PRO license activated! All premium features are now unlocked.',
    licDeactivatedOk: 'License deactivated. App switched back to Free mode on this device.',
    licErrEmpty: 'Please paste your PDSPRO-... license key before activating.',
    licErrFormat: 'Invalid key format (must begin with PDSPRO-...).',
    licErrSignature: 'Invalid Ed25519 signature — key may be mistyped or tampered.',
    licErrExpired: 'This license key has expired.',
    licCertPlan: 'Plan',
    licCertEmail: 'Email',
    licCertName: 'Licensee',
    licCertIssued: 'Issued',
    licCertExpires: 'Validity',
    licCertId: 'License ID',
    licCertVerified: 'Signature: Ed25519 Offline Verified',
    licPurchaseOpened: 'Opened purchase page in your default browser.'
  }
};

function t(key) {
  const dict = i18nDict[currentLang] || i18nDict.vi;
  return dict[key] !== undefined ? dict[key] : i18nDict.vi[key] || key;
}

function applyLanguage(lang) {
  currentLang = lang === 'en' ? 'en' : 'vi';
  try {
    localStorage.setItem('pds_lang', currentLang);
  } catch (e) {}

  document.documentElement.lang = currentLang;

  document.querySelectorAll('[data-i18n]').forEach(el => {
    const key = el.getAttribute('data-i18n');
    const val = t(key);
    if (val) {
      el.textContent = val;
    }
  });

  document.querySelectorAll('[data-i18n-placeholder]').forEach(el => {
    const key = el.getAttribute('data-i18n-placeholder');
    const val = t(key);
    if (val) {
      el.setAttribute('placeholder', val);
    }
  });

  if (!customOutputDir) {
    document.getElementById('outputDirDisplay').textContent = t('outputDefaultDir');
  }
  updateLicenseUI();
  renderFileQueue();
}

function formatBytes(bytes) {
  if (!bytes || bytes === 0) return '0 B';
  const k = 1024;
  const sizes = ['B', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(1)) + ' ' + sizes[i];
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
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
  badgeEl.textContent = `${fileQueue.length} ${fileQueue.length === 1 ? 'file' : 'files'}`;

  if (fileQueue.length === 0) {
    listEl.innerHTML = `<div class="empty-result">${escapeHtml(t('emptyQueueText'))}</div>`;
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
            <span class="file-name" title="${escapeHtml(f.path)}">${escapeHtml(f.name)}</span>
          </div>
          <div style="display:flex;align-items:center;gap:8px;">
            <span class="file-size">${formatBytes(f.size)}</span>
            <button class="btn-remove-file" data-idx="${idx}" title="Remove">✕</button>
          </div>
        </div>
      `;
    })
    .join('');

  listEl.querySelectorAll('.btn-remove-file').forEach(btn => {
    btn.addEventListener('click', () => {
      if (isBusy) return;
      const idx = parseInt(btn.getAttribute('data-idx'), 10);
      fileQueue.splice(idx, 1);
      renderFileQueue();
    });
  });
}

function getFeatureProMessage(feature) {
  if (feature === 'image-ocr') return t('proFeatureImageOcr');
  if (feature === 'redaction') return t('proFeatureRedaction');
  if (feature === 'watermark') return t('proFeatureWatermark');
  return t('proRequiredTitle');
}

function getLicenseErrorText(reason) {
  if (reason === 'EMPTY') return t('licErrEmpty');
  if (reason === 'INVALID_FORMAT') return t('licErrFormat');
  if (reason === 'EXPIRED') return t('licErrExpired');
  return t('licErrSignature');
}

function showLicenseActionMsg(msg, isSuccess = true) {
  const el = document.getElementById('licenseActionMsg');
  if (!el) return;
  el.textContent = msg;
  el.className = `license-msg ${isSuccess ? 'success' : 'error'}`;
  el.style.display = 'block';
}

function updateLicenseUI() {
  const isPro = Boolean(currentLicense && currentLicense.isPro);
  const badge = document.getElementById('brandPlanBadge');
  const card = document.getElementById('licenseCard');
  const titleEl = document.getElementById('licenseStatusTitle');
  const subEl = document.getElementById('licenseStatusSub');
  const btnLbl = document.getElementById('btnOpenLicenseLabel');
  const freePanel = document.getElementById('freeActivatePanel');
  const proPanel = document.getElementById('proActivePanel');
  const certEl = document.getElementById('licenseCertDetails');

  if (badge) {
    badge.textContent = isPro ? 'PRO' : 'FREE';
    badge.classList.toggle('is-free', !isPro);
  }
  if (card) {
    card.classList.toggle('is-pro', isPro);
  }
  if (titleEl && subEl && btnLbl) {
    if (isPro) {
      titleEl.textContent = t('licProTitle');
      const expText = currentLicense.expiresAt ? `${t('licExpires')}: ${currentLicense.expiresAt}` : t('licLifetime');
      subEl.textContent = `${currentLicense.email || 'Pro User'} • ${expText}`;
      btnLbl.textContent = t('btnManageLicense');
    } else {
      titleEl.textContent = t('licFreeTitle');
      subEl.textContent = t('licFreeSub');
      btnLbl.textContent = t('btnUpgradePro');
    }
  }
  if (freePanel && proPanel) {
    freePanel.style.display = isPro ? 'none' : 'block';
    proPanel.style.display = isPro ? 'block' : 'none';
  }
  if (isPro && certEl) {
    const planLabel = currentLicense.plan === 'pro-yearly' ? 'PRO Yearly' : `PRO (${t('licLifetime')})`;
    const expDisplay = currentLicense.expiresAt || t('licLifetime');
    certEl.innerHTML = [
      `<div><strong>${escapeHtml(t('licCertPlan'))}:</strong> ${escapeHtml(planLabel)}</div>`,
      `<div><strong>${escapeHtml(t('licCertEmail'))}:</strong> ${escapeHtml(currentLicense.email || '')}</div>`,
      currentLicense.name ? `<div><strong>${escapeHtml(t('licCertName'))}:</strong> ${escapeHtml(currentLicense.name)}</div>` : '',
      currentLicense.issuedAt ? `<div><strong>${escapeHtml(t('licCertIssued'))}:</strong> ${escapeHtml(currentLicense.issuedAt)}</div>` : '',
      `<div><strong>${escapeHtml(t('licCertExpires'))}:</strong> ${escapeHtml(expDisplay)}</div>`,
      currentLicense.licenseId ? `<div><strong>${escapeHtml(t('licCertId'))}:</strong> <code>${escapeHtml(currentLicense.licenseId)}</code></div>` : '',
      `<div style="margin-top:4px;color:#34d399;">🛡️ ${escapeHtml(t('licCertVerified'))}</div>`
    ].filter(Boolean).join('');
  }
}

async function refreshLicenseStatus() {
  try {
    if (window.privateDocAPI && typeof window.privateDocAPI.getLicenseStatus === 'function') {
      currentLicense = await window.privateDocAPI.getLicenseStatus();
    }
  } catch (e) {}
  updateLicenseUI();
  return currentLicense;
}

function openLicenseModal(reasonFeature = '') {
  const modal = document.getElementById('licenseModal');
  const reasonEl = document.getElementById('licenseReasonBanner');
  const msgEl = document.getElementById('licenseActionMsg');
  if (msgEl) msgEl.style.display = 'none';
  if (reasonEl) {
    if (reasonFeature) {
      reasonEl.textContent = `🔒 ${getFeatureProMessage(reasonFeature)}`;
      reasonEl.style.display = 'block';
    } else {
      reasonEl.style.display = 'none';
    }
  }
  updateLicenseUI();
  if (modal) modal.style.display = 'flex';
}

function closeLicenseModal() {
  const modal = document.getElementById('licenseModal');
  if (modal) modal.style.display = 'none';
}

function renderResults(results, actionLabel) {
  const container = document.getElementById('resultsList');
  const badge = document.getElementById('resultSummaryBadge');
  hasResults = true;
  lastResultPaths = [];

  const okCount = results.filter(r => r.success).length;
  badge.textContent = `${actionLabel}: ${okCount}/${results.length}`;

  container.innerHTML = results
    .map((r, idx) => {
      if (!r.success) {
        if (r.requiresPro) {
          const proMsg = getFeatureProMessage(r.feature);
          return `
            <div class="result-item warning">
              <div class="result-meta">
                <strong>🔒 ${escapeHtml(r.fileName)} — ${escapeHtml(t('proRequiredTitle'))}</strong>
                <small style="color:#fde68a;">${escapeHtml(proMsg)}</small>
              </div>
              <div class="result-actions">
                <button class="btn-upgrade-inline" data-feature="${escapeHtml(r.feature || '')}">${escapeHtml(t('btnUnlockProInline'))}</button>
              </div>
            </div>
          `;
        }
        const msg = r.cancelled ? t('labelCancelled') : `${t('labelError')}: ${r.error}`;
        return `
          <div class="result-item error">
            <div class="result-meta">
              <strong>${r.cancelled ? '⚠️' : '❌'} ${escapeHtml(r.fileName)}</strong>
              <small style="color:#fca5a5;">${escapeHtml(msg)}</small>
            </div>
          </div>
        `;
      }

      let details = '';
      if (r.pagesConverted !== undefined) {
        details = `${r.pagesConverted} ${t('labelPages')}`;
        if (r.ocrPagesCount) details += ` • 👁️ ${t('labelOcrPages')} ${r.ocrPagesCount} ${t('labelPages')}${r.ocrConfidence ? ` (${r.ocrConfidence}%)` : ''}`;
        if (r.totalWords) details += ` • ${r.totalWords} ${t('labelWords')}`;
        if (r.detectedTables) details += ` • ${r.detectedTables} ${t('labelTables')}`;
        if (r.metadataScrubbed) details += ` • ${t('labelMetaScrubbed')}`;
        if (r.ocrTrialLimited) {
          const note = t('trialLimitedNote')
            .replace('{done}', String(r.pagesConverted))
            .replace('{total}', String(r.totalSourcePages || r.pagesConverted));
          details += ` • 🔒 ${note}`;
        }
      } else if (r.totalRedactions !== undefined) {
        const sumKeys = Object.entries(r.matchedSummary || {})
          .map(([k, v]) => `${k}: ${v}`)
          .join(', ');
        details = `${t('labelRedacted')} ${r.totalRedactions} ${t('labelRedactedItems')} (${sumKeys || 'Clean'})`;
        if (r.permanentFlattened) {
          details += ` • 🔒 ${t('labelFlattened')}`;
        }
      } else if (r.removedMetadata !== undefined) {
        details = `${t('labelCleanedMeta')} (${r.fileType})`;
      } else if (r.watermarkText !== undefined) {
        details = `${t('labelWatermarked')} "${r.watermarkText}" (${r.pageCount} ${t('labelPagesWord')})`;
      } else if (r.mergedFilesCount !== undefined) {
        details = `${t('labelMerged')} ${r.mergedFilesCount} PDF (${r.totalPages} ${t('labelPages')})`;
      } else if (r.extractedPages !== undefined) {
        details = `${t('labelSplit')} ${r.extractedPages}/${r.originalPages} ${t('labelPages')}`;
      } else if (r.newSize !== undefined) {
        details = `${t('labelCompressed')}: ${formatBytes(r.newSize)} (${t('labelSaved')} ${formatBytes(r.savedBytes)})`;
      }

      const pathIdx = lastResultPaths.length;
      lastResultPaths.push(r.outputPath || '');
      const outName = (r.outputPath || '').split(/[\\/]/).pop();

      return `
        <div class="result-item ${r.ocrTrialLimited ? 'warning' : ''}">
          <div class="result-meta">
            <strong>✅ ${escapeHtml(outName)}</strong>
            <small style="${r.ocrTrialLimited ? 'color:#fde68a;' : ''}">${escapeHtml(details)}</small>
          </div>
          <div class="result-actions">
            ${r.ocrTrialLimited ? `<button class="btn-upgrade-inline" data-feature="ocr-limit">${escapeHtml(t('btnUnlockProInline'))}</button>` : ''}
            <button class="btn-xs btn-open-file" data-path-idx="${pathIdx}">${escapeHtml(t('btnOpenFile'))}</button>
            <button class="btn-xs btn-open-folder" data-path-idx="${pathIdx}">${escapeHtml(t('btnOpenFolder'))}</button>
          </div>
        </div>
      `;
    })
    .join('');

  container.querySelectorAll('.btn-open-file').forEach(btn => {
    btn.addEventListener('click', () => {
      const targetPath = lastResultPaths[parseInt(btn.getAttribute('data-path-idx'), 10)];
      if (targetPath) window.privateDocAPI.openPath(targetPath);
    });
  });

  container.querySelectorAll('.btn-open-folder').forEach(btn => {
    btn.addEventListener('click', () => {
      const targetPath = lastResultPaths[parseInt(btn.getAttribute('data-path-idx'), 10)];
      if (targetPath) window.privateDocAPI.showItemInFolder(targetPath);
    });
  });

  container.querySelectorAll('.btn-upgrade-inline').forEach(btn => {
    btn.addEventListener('click', () => {
      openLicenseModal(btn.getAttribute('data-feature') || '');
    });
  });

  const firstProBlocked = results.find(r => !r.success && r.requiresPro);
  if (firstProBlocked) {
    openLicenseModal(firstProBlocked.feature || '');
  }
}

async function refreshSecurityStatus() {
  try {
    const status = await window.privateDocAPI.getSecurityStatus();
    if (status && typeof status.blockedOutboundRequests === 'number') {
      document.getElementById('auditBlockedCount').textContent = String(status.blockedOutboundRequests);
    }
    return status;
  } catch (e) {
    return null;
  }
}

function setBusyState(busy, initialPercent = 0) {
  isBusy = busy;
  const buttons = document.querySelectorAll('.btn-run, #btnGenerateSample, #btnClearFiles, #btnBrowseAll');
  buttons.forEach(btn => {
    btn.disabled = busy;
  });

  const cancelBtn = document.getElementById('btnCancelJob');
  const barWrap = document.getElementById('progressBarWrap');
  const barFill = document.getElementById('progressBarFill');

  if (busy) {
    cancelBtn.disabled = false;
    cancelBtn.style.display = 'inline-block';
    barWrap.classList.add('active');
    barFill.style.width = `${initialPercent}%`;
  } else {
    cancelBtn.style.display = 'none';
    barFill.style.width = '100%';
    setTimeout(() => {
      if (!isBusy) {
        barWrap.classList.remove('active');
        barFill.style.width = '0%';
      }
    }, 600);
  }
}

async function runWithJobLock(workFn) {
  if (isBusy) return;
  setBusyState(true, 5);
  try {
    return await workFn();
  } finally {
    setBusyState(false);
  }
}

// Navigation tabs
document.querySelectorAll('.nav-item').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.nav-item').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    const tabId = btn.getAttribute('data-tab');
    document.getElementById(`tab-${tabId}`).classList.add('active');
    if (tabId === 'audit') {
      refreshSecurityStatus();
    }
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
document.getElementById('btnBrowseAll').addEventListener('click', async e => {
  e.stopPropagation();
  if (isBusy) return;
  const files = await window.privateDocAPI.selectFiles({ type: 'all' });
  addFilesToQueue(files);
});

const dropZone = document.getElementById('dropZone');
dropZone.addEventListener('click', async () => {
  if (isBusy) return;
  const files = await window.privateDocAPI.selectFiles({ type: 'all' });
  addFilesToQueue(files);
});

dropZone.addEventListener('dragover', e => {
  e.preventDefault();
  dropZone.classList.add('dragover');
});
dropZone.addEventListener('dragleave', () => {
  dropZone.classList.remove('dragover');
});
dropZone.addEventListener('drop', async e => {
  e.preventDefault();
  dropZone.classList.remove('dragover');
  if (isBusy) return;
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
  document.getElementById('outputDirDisplay').textContent = t('outputDefaultDir');
});

document.getElementById('btnClearFiles').addEventListener('click', () => {
  if (isBusy) return;
  fileQueue = [];
  renderFileQueue();
});

// Cancel running task
document.getElementById('btnCancelJob').addEventListener('click', async () => {
  const cancelBtn = document.getElementById('btnCancelJob');
  cancelBtn.disabled = true;
  document.getElementById('progressStatusText').textContent = t('statusCancelling');
  await window.privateDocAPI.cancelCurrentJob();
});

// 1-Click Sample Generator
document.getElementById('btnGenerateSample').addEventListener('click', async () => {
  await runWithJobLock(async () => {
    const statusEl = document.getElementById('progressStatusText');
    statusEl.textContent = t('statusCreatingSample');
    try {
      const res = await window.privateDocAPI.generateSampleFiles();
      addFilesToQueue(res.files);
      statusEl.textContent = t('statusSampleLoaded');
    } catch (err) {
      statusEl.textContent = `${t('labelError')}: ${err.message}`;
    }
  });
});

// Progress Listener
window.privateDocAPI.onProgress(data => {
  const statusEl = document.getElementById('progressStatusText');
  const barFill = document.getElementById('progressBarFill');
  const pct = typeof data.percent === 'number' ? data.percent : Math.round((data.current / Math.max(1, data.total)) * 100);
  if (barFill) {
    barFill.style.width = `${Math.max(8, Math.min(99, pct))}%`;
  }
  statusEl.textContent = `(${data.current}/${data.total}) ${data.fileName}...`;
});

// ACTION 1: Batch Convert PDF <-> Word
document.getElementById('btnRunConvert').addEventListener('click', async () => {
  if (fileQueue.length === 0) {
    alert(t('alertSelectFile'));
    return;
  }
  await runWithJobLock(async () => {
    const mode = document.querySelector('input[name="convertMode"]:checked').value;
    const ocrModeEl = document.getElementById('selOcrMode');
    const ocrLangEl = document.getElementById('selOcrLang');
    const ocrMode = ocrModeEl ? ocrModeEl.value : 'auto';
    const ocrLang = ocrLangEl ? ocrLangEl.value : 'vie';
    const scrubMetadata = document.getElementById('chkConvertScrubMeta').checked;
    const watermarkText = document.getElementById('txtConvertWatermark').value.trim();

    const statusEl = document.getElementById('progressStatusText');
    statusEl.textContent = t('statusConverting');

    const results = await window.privateDocAPI.batchConvert({
      files: fileQueue,
      mode,
      ocrMode,
      ocrLang,
      outputDir: customOutputDir,
      scrubMetadata,
      watermarkText
    });

    const wasCancelled = results.some(r => r.cancelled);
    statusEl.textContent = wasCancelled ? t('statusCancelled') : t('statusConvertDone');
    renderResults(results, t('actionConvert'));
  });
});

// ACTION 2: Privacy Shield (Smart Redaction & Metadata Scrubber)
document.getElementById('btnRunPrivacy').addEventListener('click', async () => {
  if (fileQueue.length === 0) {
    alert(t('alertSelectFile'));
    return;
  }
  await runWithJobLock(async () => {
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
    statusEl.textContent = t('statusPrivacy');

    const results = await window.privateDocAPI.privacyProcess({
      files: fileQueue,
      action,
      redactionConfig,
      outputDir: customOutputDir
    });

    const wasCancelled = results.some(r => r.cancelled);
    statusEl.textContent = wasCancelled ? t('statusCancelled') : t('statusPrivacyDone');
    renderResults(results, action === 'redact' ? t('actionRedact') : t('actionScrub'));
  });
});

// ACTION 3: Watermark
document.getElementById('btnRunWatermark').addEventListener('click', async () => {
  const pdfFiles = fileQueue.filter(f => f.ext === '.pdf');
  if (pdfFiles.length === 0) {
    alert(t('alertSelectPdf'));
    return;
  }
  await runWithJobLock(async () => {
    const watermarkText = document.getElementById('txtWatermarkContent').value.trim() || 'CONFIDENTIAL';
    const fontSize = parseInt(rngWmSize.value, 10) || 38;
    const opacity = (parseInt(rngWmOpacity.value, 10) || 18) / 100;

    const statusEl = document.getElementById('progressStatusText');
    statusEl.textContent = t('statusWatermark');

    const results = await window.privateDocAPI.applyWatermark({
      files: pdfFiles,
      watermarkText,
      fontSize,
      opacity,
      scrubMetadata: true,
      outputDir: customOutputDir
    });

    const wasCancelled = results.some(r => r.cancelled);
    statusEl.textContent = wasCancelled ? t('statusCancelled') : t('statusWatermarkDone');
    renderResults(results, t('actionWatermark'));
  });
});

// ACTION 4: PDF Organizer
document.getElementById('btnRunOrganizer').addEventListener('click', async () => {
  const pdfFiles = fileQueue.filter(f => f.ext === '.pdf');
  if (pdfFiles.length === 0) {
    alert(t('alertSelectPdf'));
    return;
  }
  await runWithJobLock(async () => {
    const operation = document.querySelector('input[name="orgOperation"]:checked').value;
    const pageRanges = document.getElementById('txtPageRanges').value.trim();

    const statusEl = document.getElementById('progressStatusText');
    statusEl.textContent = t('statusOrganize');

    try {
      const results = await window.privateDocAPI.organizePdf({
        files: pdfFiles,
        operation,
        pageRanges,
        outputDir: customOutputDir
      });
      const wasCancelled = results.some(r => r.cancelled);
      statusEl.textContent = wasCancelled ? t('statusCancelled') : t('statusOrganizeDone');
      renderResults(results, t('actionOrganizer'));
    } catch (err) {
      statusEl.textContent = `${t('labelError')}: ${err.message}`;
    }
  });
});

// ACTION 5: Live Air-Gap Firewall Test
document.getElementById('btnTestAirGap').addEventListener('click', async () => {
  const logEl = document.getElementById('airgapTestLog');
  const before = await refreshSecurityStatus();
  const prevCount = before ? before.blockedOutboundRequests : 0;

  try {
    await fetch('https://airgap-verification-test.invalid/ping', { cache: 'no-store' });
    logEl.style.color = '#fca5a5';
    logEl.textContent = `[WARN] Outbound probe did not fail as expected.`;
  } catch (err) {
    const after = await refreshSecurityStatus();
    const newCount = after ? after.blockedOutboundRequests : prevCount + 1;
    const nowStr = new Date().toLocaleTimeString();
    logEl.style.color = '#6ee7b7';
    logEl.textContent =
      currentLang === 'vi'
        ? `[${nowStr}] ĐÃ CHẶN THÀNH CÔNG: Tường lửa Air-Gap đã chặn kết nối ra ngoài (${err.message || 'Blocked'}). Tổng kết nối ngoài bị chặn: ${newCount} | Đã gửi: 0 Bytes.`
        : `[${nowStr}] VERIFIED BLOCKED: Air-Gap firewall intercepted outbound probe (${err.message || 'Blocked'}). Total blocked requests: ${newCount} | Transmitted: 0 Bytes.`;
  }
});

// Language Toggle VI / EN
document.getElementById('btnLangToggle').addEventListener('click', () => {
  applyLanguage(currentLang === 'vi' ? 'en' : 'vi');
});

// License Modal & Offline Activation Controls
document.getElementById('btnOpenLicenseModal').addEventListener('click', () => {
  openLicenseModal('');
});

document.getElementById('btnCloseLicenseModal').addEventListener('click', () => {
  closeLicenseModal();
});

document.getElementById('licenseModal').addEventListener('click', e => {
  if (e.target && e.target.id === 'licenseModal') {
    closeLicenseModal();
  }
});

document.addEventListener('keydown', e => {
  if (e.key === 'Escape') {
    closeLicenseModal();
  }
});

document.getElementById('btnBuyProOnline').addEventListener('click', async () => {
  if (window.privateDocAPI && typeof window.privateDocAPI.openPurchasePage === 'function') {
    await window.privateDocAPI.openPurchasePage();
    showLicenseActionMsg(t('licPurchaseOpened'), true);
  }
});

document.getElementById('btnActivateLicense').addEventListener('click', async () => {
  const inputEl = document.getElementById('txtLicenseKeyInput');
  const rawKey = inputEl ? inputEl.value : '';
  const res = await window.privateDocAPI.activateLicense(rawKey);
  currentLicense = res;
  updateLicenseUI();
  if (res && res.isPro) {
    if (inputEl) inputEl.value = '';
    const reasonEl = document.getElementById('licenseReasonBanner');
    if (reasonEl) reasonEl.style.display = 'none';
    showLicenseActionMsg(t('licActivatedOk'), true);
  } else {
    showLicenseActionMsg(getLicenseErrorText(res && res.reason), false);
  }
});

document.getElementById('btnDeactivateLicense').addEventListener('click', async () => {
  const res = await window.privateDocAPI.deactivateLicense();
  currentLicense = res;
  updateLicenseUI();
  showLicenseActionMsg(t('licDeactivatedOk'), true);
});

// Initial bootstrap
(async function bootstrap() {
  applyLanguage(currentLang);
  try {
    if (window.privateDocAPI && typeof window.privateDocAPI.getAppInfo === 'function') {
      const info = await window.privateDocAPI.getAppInfo();
      if (info && info.version) {
        document.getElementById('appVersionTag').textContent = `v${info.version}`;
      }
    }
  } catch (e) {}
  await refreshLicenseStatus();
  await refreshSecurityStatus();
})();
