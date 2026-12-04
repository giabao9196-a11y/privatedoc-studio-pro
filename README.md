# 🛡️ PrivateDoc Studio Pro — 100% Offline PDF ⇄ Word & Privacy Suite

**PrivateDoc Studio Pro** (`v2.2.1`) là phần mềm Desktop (Windows 10/11) chuyên dụng giúp chuyển đổi **PDF ⇄ Word (`.docx`)** hai chiều và xử lý bảo mật tài liệu nhạy cảm **100% Offline trên máy tính cá nhân (Zero-Cloud / Air-Gap Verified)** — dành cho doanh nghiệp, luật sư, kế toán, nhân sự (HR) và cá nhân không muốn tải tài liệu mật lên các công cụ trực tuyến.

📦 **Cài đặt chính thức từ Microsoft Store:** [PrivateDoc Studio Pro trên Microsoft Store (`9PFBNV7WPJJN`)](https://apps.microsoft.com/detail/9PFBNV7WPJJN)

---

## ✨ Tính năng nổi bật (Core Features — v2.2.1)

1. **🔑 Bản Quyền PRO & Kích Hoạt 100% Offline (`v2.2.1`):**
   - Hỗ trợ **Chế độ Miễn Phí (Free)** cho `PDF Text ⇄ Word`, `Gộp/Tách/Nén PDF`, `Xóa Metadata` và **dùng thử tối đa 2 trang PDF Scan OCR**.
   - Hỗ trợ nâng cấp **PRO** bằng **Offline Ed25519 License Key** (`PDSPRO-...`): xác thực hoàn toàn cục bộ không mở kết nối mạng khỏi tường lửa Air-Gap; mở khóa **Ảnh Scan → Word**, **PDF Scan OCR không giới hạn trang**, **Smart Redaction 250 DPI**, và **Security Watermark**.
   - Tích hợp công cụ dòng lệnh tạo mã bản quyền nội bộ `node scripts/keygen.js --email "..." --plan pro-lifetime`.
2. **🔄 Convert Studio & Offline LSTM OCR (`v2.1.0+`):**
   - **PDF Scan sang Word (`.docx`) thế hệ mới (v2.1.0):**
     - **Tiền xử lý 5 tầng (`3.0x DPI`):** Tự động lọc dấu đỏ & bút bi xanh, làm sạch viền đen & lề ghi chú viết tay (Left-Margin White-Gutter Guard), tự căn thẳng trang nghiêng (`±3.2° Auto-Deskew`) và cân bằng tương phản thích ứng.
     - **Table Engine v2 hỗ trợ gộp ô thực (`colSpan` / `rowSpan`):** Khôi phục chuẩn xác biểu mẫu hành chính nhiều cột, tiêu đề gộp nhiều tầng, loại bỏ sạch quầng viền mờ.
     - **Multi-PSM Vietnamese OCR & Chuẩn hóa Unicode:** Tự động chọn chế độ phân đoạn chữ (`PSM 3/6/7/8/11`) tối ưu cho từng ô bảng & đoạn văn, khôi phục email gạch chân và lỗi chính tả hành chính phổ biến.
     - **Bảo toàn chữ ký & con dấu + Dàn trang chuẩn `13pt`:** Nhận diện vùng chữ ký/con dấu (kể cả dấu đỏ lẫn dấu đen) ghép đúng vào cột phải bảng ký tên hành chính Việt Nam.
   - **OCR Tiếng Việt Chuẩn Cao Cấp (`tessdata_best` LSTM) & Song ngữ Offline (`vie`, `vie+eng`, `eng`):** Tự động nhận diện trang PDF Scan / Ảnh chụp (`.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`) hoàn toàn Offline.
   - **Word (`.docx`) sang PDF:** Render PDF trực tiếp qua `docx-preview` & Chromium nội bộ, tự động nhận diện khổ dọc/khổ ngang (`Landscape`) và căn chuẩn Quốc hiệu/Tiêu ngữ hành chính Việt Nam, không cần cài Microsoft Office.
2. **🕵️‍♂️ Privacy Shield (True Permanent Redaction & Metadata Scrubber):**
   - **True Permanent Redaction:** Tự động quét CCCD/CMND, SĐT, Email, Số tài khoản và từ khóa mật:
     - Trên **PDF**: Che chính xác theo cụm từ và **flatten trang bị che thành ảnh 250 DPI** để **hủy vĩnh viễn lớp chữ ẩn bên dưới** (không thể Ctrl+A / Ctrl+C khôi phục).
     - Trên **Word (`.docx`)**: Quét xuyên các thẻ run `<w:r><w:t>` bị tách chữ trong `document.xml`, `header*.xml`, `footer*.xml`, `comments.xml` và xóa luôn metadata ẩn.
   - **Metadata Scrubber:** Xóa sạch Author, Creator, LastModifiedBy, Company, Revision History.
3. **🛡️ Security Watermark:**
   - Đóng dấu chéo Tiếng Việt Unicode (`TÀI LIỆU MẬT`, `CẤM SAO CHÉP`, `BẢN DỰ THẢO`, `CHỈ DÙNG NỘI BỘ`) tự động căn giữa và co giãn theo kích thước trang PDF.
4. **✂️ PDF Organizer:**
   - **Merge PDF:** Gộp nhiều file PDF thành một tài liệu duy nhất.
   - **Split PDF:** Trích xuất trang theo khoảng tùy chọn (VD: `1-3, 5`).
   - **Compress & Optimize PDF:** Làm sạch Object Stream và giảm dung lượng file PDF.
5. **🔒 Air-Gap Firewall Enforced & Live Audit:**
   - Tích hợp tường lửa cấp phiên (`webRequest.onBeforeRequest`) chặn 100% kết nối `HTTP/HTTPS` ra ngoài Internet kèm nút kiểm thử trực tiếp ngay trong ứng dụng.
6. **🌐 Giao diện Song Ngữ 100% (`Tiếng Việt / English`):**
   - Tự động nhận diện ngôn ngữ hệ điều hành, hỗ trợ chuyển đổi tức thì, thanh tiến độ & nút Hủy tác vụ.

---

## 🚀 Cài đặt & Chạy từ mã nguồn (Development)

```bash
# 1. Cài đặt thư viện
npm install

# 2. Chạy kiểm thử tự động các tính năng lõi
npm test

# 3. Mở ứng dụng Desktop
npm start
```

---

## 📦 Đóng gói Bộ cài đặt Windows (`.exe` Setup), Portable (`.exe`) & Microsoft Store (`.appx`)

```bash
# Tạo bộ Icon & Tile Assets chuẩn Microsoft Store
node scripts/generateStoreAssets.js

# Xuất bộ cài đặt chuẩn Windows NSIS Setup (.exe)
npm run dist:setup

# Xuất file .exe Portable chạy độc lập không cần cài đặt
npm run dist:exe

# Xuất file .appx để đăng lên Microsoft Partner Center
npm run dist:store
```

---

## 📂 Cấu trúc thư mục

```text
PrivateDocStudio/
├── build/
│   ├── icon.ico
│   ├── icon.png
│   └── appx/                  # Bộ Tile Logos chuẩn Microsoft Store
├── scripts/
│   └── generateStoreAssets.js # Script tạo icon & assets tự động
├── src/
│   ├── main.js                # Electron Main Process & Air-Gap Firewall
│   ├── preload.js             # ContextBridge IPC bảo mật
│   ├── engine/
│   │   └── docEngine.js       # Lõi xử lý PDF <-> Word, True Redaction, Scrubber, Organizer
│   ├── tessdata/              # Bộ AI OCR Tiếng Việt & Tiếng Anh Offline (tessdata_best)
│   └── ui/
│       ├── index.html         # Giao diện Windows 11 Fluent UI (Song ngữ VI/EN)
│       ├── styles.css         # Thiết kế Dark Mode hiện đại
│       └── app.js             # Điều khiển tương tác & Kiểm thử Air-Gap
├── test/
│   └── verifyEngine.js        # Bộ kiểm thử tự động
└── package.json               # Cấu hình dự án & Microsoft Store AppX
```
