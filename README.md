# 🛡️ PrivateDoc Studio Pro — 100% Offline PDF ⇄ Word & Privacy Suite

**PrivateDoc Studio Pro** là phần mềm Desktop (Windows 10/11) chuyên dụng giúp chuyển đổi **PDF ⇄ Word (`.docx`)** hai chiều và xử lý bảo mật tài liệu nhạy cảm **100% Offline trên máy tính cá nhân (Zero-Cloud / Air-Gap Verified)** — dành cho doanh nghiệp, luật sư, kế toán, nhân sự (HR) và cá nhân không muốn tải tài liệu mật lên các công cụ trực tuyến.

---

## ✨ Tính năng nổi bật (Core Features)

1. **🔄 Convert Studio (Chuyển đổi PDF ⇄ Word 2 chiều hàng loạt):**
   - **PDF sang Word (`.docx`):** Tái tạo tiêu đề (`Heading 1`, `Heading 2`), đoạn văn, bảng biểu nhiều cột (`Table`) và giữ nguyên bảng mã Tiếng Việt Unicode.
   - **Word (`.docx`) sang PDF:** Render PDF chuẩn A4 sắc nét trực tiếp bằng nhân Chromium nội bộ, không yêu cầu máy người dùng phải cài đặt sẵn Microsoft Office.
2. **🕵️‍♂️ Privacy Shield (Lá chắn bảo mật tài liệu mật):**
   - **Smart Redactor:** Tự động quét bằng Regex Offline và **bôi đen vĩnh viễn** Số CCCD/CMND (9 & 12 số), Số điện thoại, Email, Số thẻ/Tài khoản ngân hàng hoặc các từ khóa tùy chỉnh (mức lương, giá trị hợp đồng) trên cả file PDF và Word.
   - **Metadata Scrubber:** Xóa sạch thông tin ẩn trong file (Author, Creator, LastModifiedBy, Company, Revision History).
3. **🛡️ Security Watermark:**
   - Đóng dấu chéo bảo mật (`CONFIDENTIAL - TÀI LIỆU MẬT`, `DO NOT COPY`, `DRAFT`, `INTERNAL USE ONLY`) hàng loạt lên mọi trang PDF với cỡ chữ và độ mờ tùy chỉnh.
4. **✂️ PDF Organizer:**
   - **Merge PDF:** Gộp nhiều file PDF thành một tài liệu duy nhất.
   - **Split PDF:** Trích xuất trang theo khoảng tùy chọn (VD: `1-3, 5`).
   - **Compress & Optimize PDF:** Làm sạch Object Stream và giảm dung lượng file PDF.
5. **🔒 Air-Gap Firewall Enforced:**
   - Tích hợp tường lửa cấp phiên (`webRequest.onBeforeRequest`) chặn 100% kết nối `HTTP/HTTPS` ra ngoài Internet.
6. **🌐 Giao diện Song Ngữ (Tiếng Việt / English):**
   - Thiết kế theo phong cách Windows 11 Fluent Dark UI, chuyển đổi ngôn ngữ tức thì với 1 cú click.

---

## 🚀 Cài đặt & Chạy từ mã nguồn (Development)

```bash
# 1. Cài đặt thư viện
npm install

# 2. Chạy kiểm thử tự động 7 tính năng lõi
npm test

# 3. Mở ứng dụng Desktop
npm start
```

---

## 📦 Đóng gói Microsoft Store (`.appx`) & Bản Portable (`.exe`)

```bash
# Tạo bộ Icon & Tile Assets chuẩn Microsoft Store
node scripts/generateStoreAssets.js

# Xuất file .appx để đăng lên Microsoft Partner Center
npm run dist:store

# Xuất file .exe Portable chạy độc lập không cần cài đặt
npm run dist:exe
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
│   │   └── docEngine.js       # Lõi xử lý PDF <-> Word, Redaction, Scrubber, Organizer
│   └── ui/
│       ├── index.html         # Giao diện Windows 11 Fluent UI
│       ├── styles.css         # Thiết kế Dark Mode hiện đại
│       └── app.js             # Điều khiển tương tác & Đa ngôn ngữ VI/EN
├── test/
│   └── verifyEngine.js        # Bộ kiểm thử tự động 7 tính năng lõi
└── package.json               # Cấu hình dự án & Microsoft Store AppX
```
