# CUSC-OFFICE v1.0 beta

**CUSC-OFFICE** là bộ ứng dụng văn phòng hợp nhất (Word · Excel · PowerPoint) được xây dựng trên nền tảng mã nguồn **OnlyOffice** (`web-apps`, `sdkjs`, `document-formats`) kết hợp triết lý xử lý trực tiếp tại máy của **LibreOffice**, cùng giao diện và quy trình thao tác chuẩn **Microsoft Office 2024**.

## 1. Điểm cải tiến so với OnlyOffice DocumentServer gốc

- **Cắt giảm toàn bộ service nền nặng nề**: Loại bỏ hoàn toàn PostgreSQL, RabbitMQ, Redis, Nginx, SpellChecker Daemon, Metrics Daemon và 11 plugin dư thừa (`youtube`, `zotero`, `mendeley`, `ocr`, `photoeditor`, ...).
- **Hạn chế RAM & CPU**:
  - `cusc-bridge/server.js`: Cầu nối local Node.js đơn tiến trình (`--max-old-space-size=256`, RSS thực tế ~30–40 MB) thay thế toàn bộ cụm `server` của OnlyOffice.
  - `cusc-desktop/`: Khung ứng dụng Windows dùng **Tauri v2 + Edge WebView2** (không đóng gói nhân Chromium 200MB), sẵn sàng biên dịch cho macOS, Android, iOS ở giai đoạn sau.
- **Chuẩn Microsoft Office 2024**:
  - Giao diện Fluent/Mica sáng (`#F3F3F3` shell, `#185ABD` Word, `#107C41` Excel, `#C43E1C` PowerPoint).
  - Thứ tự tab Ribbon chuẩn Office 2024 (`File | Home | Insert | Draw | Design | Layout | References | Review | View` cho Word; `File | Home | Insert | Page Layout | Formulas | Data | Review | View` cho Excel; `File | Home | Insert | Draw | Design | Transitions | Animations | Slide Show | Review | View` cho PowerPoint).
  - Bổ sung theme `office2024-light.json` vào `web-apps/apps/common/main/resources/themes/`.

## 2. Cấu trúc thư mục

- `cusc-app/` — Ứng dụng hợp nhất CUSC-OFFICE (React + TypeScript + Vite) hỗ trợ mở/lưu `.docx`, `.xlsx`, `.pptx` và xuất PDF trực tiếp.
- `cusc-bridge/` — Local file & static server siêu nhẹ, giới hạn bộ nhớ.
- `cusc-desktop/` — Cấu hình Tauri v2 (Rust) cho Windows Desktop (MSI/NSIS).
- `cusc-config/` — Bảng ánh xạ Ribbon & cấu hình chuẩn Office 2024.
- `web-apps/`, `sdkjs/`, `document-formats/` — Mã nguồn lõi tham chiếu từ OnlyOffice (đã tách lịch sử Git độc lập).

## 3. Hướng dẫn chạy trên Windows

```powershell
# 1. Cài đặt & build giao diện CUSC-OFFICE
cd cusc-app
npm install
npm run build

# 2. Chạy ứng dụng siêu nhẹ với cusc-bridge (tốn < 40MB RAM backend)
npm run start:bridge
# Sau đó mở trình duyệt tại http://127.0.0.1:4178
```

Hoặc chạy chế độ phát triển (`npm run dev` trên cổng `5173`).
