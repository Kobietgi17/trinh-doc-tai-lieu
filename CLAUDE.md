# Trình đọc tài liệu

Web app tĩnh (PWA) mở và sửa Word/Excel, đọc PowerPoint/PDF. Không có bước build, không có package.json: Vercel phục vụ thẳng thư mục gốc (Framework Preset: Other, để trống Build Command và Output Directory).

## File
- `index.html`: khung giao diện và CSS. `app.js`: danh sách file, giao diện, lưu, tìm, PDF, text.
- `sheet.js`: mô hình Excel, vá trực tiếp XML trong .xlsx để giữ nguyên phần không sửa. `calc.js`: bộ tính công thức (@libraz/formulon, `formulas.wasm`).
- `word.js`: mô hình .docx, ghi thẳng vào word/document.xml. `slides.js`: đọc slide (@extend-ai/react-pptx, `slides.wasm`).
- `ai.js`: khung Claude và các hàm thao tác file. `pwa.js`: cài đặt, nhận file từ hệ điều hành, phím tắt iPad, khóa API của người dùng.
- `sw.js`: chạy khi mất mạng. `manifest.webmanifest`: loại file đăng ký. `vercel.json`: CSP. `lib/`: thư viện bên ngoài, không sửa.

## Quy tắc
- Sau mỗi thay đổi, chạy `node tools/bump.mjs` rồi mới commit. Bỏ qua bước này thì máy đã cài vẫn dùng bản cũ.
- Không đưa khóa API vào mã nguồn. Khóa do người dùng nhập, chỉ lưu trong trình duyệt của họ.
- Giữ hành vi: mở file là toàn màn hình; chạm 1 lần hiện thanh công cụ, chạm lần nữa ẩn; tự ẩn sau 7 giây không dùng.
- Bảng màu cố định: xám thép #524F53, đỏ #D2051E chỉ dùng cho điểm nhấn, các tông be xám, chữ Arial.
- Chữ giao diện bằng tiếng Việt.
- SUMPRODUCT với cột của Table bị bộ tính trả sai; `toEng`/`fromEng` trong `calc.js` xử lý việc này, đừng bỏ.
- Không ghi `localhost` hay địa chỉ cụ thể vào mã; dùng đường dẫn tương đối.

## Chạy thử
`npx serve .` rồi mở địa chỉ localhost bằng Chrome.

## Kiểm thử
`node tools/test/chay.mjs`: sửa và lưu Excel/Word trên giao diện thật, đối chiếu file lưu ra với bản gốc và với LibreOffice, mở PowerPoint khi mất mạng. Chạy sau khi đổi `sheet.js`, `calc.js`, `word.js`, `slides.js`, `app.js` hoặc `sw.js`.
Thêm file vào `lib/@extend-ai` thì thêm cả vào `SLIDES` trong `sw.js`.
