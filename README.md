# AEL Research 2.5.4 – Học tiếng Anh cùng AI

Bản 2.5.3 là gói đồng bộ gồm frontend tĩnh, backend Google Apps Script, workbook Google Sheets, bộ kiểm thử và hướng dẫn vận hành.

## Thay đổi chính trong 2.5.3
- Bài kiểm tra Entry/Post/Delayed có 12 câu mỗi bài: 3 Vocabulary, 4 Grammar, 3 Listening, 2 Reading.
- Điểm quiz được ghi đủ V/G/L/R; bảng xuất nghiên cứu ánh xạ L/R và tiểu kỹ năng V/G.
- Speaking và Writing vẫn do giáo viên chấm bằng rubric 4 tiêu chí, thang 0–5 mỗi tiêu chí, quy đổi 0–100.
- Nếu nhiều giám khảo chấm cùng một học sinh/kỹ năng/đợt, bảng xuất gộp trung bình để không đếm giám khảo thành người học.
- Xuất dữ liệu nghiên cứu không chứa nội dung hội thoại tự do của AI Coach.
- Dashboard giáo viên hiển thị cả điểm Reading theo đợt.
- Giữ nguyên giới hạn Level 0–3; Level 4–5 chưa được xem là chức năng vận hành.

## Word-to-Dialogue mới trong 2.5.4
- Giáo viên tải `.docx`, PDF có chữ hoặc `.txt`; trình duyệt trích xuất nội dung.
- Gemini tạo hội thoại A/B theo Level 0–3; giáo viên biên tập và duyệt trước khi lưu vào Lessons.
- Cần cấu hình `GEMINI_KEY`; không gửi tài liệu có dữ liệu cá nhân/chưa được phép chia sẻ.
- Hướng dẫn chi tiết: `docs/WORD_TO_DIALOGUE.md`.

## Kiến trúc
- `frontend/`: website tĩnh, triển khai Cloudflare Pages (Output directory = `frontend`).
- `backend/Code.gs`: Google Apps Script gắn với Google Sheet.
- `docs/`: hướng dẫn, từ điển dữ liệu, phụ lục và quy trình.
- `tests/`: kiểm thử máy chủ bằng mock.

## Kiểm thử đã chạy
- `node tests/t1.cjs backend/Code.gs`: 78 kiểm thử nền tảng đạt.
- `node tests/ael25.cjs backend/Code.gs`: 17 kiểm thử AEL 2.5.3 đạt.
- Tổng bản nền: **95 kiểm thử máy chủ đạt**; Word-to-Dialogue: **7 kiểm thử bổ sung đạt**; tổng: **102**.
- Cú pháp backend và các JavaScript frontend/inline script đã được kiểm tra.
- Chưa chạy browser E2E trên site thật và chưa xác minh dịch vụ ngoài bằng tài khoản thật.

## Cài đặt nhanh
Xem `docs/DEPLOYMENT.md` và `docs/GO_LIVE_CHECKLIST.md`. Không dùng chung workbook cũ có dữ liệu thật; tạo một Google Sheet mới từ `docs/AEL2026_Sheet.xlsx`.

## Ranh giới bằng chứng
Các kiểm thử tự động là kiểm thử mô phỏng, không thay thế kiểm thử production. Ba đề 12 câu có cấu trúc song song nhưng chưa được thẩm định độ tương đương/độ tin cậy. Chưa có dữ liệu học sinh thật thì không kết luận hiệu quả học tập hoặc ưu thế thống kê.
