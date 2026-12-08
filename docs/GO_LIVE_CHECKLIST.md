# Checklist trước khi vận hành AEL Research 2.5.4

## A. Chuẩn bị kỹ thuật
- [ ] Tạo Google Sheet staging mới từ workbook 2.5.4.
- [ ] Kiểm tra 30+ sheet quản trị/vận hành và tiêu đề cột không bị đổi.
- [ ] Dán đúng `backend/Code.gs` ael-2.5.4.
- [ ] Đặt `TEACHER_KEY`; đặt `DIARY_KEY` nếu dùng nhật ký.
- [ ] Chỉ đặt `GEMINI_KEY` nếu sử dụng Gemini; không ghi khóa vào workbook.
- [ ] Deploy Apps Script Web App và cập nhật `frontend/js/config.js`.
- [ ] Deploy frontend lên Cloudflare Pages.
- [ ] Xác nhận `doGet` trả về `ver: ael-2.5.4`.

## B. Kiểm thử theo vai trò
- [ ] Giáo viên đăng nhập dashboard bằng TEACHER_KEY.
- [ ] Tạo tài khoản staging riêng cho TN1, TN2 và DC.
- [ ] Xác minh TN1 có đề xuất/AI Coach; TN2 có lộ trình cố định; DC không có chức năng can thiệp.
- [ ] Học sinh hoàn thành bài xếp Level 12 câu.
- [ ] Mở và làm thử bài pre/post/late: 12 câu, có 2 câu Reading.
- [ ] Xác minh câu trả lời đúng không bị gửi về trình duyệt trước khi nộp.
- [ ] Thử Speaking và Writing; nhập điểm rubric theo đúng đợt.
- [ ] Kiểm tra điểm 0–100 và xử lý hai giám khảo.
- [ ] Nhập bài học/bài tập Word/PDF; preview trước khi import.
- [ ] Cấu hình GEMINI_KEY và thử Word-to-Dialogue bằng tài liệu mẫu đã ẩn danh; rà soát, sửa và duyệt trước khi lưu.
- [ ] Xác minh bài hội thoại được lưu vào Lessons và học sinh staging đúng Level xem/nghe được.
- [ ] Thử nhật ký điện tử bằng mục TEST, không dùng mục thử làm nhật ký nghiên cứu chính thức.
- [ ] Thử Canva/Drive attach bằng video không chứa hình/giọng học sinh.

## C. Kiểm tra dữ liệu
- [ ] Xuất AEL_*; xác minh AEL_AssessmentResults có L/S/R/W và V/G.
- [ ] Xác minh Speaking/Writing có một dòng trung bình theo học sinh/đợt nếu có nhiều giám khảo.
- [ ] Xác minh AEL_AIInteractions không có nội dung chat tự do.
- [ ] Xác minh DEMO bị loại mặc định.
- [ ] Kiểm tra bản sao lưu và quyền truy cập sheet.

## D. Điều kiện bắt đầu nghiên cứu thật
- [ ] Có phê duyệt/ý kiến chuyên môn cần thiết theo hướng dẫn cuộc thi và quy định áp dụng.
- [ ] Có thông tin cung cấp và đồng thuận phù hợp của phụ huynh/người giám hộ và học sinh chưa thành niên.
- [ ] Có phương án bảo vệ mã ghép định danh tách khỏi dữ liệu nghiên cứu.
- [ ] Có lịch chấm Speaking/Writing và hướng dẫn giám khảo.
- [ ] Có quy trình xử lý sự cố, rút lui và xóa/ẩn dữ liệu theo yêu cầu.
- [ ] Ghi rõ phiên bản phần mềm, ngày bắt đầu, và chỉ thu dữ liệu sau khi các điều kiện trên hoàn tất.

**Không tick hoàn thành nếu chưa có minh chứng. Không dùng dữ liệu DEMO làm dữ liệu nghiên cứu.**
