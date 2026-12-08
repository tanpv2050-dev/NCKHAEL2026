# Từ điển dữ liệu AEL Research 2.5.3

## Sheet vận hành
- `Students(id, cls, grp, created, pinhash, salt)`: mã nghiên cứu, lớp, nhóm nội bộ, thời điểm tạo, PIN hash và salt. Không xuất hash/salt trong bảng nghiên cứu.
- `Events(ts, id, cls, grp, type, item, value, extra, ver)`: sự kiện học tập, kiểm tra, tiến độ, tương tác và phiên bản.
- `Items(ts, id, grp, item, skill, level, ok, mode, score, ans)`: kết quả từng câu. `quiz:*` là dữ liệu đánh giá; luyện tập thường không trộn với quiz.
- `Speaking(ts, rater, id, round, pron, flu, vocab, task, total, note)`: rubric Nói, bốn tiêu chí 0–5; `total` quy đổi 0–100.
- `WritingScores(ts, rater, id, round, task, vocab, gram, coh, total, note)`: rubric Viết, bốn tiêu chí 0–5; `total` quy đổi 0–100.
- `Writing`: bài viết học sinh và phản hồi hỗ trợ; nội dung tự do chỉ truy cập trong phạm vi cần thiết.
- `AI_Log`: nhật ký vận hành AI Coach; email/số điện thoại được lọc trước khi lưu, nhưng không thể bảo đảm tự động nhận diện mọi tên riêng. Giới hạn quyền truy cập và không nhập dữ liệu định danh.
- `Recs`: lịch sử đề xuất thích ứng, kỹ năng, điểm, lý do, phiên bản thuật toán và nguồn.
- `Diary`: nhật ký nghiên cứu 15 cột, ghi nối tiếp và chuỗi băm.
- `VideoJobs` (11 cột) và `VideoAssets` (8 cột): theo dõi tác vụ và video MP4 gắn với bài học.

## Bài đánh giá
Ba form `pre`, `post`, `late` có cùng cấu trúc 12 câu:
- Vocabulary (V): 3 câu.
- Grammar (G): 4 câu.
- Listening (L): 3 câu.
- Reading (R): 2 câu.

Speaking (S) và Writing (W) được giáo viên chấm riêng theo rubric. Mỗi tiêu chí 0–5; tổng bốn tiêu chí nhân 5 để đưa về thang 0–100. Nên có hai giám khảo độc lập và thống nhất quy trình chấm trước khi thu thập dữ liệu. Các form hiện có cùng cấu trúc nhưng **chưa được thẩm định psychometric** về độ tương đương, độ khó hoặc độ tin cậy.

## Bảng xuất nghiên cứu
- `AEL_Students(ResearchCode, Class, ResearchGroup, CreatedAt)`: TN1→EXP-ADAPTIVE, TN2→CTRL-FIXED, DC→CTRL-NORMAL.
- `AEL_AssessmentResults(ResultID, ResearchCode, AssessmentType, SkillCode, NormalizedScore, RaterID, VerifiedByTeacher, SubmittedAt)`: SkillCode L/S/R/W là bốn kỹ năng chính; V/G là tiểu kỹ năng. Speaking/Writing có nhiều giám khảo sẽ được gộp điểm trung bình theo người học và đợt; `RaterID` ghi các mã giám khảo.
- `AEL_AIRecommendations`: khuyến nghị có giải thích, mức Level và phiên bản thuật toán.
- `AEL_AIInteractions`: chỉ xuất nhóm/role, cờ giáo viên và trạng thái tương tác; không xuất prompt hoặc phản hồi tự do.
- `AEL_LearningProgress`: số buổi, Level và phút nói.

Nhóm DEMO bị loại mặc định khỏi bảng xuất; chỉ bật xuất DEMO khi kiểm thử và tuyệt đối không trộn với dữ liệu học sinh thật.

## Giới hạn
`MAX_LEVEL = 3`; học liệu tích hợp hiện có Level 0–3. V/G là tiểu kỹ năng, không được diễn giải thành kỹ năng Reading. Hồ sơ kỹ năng và trọng số đề xuất là mô hình ứng viên, chưa hiệu chuẩn theo dữ liệu nghiên cứu.
