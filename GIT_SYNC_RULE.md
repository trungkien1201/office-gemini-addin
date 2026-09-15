# QUY TẮC ĐỒNG BỘ GIT (BẮT BUỘC CHO DỰ ÁN NÀY)

Theo yêu cầu của người dùng:
"Cứ sửa gì ở dự án này đều đưa lên git push origin main cho tôi nhé".

## Quy trình bắt buộc sau mỗi lần sửa đổi:
1. Chạy cổng kiểm thử bắt buộc (`npm run lint:teacher` và `npm run test:teacher` đạt 100% PASS).
2. Chạy `git add .`
3. Chạy `git commit -m "<type(scope): mô tả rõ nội dung sửa>"`
4. Chạy `git push origin main`
5. Kiểm tra trạng thái đồng bộ với GitHub / GitHub Desktop.

Quy tắc này có hiệu lực vĩnh viễn trong dự án này cho tất cả các phase từ Phase 1 đến Phase 9.
