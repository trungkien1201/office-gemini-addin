# Khảo sát Đợt 2B — Word Review Mode

**Phương án đề xuất** mở một mục Rà soát trong pane Word. Quét chỉ đọc để lập danh sách đề xuất. Người dùng xem trước từng vị trí và quyết định mục nào được ghi thành Track Changes hoặc Comment. Phần khảo sát này giữ 33 tool hiện có.

## 1. Hạ tầng đang có

| Thành phần | Tái sử dụng và khoảng trống |
|---|---|
| Đọc Word | `CaptureAgentSelectionAsync` khóa tài liệu và vùng chọn. `InspectDocumentRangeAsync` đọc đoạn, bảng và cấu trúc Word. Bổ sung địa chỉ chi tiết đến đoạn, ô, story và vị trí ký tự, cùng dấu vân tay của đúng đoạn được quét. [WordComExecutor.cs](src/AiOffice.WordAddin/WordComExecutor.cs#L86) [InspectDocumentRangeAsync](src/AiOffice.WordAddin/WordComExecutor.cs#L466) |
| Comments và revisions | COM hiện có `listComments`, `addComment`, `getTrackChanges`, `setTrackChanges`, `resolveRevision`. `resolveRevision` dùng chỉ số hiện thời và có nhánh xử lý toàn bộ khi thiếu chỉ số. Review Mode cần tham chiếu chắc chắn đến revision của từng đề xuất và khóa lại trước khi áp dụng quyết định. Một đề xuất sửa câu có thể sinh cặp revision xóa/chèn. [WordComExecutor.cs](src/AiOffice.WordAddin/WordComExecutor.cs#L1942) [OfficeAgentTools.cs](src/AiOffice.Core/Agent/OfficeAgentTools.cs#L2670) |
| Đích ghi và hoàn tác | Tái sử dụng mô hình xác nhận, lần kiểm tra cuối trên STA, `CheckWordWritable` và `ExecuteWithUndo`. Đường Undo hiện tại chủ động hạn chế khi bật Track Changes. Gắn mỗi thao tác Review với nhóm chỉnh sửa Word đã xác minh trước khi hiện Undo của Add-in. [OfficeWriteSafety.cs](src/AiOffice.Core/Agent/OfficeWriteSafety.cs#L53) [WordComExecutor.WriteSafety.cs](src/AiOffice.WordAddin/WordComExecutor.WriteSafety.cs#L104) [WordComExecutor.cs](src/AiOffice.WordAddin/WordComExecutor.cs#L5697) |
| Định dạng và thể thức | `WordLayoutReadback` và đọc COM đã có thông tin căn chỉnh, kiểu chữ, đoạn, bảng và thiết lập trang. Bộ dựng hành chính phục vụ soạn mới. Review cần bộ luật đọc để chỉ đúng mục sai, đối chiếu theo loại văn bản và phiên bản quy tắc. [WordLayoutReadback.cs](src/AiOffice.Core/Word/WordLayoutReadback.cs#L11) [OfficeChatPrompts.cs](src/AiOffice.Core/Agent/OfficeChatPrompts.cs#L25) |
| Pane, cancellation và ngân sách | Tái sử dụng bridge theo pane/run, xác nhận native, control thu gọn và cách hiển thị Preview. Dùng `AiRequestBudget` làm trần request. Gọi trực tiếp gateway cho các đoạn thật sự cần AI với schema kết quả gọn. [WebViewBridgeDispatcher.cs](src/AiOffice.Core/Bridge/WebViewBridgeDispatcher.cs#L132) [AiRequestBudget.cs](src/AiOffice.Core/Gateway/AiRequestBudget.cs#L20) [officePresets.js](src/AiOffice.UI/officePresets.js#L159) |

## 2. Luồng xử lý đề xuất

1. **Chọn phạm vi.** Vùng chọn, mục hiện tại hoặc toàn tài liệu. Host lấy danh sách đoạn, ô bảng, tiêu đề, section và thuộc tính cần kiểm tra. Mỗi đoạn mang `documentKey`, `story`, vị trí, văn bản gốc và fingerprint. Giữ dấu đoạn, ô gộp, field, link và vùng bảo vệ ở dạng đánh dấu để phân biệt vùng có thể ghi.
2. **Chạy luật C# trước.** Quét dấu câu, khoảng trắng, viết hoa, từ điển và danh sách ngoại lệ. Tìm đoạn lặp theo văn bản đã chuẩn hóa và bỏ các mẫu lặp có chủ đích như header. Trích ngày, số tiền, tỷ lệ, đơn vị, mã hồ sơ và vị trí. Chỉ nêu mâu thuẫn khi các giá trị cùng chỉ một đối tượng hoặc cùng tham gia một phép tính. Luật thể thức đối chiếu thuộc tính Word với bộ quy tắc theo loại văn bản, có thông báo bỏ qua phần chưa đủ thông tin.
3. **Gọi AI theo đoạn khi cần.** Dùng cho chính tả phụ thuộc ngữ cảnh và văn phong hành chính. Chia theo heading hoặc nhóm đoạn gần nhau, bỏ đoạn đã đủ kết luận bằng luật. Mỗi yêu cầu mang đoạn cần xét, phần lân cận ngắn và ID đoạn. Kết quả gồm `blockId`, `original`, `replacement`, `reason`, `kind`. Host xác minh câu gốc xuất hiện đúng một lần trong block, loại đề xuất chồng lấn hoặc tự đổi số/ngày/tên. Với tài liệu dài, quét mâu thuẫn xuyên mục bằng bảng sự kiện cục bộ, gọi AI chỉ với cặp đoạn cần giải nghĩa. Theo dõi token do provider trả về, cả phần nội dung lẫn schema.
4. **Hiển thị và áp dụng từng mục.** Pane có lọc theo chính tả, văn phong, trùng lặp, mâu thuẫn và thể thức. Mỗi thẻ có vị trí, câu trước/sau, lý do, nút đến đoạn, **Chấp nhận**, **Từ chối**. Chấp nhận một đề xuất trong pane có thể ghi bản sửa dưới Track Changes và thêm Comment theo tùy chọn. Từ chối đề xuất chưa ghi chỉ cập nhật phiên. Với revision đã ghi, nút duyệt chỉ khả dụng khi định danh nhóm revision còn khớp. Cảnh báo trùng/mâu thuẫn ưu tiên Comment và vị trí dẫn chứng.
5. **Ghi đúng đoạn.** Trong cùng lần gọi STA, kiểm lại tài liệu, story, đoạn, văn bản gốc và các revision tồn tại. Bật Track Changes trong phạm vi giao dịch nếu cần rồi trả lại trạng thái ban đầu trong `finally`. Sửa cụm chữ nhỏ nhất, giữ run style, hyperlink, field, cấu trúc bảng và dấu kết đoạn. Nếu đề xuất đi qua vùng format không thể giữ chắc chắn, chỉ hiển thị hoặc thêm Comment vào phạm vi hợp lệ. Mỗi giao dịch có một `UndoRecord` và đọc lại kết quả.

## 3. Kế hoạch triển khai

| Đợt nhỏ | Phạm vi | Tiêu chí nghiệm thu |
|---|---|---|
| 2B.1 | Quét chỉ đọc, chính tả, văn phong, so sánh trước/sau, bộ chọn phạm vi và điều hướng tới đoạn. Dự kiến thêm `WordReviewPlan.cs`, `WebViewBridgeDispatcher.WordReview.cs`, `wordReview.js` và mở rộng đọc Word COM. | Test cú pháp tiếng Việt và tên riêng, không tự đổi số/ngày. Quét dừng được theo run. Không ghi file khi tạo đề xuất. |
| 2B.2 | Ghi bản sửa cục bộ ở chế độ Track Changes, Comment, chấp nhận/từ chối mỗi đề xuất. Dự kiến thêm `WordComExecutor.ReviewMode.cs`; dùng chung `OfficeWriteSafety`, Undo và bridge hiện có. | Word COM thật với revision có trước, đề xuất sinh hai revision, Comment trùng vị trí, thay tài liệu hoặc sửa tay giữa Preview/Apply, Protected View, ReadOnly, lỗi giữa ghi và hủy. Hash phần ngoài vùng hoặc đọc OpenXML đối chiếu style/hyperlink trước/sau. |
| 2B.3 | Quét trùng lặp, mâu thuẫn số liệu/ngày tháng, thể thức hành chính và ngân sách tài liệu dài. Dự kiến thêm luật C# riêng và tái sử dụng readback. | Fixture có header lặp hợp lệ, ngày khác nhau của hai đối tượng, lệch đơn vị, số khớp và không khớp, nhiều section. So sánh token nội dung, số lượt gọi và độ chính xác với bản quét toàn tài liệu trên cùng fixture khi đến giai đoạn triển khai. |

## 4. Các điểm phải chốt khi triển khai

- **Thể thức.** Gắn bộ quy tắc với căn cứ, phiên bản và loại văn bản. Hiển thị điều kiện áp dụng, đặc biệt cho mẫu nội bộ, phụ lục, bảng và văn bản có nhiều section. Tách lỗi chắc chắn với mục cần người dùng xem lại.
- **Revision và Undo.** Chỉ nhận/loại nhóm revision của đề xuất được xác minh. Việc sửa tay, đổi cửa sổ, chèn đoạn trên hoặc xử lý revision trong Ribbon có thể làm vị trí hay chỉ số thay đổi. Khi không định danh chắc chắn, yêu cầu quét lại hoặc chuyển mục về chỉ xem.
- **Quyền riêng tư.** Giữ văn bản đang rà soát trong bộ nhớ phiên, gửi đúng đoạn đã chọn khi dùng AI, tránh log nội dung và không lưu nhận xét hoặc đề xuất vào cấu hình. Nội dung chỉ đi vào tài liệu qua thao tác ghi được người dùng duyệt.
