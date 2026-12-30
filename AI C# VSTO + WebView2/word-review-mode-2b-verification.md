# Đợt 2B — Word Review Mode

**Trạng thái PARTIAL.** Ba chế độ rà soát đã có trong Release. Word COM, Word WebView2 độc lập và 9Router thật đã chạy với tài liệu hoặc văn bản giả lập. Pane gắn trong Word đã nạp đúng mục Rà soát. Windows chặn thao tác kích hoạt cửa sổ fixture nên chu trình bấm nút trên pane gắn thật chưa hoàn tất.

## Chức năng đã triển khai

| Chế độ | Hành vi |
|---|---|
| Kiểm tra nhanh | C# xử lý lỗi khoảng trắng, dấu câu, từ lặp, ngoặc, viết hoa, sự nhất quán ngày tháng và quy tắc thân bài. URL, email, mã và biểu thức số được bảo vệ khi áp dụng luật. |
| Kiểm tra thông minh | C# quét trước. Model nhận nhóm đoạn trong phạm vi đã chọn với ID nội bộ và schema phản hồi gọn. Host kiểm tra cụm gốc xuất hiện đúng một lần và loại đề xuất đổi số, ngày, mã hoặc cụm tên đã nhận diện. Cache giữ trong phiên, gắn với nội dung và model. |
| Kiểm tra chuyên sâu | C# đối chiếu đoạn trùng, số tiền bằng chữ, ngày, tên/thuật ngữ, số có cùng nhãn qua đoạn và bảng, tham chiếu Điều/Khoản/Mục. Phát hiện chưa đủ căn cứ hiện dạng cảnh báo hoặc Comment. |
| Phạm vi và thao tác | Vùng chọn, đoạn hiện tại, thân tài liệu, bảng, đầu/chân trang. Có lọc theo loại và trạng thái, đến vị trí, gốc/đề xuất, lý do, bỏ qua, Comment và áp dụng từng mục hoặc nhóm tối đa 30. |
| Quyền ghi và hoàn tác | Xác nhận qua bridge của đúng pane/run. `OfficeWriteSafety` khóa tài liệu và kiểm tra lại đích sau xác nhận. Word COM kiểm tra đoạn, phạm vi, revision và định dạng. Áp dụng bằng Track Changes, có tùy chọn Comment. `TrackRevisions` được khôi phục trong `finally`. Duyệt Accept/Reject revision qua Ribbon Review của Word. |

## Kết quả kiểm thử

| Kiểm thử | Trạng thái và bằng chứng |
|---|---|
| C# và JS | PASS. 501 test C#, 24 test JS, kiểm tra cú pháp `wordReview.js`. Giữ đủ 33 tool qua test hồi quy. C# có test lỗi gieo sẵn, Unicode tiếng Việt, loại đề xuất mơ hồ, JSON sai, đổi dữ kiện, xác nhận, cache và số token trả bởi provider mô phỏng. |
| Word COM Release | PASS. Vùng chọn giới hạn đúng, ghi hai sửa đổi kèm Comment, bảo toàn định dạng ngoài vùng, Undo cả nhóm, từ chối đề xuất chồng lấn, vùng cũ hoặc tài liệu khác, giữ revision có trước, ghi revision ở bảng và đầu trang, từ chối tài liệu được bảo vệ. Ba lần thử ngắn liên tiếp qua sau khi xử lý metadata Comment và font hệ thống do Word tự sinh. |
| WebView2 Release độc lập + Word COM thật | PASS. Quét cục bộ 0 request AI, mở xác nhận, áp dụng Track Changes, Undo. Đủ 185/270/400/590 px và sáng/tối. |
| Pane gắn trong Word | PARTIAL. IL DLL và SHA-256 tài nguyên khớp Release. Đã đọc được mục Rà soát từ cây giao diện Word thật. Bước mở và bấm quét bị chặn với `failed to activate captured window` trong lần đầu và lần kích hoạt lại. |
| 9Router thật | PASS cho kết nối và mẫu kiểm thử nhỏ. Một request dùng mẫu bốn đoạn, sửa đúng **3/3 lỗi chính tả gieo sẵn**, kiểm tra đúng cụm gốc và không đề xuất sửa đoạn đối chứng. Provider trả 241 token đầu vào, 468 đầu ra. Thời gian 13.485 ms. Lần trước khi sửa Unicode trực tiếp trong JSON chỉ phát hiện 1/3 lỗi và dùng 349 token đầu vào. Hai lần chạy chưa đủ để suy ra độ chính xác chung của model. |

### Tài liệu Word thật với số trang xác định

| Trang | Đoạn | Phát hiện theo kỳ vọng | Vị trí đúng | Cảnh báo ngoài kỳ vọng | Thời gian quét COM + C# | Request AI |
|---:|---:|---:|---:|---:|---:|---:|
| 1 | 5 | 3/3 | 3/3 | 0 | 311 ms | 0 |
| 10 | 50 | 39/39 | 39/39 | 0 | 2.120 ms | 0 |
| 50 | 250 | 199/199 | 199/199 | 0 | 10.458 ms | 0 |
| 100 | 500 | 399/399 | 399/399 | 0 | 22.310 ms | 0 |

Test 100 trang cũng đã hủy khi đang đọc COM và dừng trước khi công bố kết quả. Số đo trên dùng mẫu có lỗi xác định, chủ yếu gồm khoảng trắng, viết hoa, đoạn lặp và mâu thuẫn số tiền. Độ trễ nút Dừng trên pane gắn thật chưa được đo.

## File thay đổi

| Phần | File |
|---|---|
| Luật, phiên, bridge | [WordReviewPlan.cs](src/AiOffice.Core/Word/WordReviewPlan.cs), [WebViewBridgeDispatcher.WordReview.cs](src/AiOffice.Core/Bridge/WebViewBridgeDispatcher.WordReview.cs), [WebViewBridgeDispatcher.cs](src/AiOffice.Core/Bridge/WebViewBridgeDispatcher.cs) |
| Word COM | [WordComExecutor.ReviewMode.cs](src/AiOffice.WordAddin/WordComExecutor.ReviewMode.cs), [WordComExecutor.WriteSafety.cs](src/AiOffice.WordAddin/WordComExecutor.WriteSafety.cs), [AiOffice.WordAddin.csproj](src/AiOffice.WordAddin/AiOffice.WordAddin.csproj) |
| Provider và giao diện | [AiModels.cs](src/AiOffice.Core/Gateway/AiModels.cs), [AiGatewayClient.cs](src/AiOffice.Core/Gateway/AiGatewayClient.cs), [wordReview.js](src/AiOffice.UI/wordReview.js), [taskpane.html](src/AiOffice.UI/taskpane.html), [vstoBridge.js](src/AiOffice.UI/vstoBridge.js) |
| Fixture và test | [WordReviewModeTests.cs](tests/AiOffice.Tests/WordReviewModeTests.cs), [Phase1Live.cs](scripts/Phase1Live.cs), [Test-Phase1Live.ps1](scripts/Test-Phase1Live.ps1), [Create-SmartTemplateFixture.py](scripts/Create-SmartTemplateFixture.py), [Start-SmartTemplateDockedFixture.ps1](scripts/Start-SmartTemplateDockedFixture.ps1) |

## Giới hạn nghiệm thu và phát hành

- Các đoạn chứa revision, field, hyperlink, ảnh hoặc Content Control được bảo vệ bằng cách từ chối ghi tại đoạn đó. Cụm có định dạng hỗn hợp cũng bị từ chối. Với văn bản thường, phần sửa nhỏ nhất được ghi bằng Word native.
- Quy tắc hành chính kiểm tra font, cỡ và căn thân bài. Các cảnh báo nhất quán theo nhãn và tham chiếu cần người dùng xác nhận, nhất là khi tài liệu có nhiều đối tượng hoặc trích dẫn văn bản bên ngoài.
- Đợt 2A vẫn giữ PARTIAL. Trước phát hành cần kiểm tra lại trên pane thật các ca đổi nguồn/mẫu sau Preview, khôi phục cấu hình sau khi mở lại Word và Dừng/tiếp tục lô 500 PDF. [Báo cáo Đợt 2A](smart-template-2a-verification.md#8-nghiệm-thu-cuối-trên-release-sau-bản-vá)
- Đăng ký Word thử đã được gỡ, Word/Excel trở lại đăng ký gốc. Bộ cài `1.0.0.35` giữ nguyên SHA-256 `AF3C950CF6BA1F8633215AC0029388A3B1B517BAD9C1EF1BE410482C42CAE91B`. Đợt 3 và đóng gói nằm ngoài lượt này.
