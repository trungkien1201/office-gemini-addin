# Đợt 2A — Excel to Word Smart Template

**Trạng thái PARTIAL.** Luồng xuất thông thường, kiểm thử Word/Excel COM, build Release và hồi quy đã qua. Một số ca biên mới được kiểm chứng bằng COM thật trong bộ kiểm thử WebView2 độc lập.

## 1. Chức năng đã triển khai

| Hạng mục | Triển khai và bằng chứng |
|---|---|
| Nguồn Excel | Chọn workbook theo định danh và PID, chọn sheet, Table hoặc địa chỉ A1, chỉ định hàng tiêu đề và chọn hàng. Đọc theo khối, giữ kiểu ngày/số, định dạng và hệ ngày. COM thật đã kiểm tra Total Row, AutoFilter, hàng ẩn thủ công, ngày hệ 1904 và số điện thoại có số 0 đầu. [ExcelComExecutor.SmartTemplate.cs](src/AiOffice.ExcelAddin/ExcelComExecutor.SmartTemplate.cs#L23) |
| Mẫu Word | Nhận `{{HoTen}}`, `[HoTen]`, `«HoTen»`, `<<HoTen>>`, `MERGEFIELD`, Content Controls và Bookmarks. Bộ test OpenXML kiểm tra tách run, bảng, header/footer và trường không được hỗ trợ. Xuất trên bản sao giữ nguyên các phần của gói DOCX. [WordMailMergeEngine.SmartTemplate.cs](src/AiOffice.Core/Word/WordMailMergeEngine.SmartTemplate.cs#L118) |
| Ánh xạ và định dạng | Ghép tên cột/trường bằng C#, cho sửa thủ công. Test chạy bộ chuyển đổi ngày hành chính, số tiền bằng chữ, chữ hoa/thường/hoa đầu từ, STT `1/01/001`, giá trị mặc định, trường bắt buộc, tiền tố/hậu tố và một cột điền nhiều trường. Gợi ý AI là thao tác riêng có xác nhận. [SmartTemplatePlan.cs](src/AiOffice.Core/Word/SmartTemplatePlan.cs#L68) |
| Cấu hình | Lưu, sửa, sao chép, xóa, nạp lại từ đĩa qua dispatcher mới. Lưu ID trường/cột và quy tắc định dạng, tên tệp. Bridge kiểm tra fingerprint của cấu hình, mẫu và nguồn trước khi xuất. [SmartTemplateStore.cs](src/AiOffice.Core/Config/SmartTemplateStore.cs#L23) |
| Preview và xuất | Chuyển bản ghi, trang trước/sau, chỉ số trang, zoom 50–300%, cửa sổ lớn. Chỉ dựng PDF của bản ghi đang xem và PNG của trang yêu cầu. Xuất DOCX/PDF theo mẫu tên, báo lỗi theo bản ghi, dừng và chạy tiếp phần còn thiếu. Kiểm tra tên trùng tại Preview và khi công bố tệp. [WebViewBridgeDispatcher.SmartTemplate.cs](src/AiOffice.Core/Bridge/WebViewBridgeDispatcher.SmartTemplate.cs#L299) [SmartTemplateExport.cs](src/AiOffice.Core/Word/SmartTemplateExport.cs#L23) |

## 2. Chức năng còn thiếu

Các hạng mục trong phạm vi Đợt 2A đều đã có đường thực thi. Lưu/sửa/sao chép/xóa cấu hình ánh xạ đã qua WebView2 độc lập. Nạp lại cấu hình đã qua kiểm thử bridge với tệp thật và dispatcher mới. Chưa chạy toàn bộ chu trình sau khi khởi động lại Word với pane gắn thật. Việc chạy lại sau khi hủy đang gắn với phiên Preview hiện tại.

## 3. Kết quả end-to-end thực tế

| Ca kiểm thử | Kết quả |
|---|---|
| Hai Add-in Release | Word PID `21492`. Excel ALPHA `28684`, Excel BETA `33428`. DLL từ định danh VSTO thử nghiệm đã đối chiếu IL và tài nguyên native với Release chuẩn. SHA-256 của tài nguyên HTML/CSS/JS khớp theo tệp. |
| Word dock → named pipe → Excel → DOCX/PDF | Chọn `SyntheticData` / `FixtureTable` có 500 hàng, chọn dòng 2 và 3, xem trang riêng từng bản ghi, xuất thành công 2 DOCX và 2 PDF. Mở lại hai DOCX bằng Word COM ở chế độ chỉ đọc. Đối chiếu tên `ALPHA Synthetic 002/003`, số điện thoại `0900000000`, bảng, màu chữ, tiêu đề 14 pt in đậm căn giữa, logo và header/footer. Hai PDF đều có ba trang, chứa logo và giữ font Calibri/Calibri Bold. Bộ đếm HTTP cục bộ đang lắng nghe và ghi nhận 0 request AI. |
| Workbook cùng tên, mất kết nối và kết nối lại | Sau khi đóng Excel ALPHA, nút Xem trước báo nguồn mất kết nối và phiên cũ vẫn bị từ chối sau khi mở lại. `SmartPipe` xác nhận tiến trình ALPHA mới `25228` đọc đúng ALPHA, nguồn BETA đọc đúng BETA, ID gửi chéo và PID đã đóng bị từ chối. `Book1` chưa lưu xuất hiện và đọc được `Sheet1` qua pipe thật. |
| Nguồn hoặc tài liệu thay đổi sau Preview | Word COM thật xác nhận fingerprint phát hiện sửa mẫu chưa lưu và đổi tài liệu. Bộ kiểm thử WebView2 độc lập sử dụng Word/Excel COM thật, nối trực tiếp vào adapter Excel qua bộ điều khiển kiểm thử. Đổi tiêu đề cột, sửa ô nguồn, đổi tài liệu Word và đóng workbook đều được phát hiện. Ba ca xuất với ảnh chụp đã lỗi thời không tạo tệp. |
| Giao diện | Quan sát trực tiếp trên pane Word khi kéo qua khoảng 185, 270, 400, 590 px ở cả sáng/tối. Bộ kiểm thử WebView2 độc lập đo đúng bốn chiều rộng với 43 thẻ ánh xạ, tên dài và danh sách nguồn 500 dòng. |

Tệp giả lập đã đối chiếu nằm ở `C:\Users\Admin\Desktop\Smart2A-Docked-Verified`. Chạy lại trình xác minh bằng `python scripts/Create-SmartTemplateFixture.py . --verify --output C:/Users/Admin/Desktop/Smart2A-Docked-Verified`.

## 4. Benchmark Word COM

Lô thử dùng mẫu một trang và cùng đường xuất PDF của bản Release. Lô 10 bản ghi bao gồm một lần hủy sau bản ghi thứ 3 và tiếp tục. Bộ kiểm thử so cả byte và thời gian sửa của PDF đã thành công trước khi tiếp tục. Nhịp timer WinForms trên STA là bằng chứng vòng thông điệp nhận sự kiện giữa các bản ghi. Chưa đo độ trễ thao tác chuột trên pane trong lô PDF 500 bản ghi.

| Bản ghi | Thành công / lỗi | Tổng | Trung bình | Đỉnh working set theo tiến trình | Nhịp timer STA |
|---:|---:|---:|---:|---:|---:|
| 10 | 10 / 0 | 5,669 giây | 566,9 ms | 158,6 MiB | 165 |
| 100 | 100 / 0 | 45,708 giây | 457,1 ms | 163,9 MiB | 1.274 |
| 500 | 500 / 0 | 228,481 giây | 457,0 ms | 171,2 MiB | 6.055 |

Sau mỗi lô chỉ còn một tài liệu fixture đang mở. Sau đóng fixture, tiến trình Word benchmark thoát bình thường. `scripts/Test-Phase1Live.ps1 -Mode SmartBenchmark` chạy lại phép đo.

## 5. Lỗi đã sửa và file thay đổi

| File | Thay đổi |
|---|---|
| [WordComExecutor.SmartTemplate.cs](src/AiOffice.WordAddin/WordComExecutor.SmartTemplate.cs#L47), [WordMailMergeEngine.SmartTemplate.cs](src/AiOffice.Core/Word/WordMailMergeEngine.SmartTemplate.cs#L34) | Ổn định fingerprint của mẫu chưa lưu. Word sinh `rsid` mới ở mỗi lần chụp. Bỏ các thuộc tính phiên chỉnh sửa đã xác định khỏi phép so sánh và giữ bản sao gốc để xuất. Phép so sánh vẫn phát hiện nội dung hoặc định dạng thay đổi. Gắn định danh với cửa sổ Word và tên tài liệu. |
| [WebViewBridgeDispatcher.SmartTemplate.cs](src/AiOffice.Core/Bridge/WebViewBridgeDispatcher.SmartTemplate.cs#L260), [WindowsPdfPreview.cs](src/AiOffice.VstoCommon/WindowsPdfPreview.cs#L26), [ThisAddIn.cs](src/AiOffice.WordAddin/ThisAddIn.cs#L56) | Thông báo riêng khi đổi tài liệu, sửa mẫu hoặc đổi cấu hình. Truyền số trang và cache PDF/PNG cho bản ghi/trang đang xem. |
| [smartTemplate.js](src/AiOffice.UI/smartTemplate.js#L242), [taskpane.css](src/AiOffice.UI/taskpane.css#L1998) | Thêm lọc tên trường, đặt nút qua bước trước danh sách thẻ, thu gọn giá trị chi tiết và xóa kết quả Preview cũ khi đọc lại nguồn thất bại. |
| [SmartTemplateTests.cs](tests/AiOffice.Tests/SmartTemplateTests.cs#L227), [Phase1Live.cs](scripts/Phase1Live.cs#L99), [Test-Phase1Live.ps1](scripts/Test-Phase1Live.ps1), [Start-SmartTemplateDockedFixture.ps1](scripts/Start-SmartTemplateDockedFixture.ps1), [Create-SmartTemplateFixture.py](scripts/Create-SmartTemplateFixture.py) | Bổ sung dữ liệu giả lập, kiểm tra bảo toàn định dạng, render theo yêu cầu, kiểm tra named pipe, đo PDF COM và kiểm tra phục hồi đăng ký VSTO. |

## 6. Giới hạn còn tồn tại

- Smart Template nhận mẫu `.docx`. Trường có cấu trúc phức tạp như Content Controls khóa/liên kết dữ liệu có cảnh báo và được giữ nguyên.
- Bộ kiểm thử đo kích thước WebView2 chính xác. Số đo trên pane gắn Word thu được bằng kéo thả và quan sát. Phiên dock thành công dùng cùng DLL với Release cuối. Thay đổi JS cuối cùng để xóa Preview cũ đã được chạy trong bộ kiểm thử WebView2 độc lập.
- Xác nhận sau khi hủy lô 10 bản ghi bằng Word COM. Chưa đo thời gian nút Dừng trên pane trong lô 500 bản ghi.
- Lần đầu mở lại hai DOCX bằng harness đã đọc đúng nội dung nhưng lỗi đóng tài liệu trắng ban đầu và để lại một tiến trình Word Automation không cửa sổ. Harness đã được sửa và lần chạy lại thoát mã 0. Tiến trình benchmark thoát bình thường.

## 7. Cổng bàn giao

| Cổng | Trạng thái |
|---|---|
| Build Release Word và Excel; C# 492/492; JS 24/24 | PASS |
| `Test-VstoRelease.ps1` trên cả hai Release, `SmartWordResult`, `SmartWordRevision`, `SmartPipe`, `SmartWebView`, `WebView`, `QuickEdit`, `Regression` | PASS. `Regression` dùng kịch bản model mô phỏng với Excel COM thật. `SmartPipe` kết nối hai Excel Add-in thật. |
| Luồng thông thường trên pane Word, chọn đúng workbook, xuất và đối chiếu tệp | PASS |
| Trọn ma trận các ca biên trên pane Word gắn thật | PARTIAL |
| Phục hồi đăng ký Office và bộ cài | PASS. Hai `LoadBehavior=3` và manifest trỏ lại bộ đã cài. Đăng ký thử nghiệm đã được gỡ. SHA-256 bộ cài `1.0.0.35` vẫn là `AF3C950CF6BA1F8633215AC0029388A3B1B517BAD9C1EF1BE410482C42CAE91B`. |

33 tool và bộ tối ưu Đợt 1.2 đã qua hồi quy. Đợt 2B và đóng gói chưa chạy theo phạm vi được duyệt.

## 8. Nghiệm thu cuối trên Release sau bản vá

| Hạng mục | Trạng thái | Bằng chứng |
|---|---|---|
| Word dock, mẫu 43 trường và Excel 500 dòng | PASS | Đã chọn `FixtureTable` của workbook ALPHA theo PID, kết nối named pipe thật. Pane hiển thị `500 bản ghi được chọn` và `SmartWordFixture.docx · 43 trường` sau khi vá. DLL đối chiếu IL và tài nguyên native, HTML/CSS/JS đối chiếu SHA-256. |
| Giao diện sáng/tối và pane hẹp | PASS | Tái sử dụng lần trực tiếp trước bản vá với bốn cỡ gần 185/270/400/590 px. Smoke WebView2 Release sau bản vá chạy lại với 43 trường và 500 dòng ở đúng bốn cỡ, hai giao diện. |
| Đổi giá trị, tiêu đề Excel hoặc chuyển Word sau Preview | PARTIAL | Đã chạy lại trong WebView2 độc lập với Excel và Word COM thật, cả ba ca đều bị chặn và thư mục đích chưa có file. Chưa xác nhận lại ba ca này từ pane Word gắn trực tiếp. |
| Vòng đời cấu hình trên pane Word | PARTIAL | Đã tạo và lưu `2A Fixture` trên pane thật. File `smart_template_mappings.json` ghi 43 quy tắc, không chứa giá trị tên, số điện thoại thử hoặc giá trị bản ghi đã đối chiếu. Sửa, sao chép, xóa và nạp lại đã qua smoke WebView2/bridge. Phiên Word mới đã mở với cùng cấu hình thử, chưa xác nhận thao tác mở lại cấu hình trong pane thật. |
| Dừng rồi tiếp tục lô 500 PDF từ pane | BLOCKED | Cửa sổ được liệt kê nhưng Windows trả `failed to activate captured window` khi thao tác và khi kích hoạt lại. Chưa đo độ trễ từ cú bấm thật, chưa tạo lô 500 PDF trong lần nghiệm thu này. Test C# làm hủy khi đang tạo PDF đã xác nhận bản ghi hiện tại hoàn tất đủ DOCX/PDF, bản ghi sau vẫn `pending`, thư mục không còn file staging. |

### Đối chiếu nghiệp vụ

| Nghiệp vụ | Kết quả kiểm chứng |
|---|---|
| Số tiền bằng chữ tiếng Việt | PASS. `1005` → `Một nghìn không trăm lẻ năm đồng`, `21` → `Hai mươi mốt đồng`, `-15` → `Âm mười lăm đồng`. Preview Word thật trước đó đã hiện chữ từ cột Amount. |
| Ngày hành chính | PASS. Test chuyển `18/12/2026` → `Ngày 18 tháng 12 năm 2026`. COM đã kiểm tra đọc ngày hệ 1904. |
| STT tự động | PASS. Cùng số thứ tự được xuất dưới dạng `1`, `01` và `001` theo số chữ số cấu hình. |
| Chữ hoa, chữ thường và hoa đầu từ | PASS. Test giữ dấu tiếng Việt khi đổi `đặng văn an`/`ĐẶNG VĂN AN`/`Đặng Văn An`. |
| Tiền tố/hậu tố | PASS. Test giữ khoảng trắng của giá trị gốc khi bọc tiền tố `[` và hậu tố `]`. |
| Một cột vào nhiều trường Word | PASS. Hai trường cùng nhận cột `A` với quy tắc định dạng riêng trong test kế hoạch điền. |
| Trường bắt buộc và giá trị mặc định | PASS. Dùng mặc định khi có cấu hình, báo thiếu trường bắt buộc khi nguồn rỗng và không có mặc định. |
| Lưu và tái sử dụng cấu hình | PARTIAL cho chu trình pane gắn thật. Xem dòng vòng đời cấu hình ở trên. |

### Lỗi và giới hạn

- **Ảnh hưởng kết quả, đã sửa.** Word chèn `lastRenderedPageBreak` vào hai run khiến mẫu đang mở chỉ nhận 41/43 trường. Bộ ghép Smart Template nhận lại đủ 43, giữ dấu ngắt trang chủ động và định dạng của mẫu. `SmartWordRevision` đối chiếu tập ID trường trước/sau khi sửa chưa lưu.
- **Ảnh hưởng thao tác Dừng, đã sửa trong mã và có test C#.** Token trước đây có thể dừng giữa một bản ghi. Giờ vòng xuất chỉ dừng giữa các bản ghi và UI phản hồi ngay khi nhấn Dừng. Độ trễ trên pane 500 PDF vẫn chưa có số đo.
- **Giới hạn được xác nhận.** Resume của lô xuất dùng chính phiên Preview đang mở. Kết quả benchmark trước được giữ làm mốc cho bản trước các sửa đổi về dừng và xử lý trường. Lượt này chạy smoke Word COM 10 PDF phục vụ hồi quy, không lặp benchmark hiệu năng.
- **Cổng kiểm thử sau bản vá.** Release Word và Excel build thành công. C# **493/493**, JS **24/24**. `SmartWordRevision`, `Test-VstoRelease.ps1`, `SmartWebView`, `QuickEdit` và `Regression` đều thoát mã `0`. `Regression` mô phỏng model với Excel COM thật.

Phiên Release mở lại giữ nguyên byte của cấu hình đã lưu. `SmartPipe` trên các tiến trình Excel của phiên này đọc đúng cả ALPHA và BETA, từ chối workbook ID gửi chéo và PID cũ. Thư mục xuất dành cho lượt thử nút Dừng vẫn rỗng. Không có kết quả xuất lô 500 nào được suy ra từ benchmark trước. Kiểm tra sau dọn dẹp cho thấy 0 tiến trình Office thử còn mở, 0 file runtime mới trong thư mục staging, hai đăng ký gốc có `LoadBehavior=3` và hai đăng ký thử đã được gỡ. SHA-256 bộ cài `1.0.0.35` trùng mốc ở mục 7.

Khảo sát kế tiếp có trong [đề xuất kiến trúc Word Review Mode](word-review-mode-2b-architecture.md).
