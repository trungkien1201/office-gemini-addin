using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using AiOffice.Core.Excel;
using AiOffice.Core.Host;
using AiOffice.Core.Schema;
using AiOffice.Core.Word;

namespace AiOffice.Core.Agent
{
    public sealed class AgentConfirmationRequest
    {
        internal bool IsDocumentEdit { get; set; }
        internal bool RequiresExplicitConfirmation { get; set; }
        public string ActionType { get; set; } = string.Empty;
        public string Host { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public string Warning { get; set; } = string.Empty;
        public string? PreviewText { get; set; }
    }

    public sealed class AgentExecutionOptions
    {
        public bool OptimizeTools { get; set; } = true;
        public bool HasExternalExcelContext { get; set; }
        public bool AllowExcelAutoApply { get; set; } = true;
        public string Host { get; set; } = "excel";
        public string? UserGoal { get; set; }
        public AgentSelection? Selection { get; set; }
        public Func<CancellationToken, Task<string>>? ReadActiveDocumentKey { get; set; }
        internal string? SortCheckpointFingerprint { get; set; }
        internal HashSet<string> ApprovedExcelSourceIds { get; } = new HashSet<string>(StringComparer.Ordinal);
        public bool DryRun { get; set; }
        public bool RequireConfirmation { get; set; }
        public bool? Confirmed { get; set; }
        public Func<AgentConfirmationRequest, Task<bool>>? RequestUserConfirmation { get; set; }
        public Func<string, CancellationToken, Task<string?>>? RenderMermaidToPngAsync { get; set; }
        internal Func<string, CancellationToken, Task<AiWebLookupResponse>>? LookupWebAsync { get; set; }
        public IWordHostAdapter? WordAdapter { get; set; }
        public IExcelHostAdapter? ExcelAdapter { get; set; }
        internal ExcelFillSnapshot? ExcelFillTarget { get; set; }
        internal HashSet<string> ExcelFillNotes { get; } = new HashSet<string>(StringComparer.Ordinal);
        public IOpenOfficeDocuments? OpenOfficeDocuments { get; set; }
        internal HashSet<(string App, int ProcessId, string Id)> ApprovedOfficeSources { get; } =
            new HashSet<(string App, int ProcessId, string Id)>();
        public IVbaHostAdapter? VbaAdapter { get; set; }
    }

    /// <summary>
    /// Tool schemas and dispatcher connecting AI tool_calls directly to native Word/Excel COM adapters.
    /// </summary>
    public static class OfficeAgentTools
    {
        private static readonly string ToolsSchemaJson = @"[
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""web_lookup"",
              ""description"": ""Tra cứu web theo yêu cầu. Gửi câu hỏi cần tra cứu, dùng nội dung trả về làm dữ liệu tham khảo và trích các URL trong sources."",
              ""parameters"": { ""type"": ""object"", ""properties"": { ""query"": { ""type"": ""string"" } }, ""required"": [""query""] }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""list_open_office_documents"",
              ""description"": ""Liệt kê các file Word hoặc Excel đang mở, gồm các tiến trình Office khác có add-in. Dùng cho yêu cầu đọc chéo giữa Excel và Word."",
              ""parameters"": { ""type"": ""object"", ""properties"": {
                ""app"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] }
              }, ""required"": [""app""] }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""read_open_office_document"",
              ""description"": ""Đọc file nguồn theo App, ProcessId và Id do list_open_office_documents trả về. Excel: bỏ sheetName để liệt kê sheet. Word: mặc định đọc đoạn, dùng tableIndex để đọc ô trong một bảng. startItem/itemCount là phân trang Word."",
              ""parameters"": { ""type"": ""object"", ""properties"": {
                ""app"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                ""processId"": { ""type"": ""integer"" }, ""documentId"": { ""type"": ""string"" },
                ""sheetName"": { ""type"": ""string"" }, ""address"": { ""type"": ""string"" },
                ""startRow"": { ""type"": ""integer"" }, ""rowCount"": { ""type"": ""integer"" },
                ""startColumn"": { ""type"": ""integer"" }, ""columnCount"": { ""type"": ""integer"" },
                ""startItem"": { ""type"": ""integer"" }, ""itemCount"": { ""type"": ""integer"" },
                ""tableIndex"": { ""type"": ""integer"" }
              }, ""required"": [""app"", ""processId"", ""documentId""] }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""list_open_excel_workbooks"",
              ""description"": ""Liệt kê tên và ID các workbook đang mở trong cùng phiên Excel. Dùng khi người dùng hỏi hoặc yêu cầu xử lý nhiều file đang mở."",
              ""parameters"": { ""type"": ""object"", ""properties"": {} }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""read_open_excel_workbook"",
              ""description"": ""Đọc một workbook từ danh sách đang mở, không chuyển cửa sổ. Bỏ sheetName để lấy tên các sheet. Dùng phân trang khi đọc bảng lớn."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""workbookId"": { ""type"": ""string"" },
                  ""sheetName"": { ""type"": ""string"" },
                  ""targetAddress"": { ""type"": ""string"" },
                  ""startRow"": { ""type"": ""integer"" }, ""rowCount"": { ""type"": ""integer"" },
                  ""startCol"": { ""type"": ""integer"" }, ""colCount"": { ""type"": ""integer"" }
                },
                ""required"": [""workbookId""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""reconcile_excel_tables"",
              ""description"": ""Đối chiếu khóa và tổng của hai bảng, chỉ đọc. Dùng workbookId từ list_open_excel_workbooks để chọn workbook khác, mặc định workbook hiện tại. Chọn Excel Table hoặc sheet và vùng có hàng tiêu đề. Kết quả tối đa 100 ví dụ mỗi nhóm."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""left"": { ""type"": ""object"", ""properties"": {
                    ""workbookId"": { ""type"": ""string"" },
                    ""sheetName"": { ""type"": ""string"" }, ""address"": { ""type"": ""string"" },
                    ""tableName"": { ""type"": ""string"" }, ""keyColumn"": { ""type"": ""string"" },
                    ""amountColumn"": { ""type"": ""string"" }
                  }, ""required"": [""keyColumn""] },
                  ""right"": { ""type"": ""object"", ""properties"": {
                    ""workbookId"": { ""type"": ""string"" },
                    ""sheetName"": { ""type"": ""string"" }, ""address"": { ""type"": ""string"" },
                    ""tableName"": { ""type"": ""string"" }, ""keyColumn"": { ""type"": ""string"" },
                    ""amountColumn"": { ""type"": ""string"" }
                  }, ""required"": [""keyColumn""] }
                },
                ""required"": [""left"", ""right""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""scan_workspace"",
              ""description"": ""Quét và phân tích cấu trúc tài liệu hiện tại (Excel: sheet, cột, kiểu dữ liệu, lỗi công thức; Word: đoạn văn bản và bảng biểu)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""sampleRows"": { ""type"": ""number"", ""description"": ""Số dòng mẫu cho mỗi cột Excel (mặc định 5)."" }
                },
                ""required"": [""host""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""inspect_range"",
              ""description"": ""Đọc chi tiết giá trị, công thức và mã lỗi của một phạm vi ô trong Excel hoặc vùng chọn, đoạn văn phân trang, bảng biểu và Header/Footer trong Word."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""sheetName"": { ""type"": ""string"" },
                  ""targetAddress"": { ""type"": ""string"" },
                  ""startRow"": { ""type"": ""integer"", ""description"": ""Excel: chỉ số dòng bắt đầu đọc (tính từ 1, mặc định 1)."" },
                  ""rowCount"": { ""type"": ""integer"", ""description"": ""Excel: số dòng tối đa mỗi lần đọc (mặc định 100)."" },
                  ""startCol"": { ""type"": ""integer"", ""description"": ""Excel: chỉ số cột bắt đầu đọc (tính từ 1, mặc định 1)."" },
                  ""colCount"": { ""type"": ""integer"", ""description"": ""Excel: số cột tối đa mỗi lần đọc (mặc định 40)."" },
                  ""includeMetadata"": { ""type"": ""boolean"", ""description"": ""Excel: đọc kèm danh sách Tables, Charts, PivotTables, Shapes, AutoFilter, FreezePanes (mặc định false)."" },
                  ""compactFormulas"": { ""type"": ""boolean"", ""description"": ""Excel: tự động rút gọn công thức lặp lại theo cột để tiết kiệm token (mặc định true)."" },
                  ""startParagraph"": { ""type"": ""integer"", ""description"": ""Word: chỉ số đoạn bắt đầu đọc (tính từ 1, mặc định 1)."" },
                  ""paragraphCount"": { ""type"": ""integer"", ""description"": ""Word: số đoạn tối đa mỗi lần đọc (mặc định 50)."" },
                  ""tableIndex"": { ""type"": ""integer"", ""description"": ""Word: chỉ số bảng cụ thể cần đọc (tính từ 1)."" },
                  ""includeTables"": { ""type"": ""boolean"", ""description"": ""Word: đọc kèm dữ liệu các bảng biểu (mặc định false)."" },
                  ""includeHeadersFooters"": { ""type"": ""boolean"", ""description"": ""Word: đọc kèm nội dung Header/Footer các section (mặc định false)."" },
                  ""includeShapes"": { ""type"": ""boolean"", ""description"": ""Word: đọc kèm danh sách, tọa độ, kích thước và văn bản của các Shape có sẵn (mặc định false)."" }
                },
                ""required"": [""host""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""write_range_data"",
              ""description"": ""Ghi ma trận 2D vào ô Excel HOẶC cập nhật văn bản Word (rebuild_formatted_document, replaceDocument, replaceSelection, insertAfterSelection, replaceExactMatch)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""sheetName"": { ""type"": ""string"" },
                  ""targetAddress"": { ""type"": ""string"" },
                  ""values"": { ""type"": ""array"", ""items"": { ""type"": ""array"", ""items"": { ""type"": ""string"" } } },
                  ""text"": { ""type"": ""string"" },
                  ""mode"": { ""type"": ""string"", ""enum"": [""rebuild_formatted_document"", ""replaceDocument"", ""replaceSelection"", ""insertAfterSelection"", ""replaceExactMatch""] },
                  ""blocks"": { ""type"": ""array"", ""items"": { ""type"": ""object"" } },
                  ""findText"": { ""type"": ""string"" }
                },
                ""required"": [""host""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""rebuild_formatted_document"",
              ""description"": ""Dựng lại toàn bộ văn bản hành chính Word chuẩn A4 Nghị định 30/2020/NĐ-CP bằng OpenXML (.docx) giữ nguyên 100% nội dung gốc."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""blocks"": { ""type"": ""array"", ""items"": { ""type"": ""object"" } },
                  ""text"": { ""type"": ""string"" }
                }
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""insert_formatted_word"",
              ""description"": ""Chèn nội dung OpenXML giàu định dạng trong một thao tác. cursor và end giữ nội dung cũ. Chỉ dùng replaceDocument khi yêu cầu thay toàn bộ. Block title/header_table dùng cho văn bản hành chính; heading/paragraph/list/table/rule dùng cho mọi tài liệu."",
              ""parameters"": {
                ""type"": ""object"",
                ""required"": [""blocks""],
                ""properties"": {
                  ""placement"": {""type"": ""string"", ""enum"": [""cursor"", ""end"", ""replaceDocument""]},
                  ""profile"": {""type"": ""string"", ""enum"": [""general"", ""administrative""]},
                  ""blocks"": {
                    ""type"": ""array"",
                    ""items"": {""type"": ""object"", ""description"": ""type=heading (level 1–6), paragraph, list (numbered, items là chuỗi hoặc listItems là mảng runs), table (borders, columnWidths: trọng số, headerFill: RGB, rows: mảng hàng gồm ô text/runs/align/colSpan/rowSpan; bỏ ô do rowSpan chiếm), rule, header_table (agency/documentNumber/quocHieu/tieuNgu/forceTwoColumns), title, subtitle, date_line. Đoạn dùng text hoặc runs [{text,bold,italic,underline,letterCase:upper/lower,fontSizePt}], align, firstLinePt, spaceBeforePt, spaceAfterPt."",
                      ""required"": [""type""], ""properties"": {
                        ""type"": {""type"": ""string""}, ""text"": {""type"": ""string""}, ""level"": {""type"": ""integer""},
                        ""align"": {""type"": ""string"", ""enum"": [""left"", ""center"", ""right"", ""justify""]},
                        ""fontSizePt"": {""type"": ""number""}, ""firstLinePt"": {""type"": ""number""},
                        ""spaceBeforePt"": {""type"": ""number""}, ""spaceAfterPt"": {""type"": ""number""},
                        ""runs"": {""type"": ""array"", ""items"": {""type"": ""object"", ""required"": [""text""], ""properties"": {
                            ""text"": {""type"": ""string""}, ""bold"": {""type"": ""boolean""}, ""italic"": {""type"": ""boolean""},
                            ""underline"": {""type"": ""boolean""}, ""letterCase"": {""type"": ""string""}, ""fontSizePt"": {""type"": ""number""}
                        }}},
                        ""numbered"": {""type"": ""boolean""}, ""items"": {""type"": ""array"", ""items"": {""type"": ""string""}},
                        ""listItems"": {""type"": ""array"", ""items"": {""type"": ""array"", ""items"": {""type"": ""object""}}},
                        ""borders"": {""type"": ""boolean""}, ""headerFill"": {""type"": ""string""},
                        ""columnWidths"": {""type"": ""array"", ""items"": {""type"": ""integer""}},
                        ""rows"": {""type"": ""array"", ""items"": {""type"": ""array"", ""items"": {""type"": ""object"", ""properties"": {
                            ""text"": {""type"": ""string""}, ""runs"": {""type"": ""array"", ""items"": {""type"": ""object""}},
                            ""align"": {""type"": ""string""}, ""colSpan"": {""type"": ""integer""}, ""rowSpan"": {""type"": ""integer""}
                        }}}},
                        ""agency"": {""type"": ""array"", ""items"": {""type"": ""string""}},
                        ""documentNumber"": {""type"": ""string""}, ""quocHieu"": {""type"": ""string""}, ""tieuNgu"": {""type"": ""string""},
                        ""forceTwoColumns"": {""type"": ""boolean""}
                      }}
                  }
                }
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""apply_formula_plan"",
              ""description"": ""Áp dụng hoặc sửa công thức Excel tương thích Office 2019 (bắt đầu bằng '=', dùng R1C1 hoặc A1)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""sheetName"": { ""type"": ""string"" },
                  ""targetAddress"": { ""type"": ""string"" },
                  ""formula"": { ""type"": ""string"" },
                  ""isNewColumn"": { ""type"": ""boolean"" },
                  ""headerTitle"": { ""type"": ""string"" },
                  ""overwriteMode"": { ""type"": ""string"", ""enum"": [""all"", ""emptyOnly"", ""errorsOnly""] }
                },
                ""required"": [""sheetName"", ""targetAddress"", ""formula""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""apply_styling"",
              ""description"": ""Chuẩn hóa font chữ, cỡ chữ, in đậm/nghiêng, màu chữ, màu nền, căn lề cho Word hoặc Excel."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""scope"": { ""type"": ""string"", ""enum"": [""document"", ""usedRange"", ""selection""] },
                  ""sheetName"": { ""type"": ""string"", ""description"": ""Excel: tên sheet cần định dạng (mặc định sheet đang mở)."" },
                  ""fontName"": { ""type"": ""string"" },
                  ""fontSize"": { ""type"": ""number"" },
                  ""bold"": { ""type"": ""boolean"" },
                  ""italic"": { ""type"": ""boolean"" },
                  ""fontColor"": { ""type"": ""string"" },
                  ""fillColor"": { ""type"": ""string"" },
                  ""targetAddress"": { ""type"": ""string"" },
                  ""align"": { ""type"": ""string"", ""enum"": [""left"", ""center"", ""right"", ""justify""] },
                  ""cleanSpaces"": { ""type"": ""boolean"" },
                  ""numberFormat"": { ""type"": ""string"", ""description"": ""Excel: định dạng số/ngày/tiền tệ (ví dụ: #,##0, 0.00%, dd/mm/yyyy)."" },
                  ""horizontalAlign"": { ""type"": ""string"", ""enum"": [""left"", ""center"", ""right"", ""justify""], ""description"": ""Excel: căn ngang chi tiết."" },
                  ""verticalAlign"": { ""type"": ""string"", ""enum"": [""top"", ""middle"", ""center"", ""bottom""], ""description"": ""Excel: căn dọc (top, middle/center, bottom)."" },
                  ""wrapText"": { ""type"": ""boolean"", ""description"": ""Excel: tự động xuống dòng trong ô."" },
                  ""columnWidth"": { ""type"": ""number"", ""description"": ""Excel: độ rộng cột hoặc -1 để AutoFit."" },
                  ""rowHeight"": { ""type"": ""number"", ""description"": ""Excel: chiều cao dòng (point)."" },
                  ""borderStyle"": { ""type"": ""string"", ""enum"": [""thin"", ""medium"", ""thick"", ""double"", ""none""], ""description"": ""Excel: kiểu viền ô."" },
                  ""merge"": { ""type"": ""boolean"", ""description"": ""Excel: gộp ô trong targetAddress."" },
                  ""unmerge"": { ""type"": ""boolean"", ""description"": ""Excel: tách ô đã gộp trong targetAddress."" },
                  ""conditionalFormatType"": { ""type"": ""string"", ""enum"": [""greaterThan"", ""lessThan"", ""equal"", ""between"", ""textContains"", ""duplicateValues"", ""top10"", ""colorScale"", ""dataBar"", ""clear""], ""description"": ""Excel: loại định dạng có điều kiện."" },
                  ""conditionalFormula1"": { ""type"": ""string"", ""description"": ""Excel: giá trị/công thức điều kiện 1."" },
                  ""conditionalFormula2"": { ""type"": ""string"", ""description"": ""Excel: giá trị/công thức điều kiện 2 (dùng cho between)."" },
                  ""conditionalFillColor"": { ""type"": ""string"", ""description"": ""Excel: màu nền HEX khi thỏa điều kiện."" },
                  ""conditionalFontColor"": { ""type"": ""string"", ""description"": ""Excel: màu chữ HEX khi thỏa điều kiện."" }
                },
                ""required"": [""host""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""manage_structure"",
              ""description"": ""Tạo bảng biểu (createTable), tạo/đổi tên sheet (createSheet, renameSheet), dropdown validation (setDataValidation), sơ đồ quy trình (insertProcessDiagram, insertMermaidDiagram), chèn ảnh (insertImage) và chèn section .docx (insertDocxSection)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""actionType"": { ""type"": ""string"", ""enum"": [""createTable"", ""createSheet"", ""renameSheet"", ""setDataValidation"", ""autoFilter"", ""freezePanes"", ""insertProcessDiagram"", ""insertMermaidDiagram"", ""insertImage"", ""insertDocxSection""] },
                  ""headers"": { ""type"": ""array"", ""items"": { ""type"": ""string"" } },
                  ""rows"": { ""type"": ""array"", ""items"": { ""type"": ""array"", ""items"": { ""anyOf"": [{ ""type"": ""string"" }, { ""type"": ""number"" }, { ""type"": ""boolean"" }, { ""type"": ""null"" }] } } },
                  ""tableName"": { ""type"": ""string"" },
                  ""tableTitle"": { ""type"": ""string"" },
                  ""sheetName"": { ""type"": ""string"" },
                  ""newSheetName"": { ""type"": ""string"" },
                  ""targetAddress"": { ""type"": ""string"" },
                  ""validationSource"": { ""type"": ""string"" },
                  ""enable"": { ""type"": ""boolean"", ""description"": ""Excel (autoFilter, freezePanes): bật (true) hoặc tắt (false)."" },
                  ""freezeRow"": { ""type"": ""integer"", ""description"": ""Excel (freezePanes): số dòng cố định từ trên xuống."" },
                  ""freezeCol"": { ""type"": ""integer"", ""description"": ""Excel (freezePanes): số cột cố định từ trái sang."" },
                  ""targetCell"": { ""type"": ""string"", ""description"": ""Excel (insertImage, insertMermaidDiagram): ô neo ảnh (ví dụ: F2)."" },
                  ""leftCm"": { ""type"": ""number"", ""description"": ""Excel (insertImage, insertMermaidDiagram): khoảng cách trái (cm)."" },
                  ""topCm"": { ""type"": ""number"", ""description"": ""Excel (insertImage, insertMermaidDiagram): khoảng cách trên (cm)."" },
                  ""diagramTitle"": { ""type"": ""string"" },
                  ""diagramSteps"": { ""type"": ""array"", ""items"": { ""type"": ""object"" } },
                  ""mermaidCode"": { ""type"": ""string"" },
                  ""insertIntoDocument"": { ""type"": ""boolean"", ""description"": ""Word (insertMermaidDiagram): tự render PNG và chèn trực tiếp vào tài liệu Word (mặc định true khi host='word')."" },
                  ""imageBase64"": { ""type"": ""string"", ""description"": ""Word (insertImage): chuỗi Base64 hoặc data URI của hình ảnh."" },
                  ""base64Image"": { ""type"": ""string"", ""description"": ""Bí danh của imageBase64."" },
                  ""imagePath"": { ""type"": ""string"", ""description"": ""Word (insertImage): đường dẫn file ảnh (.png, .jpg, .jpeg, .bmp, .gif) để chèn vào tài liệu."" },
                  ""altTextTitle"": { ""type"": ""string"", ""description"": ""Word (insertImage): Alt Text cho hình ảnh."" },
                  ""widthCm"": { ""type"": ""number"", ""description"": ""Word (insertImage, insertMermaidDiagram): chiều rộng ảnh (cm)."" },
                  ""heightCm"": { ""type"": ""number"", ""description"": ""Word (insertImage, insertMermaidDiagram): chiều cao ảnh (cm)."" },
                  ""lockAspectRatio"": { ""type"": ""boolean"", ""description"": ""Word (insertImage): giữ nguyên tỷ lệ khung hình (mặc định true)."" },
                  ""align"": { ""type"": ""string"", ""enum"": [""left"", ""center"", ""right"", ""justify""], ""description"": ""Word (insertImage): căn lề ảnh."" },
                  ""wrapType"": { ""type"": ""string"", ""enum"": [""inline"", ""square"", ""tight"", ""behind"", ""inFront"", ""topAndBottom""], ""description"": ""Word (insertImage): kiểu bao văn bản (mặc định inline)."" },
                  ""paragraphIndex"": { ""type"": ""integer"", ""description"": ""Word (insertImage, insertMermaidDiagram): chỉ số đoạn (tính từ 1) nơi chèn ảnh."" },
                  ""base64Docx"": { ""type"": ""string"", ""description"": ""Word (insertDocxSection): chuỗi Base64 của file .docx cần chèn."" },
                  ""base64"": { ""type"": ""string"", ""description"": ""Bí danh của base64Docx."" },
                  ""filePath"": { ""type"": ""string"", ""description"": ""Word (insertDocxSection): đường dẫn file .docx/.doc/.rtf cần chèn."" },
                  ""insertLocation"": { ""type"": ""string"", ""enum"": [""Start"", ""End""], ""description"": ""Word (insertDocxSection): vị trí chèn Start hoặc End."" },
                  ""dividerType"": { ""type"": ""string"", ""description"": ""Word (insertDocxSection): kiểu phân cách (none, line, stars...)."" },
                  ""addPageBreak"": { ""type"": ""boolean"", ""description"": ""Word (insertDocxSection): ngắt trang trước khi chèn."" },
                  ""dayHeader"": { ""type"": ""string"", ""description"": ""Word (insertDocxSection): tiêu đề chèn trước section."" },
                  ""insertSignatureOnly"": { ""type"": ""boolean"", ""description"": ""Word (insertDocxSection): chỉ chèn phần chữ ký/header."" },
                  ""fontName"": { ""type"": ""string"", ""description"": ""Font chữ cho tiêu đề chèn thêm."" },
                  ""fontSize"": { ""type"": ""number"", ""description"": ""Cỡ chữ cho tiêu đề chèn thêm."" }
                },
                ""required"": [""actionType""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""edit_word_paragraphs"",
              ""description"": ""Đọc, thay thế, chèn trước/sau hoặc xóa cục bộ từng đoạn văn bản trong Word theo chỉ số đoạn (tính từ 1), giữ nguyên bảng biểu và các phần khác."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""read"", ""replace"", ""insertBefore"", ""insertAfter"", ""delete""] },
                  ""paragraphIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số đoạn bắt đầu (tính từ 1)."" },
                  ""endParagraphIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số đoạn kết thúc (tùy chọn khi đọc hoặc xóa nhiều đoạn)."" },
                  ""text"": { ""type"": ""string"", ""description"": ""Nội dung văn bản mới (dùng cho replace, insertBefore, insertAfter)."" },
                  ""styleName"": { ""type"": ""string"", ""description"": ""Tên Style Word cần áp dụng (ví dụ: Normal, Heading 1, Heading 2)."" },
                  ""align"": { ""type"": ""string"", ""enum"": [""left"", ""center"", ""right"", ""justify""] }
                },
                ""required"": [""action"", ""paragraphIndex""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""edit_word_table"",
              ""description"": ""Đọc hoặc chỉnh sửa cục bộ bảng biểu trong Word. Dùng read hoặc inspect_range(tableIndex) để xem cells gồm row, startColumn, columnSpan và verticalMerge. Với deleteColumn, truyền column theo lưới hoặc columnText là nhãn ô, ví dụ sáng/chiều cho một cột chứa cả hai nhãn."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""read"", ""setCell"", ""setRow"", ""addRow"", ""deleteRow"", ""addColumn"", ""deleteColumn"", ""mergeCells"", ""splitCell"", ""formatTable"", ""sortRows""] },
                  ""sortUnit"": { ""type"": ""string"", ""enum"": [""contents"", ""rows"", ""groups""], ""description"": ""sortRows: chuyển nội dung cột đã chọn, nguyên hàng hoặc nguyên nhóm liên kết bởi ô gộp dọc. Chỉ dùng với row/endRow chỉ dải hàng dữ liệu và column chỉ cột khóa.""},
                  ""sortDirection"": { ""type"": ""string"", ""enum"": [""asc"", ""desc""] },
                  ""sortKeyType"": { ""type"": ""string"", ""enum"": [""text"", ""number"", ""isoDate""] },
                  ""sortColumns"": { ""type"": ""array"", ""items"": { ""type"": ""integer"" }, ""description"": ""Các số cột logic chứa nội dung sẽ chuyển cùng nhau trong chế độ contents."" },
                  ""sortOrder"": { ""type"": ""array"", ""items"": { ""type"": ""integer"" }, ""description"": ""Thứ tự mong muốn của các hàng hoặc hàng đầu nhóm theo chỉ số gốc, dùng thay khóa và chiều khi người dùng đã nêu thứ tự."" },
                  ""columnText"": { ""type"": ""string"", ""description"": ""Nhãn ô của một cột cần xóa. Dùng dấu / để yêu cầu nhiều nhãn nằm cùng cột, ví dụ sáng/chiều. Nếu chỉ rõ column và columnText, hai giá trị phải chỉ cùng một cột."" },
                  ""tableIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số bảng trong tài liệu (tính từ 1)."" },
                  ""row"": { ""type"": ""integer"", ""description"": ""Chỉ số hàng (tính từ 1)."" },
                  ""column"": { ""type"": ""integer"", ""description"": ""Chỉ số cột (tính từ 1)."" },
                  ""endRow"": { ""type"": ""integer"" },
                  ""endColumn"": { ""type"": ""integer"" },
                  ""splitRows"": { ""type"": ""integer"" },
                  ""splitColumns"": { ""type"": ""integer"" },
                  ""text"": { ""type"": ""string"" },
                  ""rowValues"": { ""type"": ""array"", ""items"": { ""type"": ""string"" } },
                  ""columnWidthCm"": { ""type"": ""number"" },
                  ""align"": { ""type"": ""string"", ""enum"": [""left"", ""center"", ""right"", ""justify""] },
                  ""borders"": { ""type"": ""boolean"" },
                  ""shadingHex"": { ""type"": ""string"" },
                  ""bold"": { ""type"": ""boolean"" },
                  ""headerRow"": { ""type"": ""boolean"" }
                },
                ""required"": [""action"", ""tableIndex""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""format_word_layout"",
              ""description"": ""Định dạng bố cục trang và cấu trúc Word: border (đọc, đặt hoặc xóa viền trang, đoạn, bảng, ô hoặc đường viền hình), pageSetup (khổ giấy, hướng, lề), setHeaderFooter (Header/Footer + số trang), insertBreak, applyStyle, applyList, insertHyperlink, addBookmark, insertOrUpdateToc."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""border"", ""pageSetup"", ""setHeaderFooter"", ""insertBreak"", ""applyStyle"", ""applyList"", ""insertHyperlink"", ""addBookmark"", ""insertOrUpdateToc""] },
                  ""sectionIndex"": { ""type"": ""integer"" },
                  ""border"": {
                    ""type"": ""object"",
                    ""description"": ""Dùng khi action=border. sectionIndex và paragraphIndex/endParagraphIndex ở cấp ngoài. Chỉ gửi thuộc tính cần đổi. Chỉ dùng viền trang cho khung trang."",
                    ""properties"": {
                      ""target"": { ""type"": ""string"", ""enum"": [""page"", ""paragraph"", ""table"", ""cell"", ""shape""] },
                      ""operation"": { ""type"": ""string"", ""enum"": [""read"", ""apply"", ""remove""] },
                      ""edges"": { ""type"": ""array"", ""items"": { ""type"": ""string"", ""enum"": [""top"", ""bottom"", ""left"", ""right"", ""horizontal"", ""vertical"", ""diagonalDown"", ""diagonalUp""] }, ""description"": ""Mặc định bốn cạnh ngoài. Khi xóa viền bảng bên trong, chỉ định horizontal/vertical. Không dùng cho shape."" },
                      ""scope"": { ""type"": ""string"", ""enum"": [""document"", ""section"", ""firstPage"", ""allExceptFirstPage""] },
                      ""tableIndex"": { ""type"": ""integer"", ""description"": ""Số thứ tự từ 1. Nếu bỏ trống, dùng bảng tại vùng chọn."" },
                      ""row"": { ""type"": ""integer"" },
                      ""column"": { ""type"": ""integer"" },
                      ""shapeIndex"": { ""type"": ""integer"", ""description"": ""Số thứ tự shape nổi, từ 1. Nếu bỏ trống, dùng hình đang chọn."" },
                      ""style"": { ""type"": ""string"", ""description"": ""single/double hoặc tên WdLineStyle (shape dùng MsoLineStyle như msoLineThickThin)."" },
                      ""dashStyle"": { ""type"": ""string"", ""description"": ""Riêng shape: tên MsoLineDashStyle, ví dụ msoLineDash."" },
                      ""color"": { ""type"": ""string"", ""description"": ""#RRGGBB hoặc automatic đối với viền Word."" },
                      ""widthPt"": { ""type"": ""number"" },
                      ""distanceTopPt"": { ""type"": ""integer"" },
                      ""distanceBottomPt"": { ""type"": ""integer"" },
                      ""distanceLeftPt"": { ""type"": ""integer"" },
                      ""distanceRightPt"": { ""type"": ""integer"" },
                      ""distanceFrom"": { ""type"": ""string"", ""enum"": [""edge"", ""text""] },
                      ""art"": { ""type"": ""string"", ""description"": ""Riêng viền trang: tên WdPageBorderArt đầy đủ, ví dụ wdArtApples. Dùng thay cho style."" }
                    },
                    ""required"": [""target"", ""operation""]
                  },
                  ""paperSize"": { ""type"": ""string"" },
                  ""orientation"": { ""type"": ""string"", ""enum"": [""portrait"", ""landscape""] },
                  ""marginTopCm"": { ""type"": ""number"" },
                  ""marginBottomCm"": { ""type"": ""number"" },
                  ""marginLeftCm"": { ""type"": ""number"" },
                  ""marginRightCm"": { ""type"": ""number"" },
                  ""target"": { ""type"": ""string"", ""enum"": [""header"", ""footer"", ""both""] },
                  ""text"": { ""type"": ""string"" },
                  ""align"": { ""type"": ""string"", ""enum"": [""left"", ""center"", ""right"", ""justify""] },
                  ""addPageNumber"": { ""type"": ""boolean"" },
                  ""differentFirstPage"": { ""type"": ""boolean"" },
                  ""breakType"": { ""type"": ""string"" },
                  ""paragraphIndex"": { ""type"": ""integer"" },
                  ""endParagraphIndex"": { ""type"": ""integer"" },
                  ""styleName"": { ""type"": ""string"" },
                  ""listType"": { ""type"": ""string"", ""enum"": [""bullet"", ""number"", ""none""] },
                  ""displayText"": { ""type"": ""string"" },
                  ""url"": { ""type"": ""string"" },
                  ""bookmarkName"": { ""type"": ""string"" },
                  ""actionMode"": { ""type"": ""string"", ""enum"": [""insert"", ""update""] },
                  ""maxHeadingLevel"": { ""type"": ""integer"" }
                },
                ""required"": [""action""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""word_review_and_export"",
              ""description"": ""Thao tác Comment (listComments, addComment, deleteComment), Track Changes (getTrackChanges, setTrackChanges, resolveRevision), lưu file (saveDocument) và xuất PDF (exportPdf) trong Word."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""listComments"", ""addComment"", ""deleteComment"", ""getTrackChanges"", ""setTrackChanges"", ""resolveRevision"", ""saveDocument"", ""exportPdf""] },
                  ""paragraphIndex"": { ""type"": ""integer"" },
                  ""text"": { ""type"": ""string"" },
                  ""author"": { ""type"": ""string"" },
                  ""commentIndex"": { ""type"": ""integer"" },
                  ""enabled"": { ""type"": ""boolean"" },
                  ""decision"": { ""type"": ""string"", ""enum"": [""accept"", ""reject""] },
                  ""revisionIndex"": { ""type"": ""integer"" },
                  ""outputPath"": { ""type"": ""string"" },
                  ""overwriteExisting"": { ""type"": ""boolean"" }
                },
                ""required"": [""action""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""insert_word_chart"",
              ""description"": ""Chèn biểu đồ Office Chart gốc có dữ liệu chỉnh sửa được trực tiếp vào tài liệu Word (column, bar, line, pie, area, scatter, doughnut)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""chartType"": { ""type"": ""string"", ""enum"": [""column"", ""bar"", ""line"", ""pie"", ""area"", ""scatter"", ""doughnut""], ""description"": ""Loại biểu đồ (mặc định column)."" },
                  ""title"": { ""type"": ""string"", ""description"": ""Tiêu đề biểu đồ."" },
                  ""categories"": { ""type"": ""array"", ""items"": { ""type"": ""string"" }, ""description"": ""Danh sách nhãn danh mục trục X."" },
                  ""series"": {
                    ""type"": ""array"",
                    ""description"": ""Danh sách chuỗi dữ liệu biểu đồ."",
                    ""items"": {
                      ""type"": ""object"",
                      ""properties"": {
                        ""name"": { ""type"": ""string"" },
                        ""values"": { ""type"": ""array"", ""items"": { ""type"": ""number"" } }
                      },
                      ""required"": [""name"", ""values""]
                    }
                  },
                  ""showLegend"": { ""type"": ""boolean"", ""description"": ""Hiển thị chú giải (mặc định true)."" },
                  ""showDataLabels"": { ""type"": ""boolean"", ""description"": ""Hiển thị nhãn số liệu (mặc định false)."" },
                  ""categoryAxisTitle"": { ""type"": ""string"", ""description"": ""Tiêu đề trục danh mục."" },
                  ""valueAxisTitle"": { ""type"": ""string"", ""description"": ""Tiêu đề trục giá trị."" },
                  ""widthCm"": { ""type"": ""number"", ""description"": ""Chiều rộng biểu đồ (cm)."" },
                  ""heightCm"": { ""type"": ""number"", ""description"": ""Chiều cao biểu đồ (cm)."" },
                  ""paragraphIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số đoạn (tính từ 1) nơi chèn biểu đồ."" }
                },
                ""required"": [""chartType"", ""series""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""insert_word_smartart"",
              ""description"": ""Chèn sơ đồ SmartArt gốc của Word (cây phân cấp, sơ đồ tổ chức, quy trình, chu trình, danh sách) có thể bấm sửa chữ và chỉnh sửa trực tiếp trên Word."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""layout"": { ""type"": ""string"", ""enum"": [""hierarchy"", ""orgChart"", ""horizontalHierarchy"", ""labeledHierarchy"", ""process"", ""cycle"", ""list""], ""description"": ""Bố cục SmartArt (mặc định hierarchy)."" },
                  ""title"": { ""type"": ""string"", ""description"": ""Tiêu đề sơ đồ (tùy chọn)."" },
                  ""nodes"": {
                    ""type"": ""array"",
                    ""description"": ""Danh sách node của sơ đồ (dùng id + parentId hoặc mảng children lồng nhau)."",
                    ""items"": {
                      ""type"": ""object"",
                      ""properties"": {
                        ""id"": { ""type"": ""string"" },
                        ""label"": { ""type"": ""string"" },
                        ""parentId"": { ""type"": ""string"" },
                        ""children"": { ""type"": ""array"", ""items"": { ""type"": ""object"" } }
                      },
                      ""required"": [""label""]
                    }
                  },
                  ""widthCm"": { ""type"": ""number"", ""description"": ""Chiều rộng sơ đồ (cm)."" },
                  ""heightCm"": { ""type"": ""number"", ""description"": ""Chiều cao sơ đồ (cm)."" },
                  ""paragraphIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số đoạn (tính từ 1) nơi chèn SmartArt."" }
                },
                ""required"": [""layout"", ""nodes""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""insert_word_shape"",
              ""description"": ""Chèn hình khối (Shape), hộp văn bản (TextBox), chú thích (Callout) hoặc mũi tên/đường thẳng vào tài liệu Word."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""shapeType"": { ""type"": ""string"", ""enum"": [""rectangle"", ""roundedRectangle"", ""oval"", ""diamond"", ""triangle"", ""rightArrow"", ""leftArrow"", ""upArrow"", ""downArrow"", ""line"", ""textbox"", ""callout"", ""flowchartProcess"", ""flowchartDecision""] },
                  ""text"": { ""type"": ""string"", ""description"": ""Văn bản bên trong hình hoặc hộp chữ."" },
                  ""leftCm"": { ""type"": ""number"" },
                  ""topCm"": { ""type"": ""number"" },
                  ""widthCm"": { ""type"": ""number"" },
                  ""heightCm"": { ""type"": ""number"" },
                  ""endLeftCm"": { ""type"": ""number"" },
                  ""endTopCm"": { ""type"": ""number"" },
                  ""fillHex"": { ""type"": ""string"", ""description"": ""Màu nền HEX (ví dụ: #E2E8F0)."" },
                  ""lineHex"": { ""type"": ""string"", ""description"": ""Màu viền HEX (ví dụ: #1E293B)."" },
                  ""fontColorHex"": { ""type"": ""string"", ""description"": ""Màu chữ HEX (ví dụ: #0F172A)."" },
                  ""fontSize"": { ""type"": ""number"" },
                  ""align"": { ""type"": ""string"", ""enum"": [""left"", ""center"", ""right"", ""justify""] },
                  ""wrapType"": { ""type"": ""string"", ""enum"": [""inFront"", ""behind"", ""square"", ""tight"", ""topAndBottom"", ""inline""] },
                  ""paragraphIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số đoạn (tính từ 1) để neo hình khối."" }
                },
                ""required"": [""shapeType""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""capture_visual_preview"",
              ""description"": ""Chụp ảnh xem trước trực quan của trang Word hoặc vùng/sheet Excel hiện tại để tự kiểm tra bố cục (tràn lề, đè chữ, cắt trang, biểu đồ)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""target"": { ""type"": ""string"", ""description"": ""Word: số trang hoặc phạm vi (ví dụ '1', '2', 'selection'); Excel: địa chỉ vùng (ví dụ 'A1:H25')."" },
                  ""sheetName"": { ""type"": ""string"", ""description"": ""Excel: tên sheet cần chụp (mặc định sheet đang active)."" }
                },
                ""required"": [""host""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""manage_word_shapes"",
              ""description"": ""Liệt kê, chỉnh sửa nội dung/tọa độ/kích thước/màu sắc, dịch chuyển hàng loạt, chuyển trang, nối Connector giữa 2 Shape, đọc/sửa SmartArt hoặc xóa các Shape có sẵn trong tài liệu Word."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""list"", ""update"", ""repositionBatch"", ""reflowToPage"", ""delete"", ""connect"", ""readSmartArt"", ""updateSmartArtNode"", ""addSmartArtNode"", ""deleteSmartArtNode""], ""description"": ""Thao tác cần thực hiện trên Shapes hoặc SmartArt."" },
                  ""shapeIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số Shape cần thao tác (tính từ 1)."" },
                  ""shapeName"": { ""type"": ""string"", ""description"": ""Tên Shape cần thao tác (thay thế hoặc bổ sung cho shapeIndex)."" },
                  ""shapeIndices"": { ""type"": ""array"", ""items"": { ""type"": ""integer"" }, ""description"": ""Danh sách chỉ số các Shape cần tác động (dùng cho repositionBatch, reflowToPage, delete)."" },
                  ""text"": { ""type"": ""string"", ""description"": ""Nội dung văn bản mới bên trong Shape."" },
                  ""leftCm"": { ""type"": ""number"" },
                  ""topCm"": { ""type"": ""number"" },
                  ""widthCm"": { ""type"": ""number"" },
                  ""heightCm"": { ""type"": ""number"" },
                  ""deltaXCm"": { ""type"": ""number"", ""description"": ""Độ dịch chuyển ngang (cm) cho repositionBatch."" },
                  ""deltaYCm"": { ""type"": ""number"", ""description"": ""Độ dịch chuyển dọc (cm) cho repositionBatch."" },
                  ""targetPage"": { ""type"": ""integer"", ""description"": ""Trang đích (tính từ 1) cho reflowToPage."" },
                  ""anchorParagraphIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số đoạn văn neo Shape (tính từ 1)."" },
                  ""fillHex"": { ""type"": ""string"", ""description"": ""Màu nền HEX (ví dụ: #E2E8F0)."" },
                  ""lineHex"": { ""type"": ""string"", ""description"": ""Màu viền HEX (ví dụ: #1E293B)."" },
                  ""fontColorHex"": { ""type"": ""string"", ""description"": ""Màu chữ HEX (ví dụ: #0F172A)."" },
                  ""fontSize"": { ""type"": ""number"" },
                  ""beginShapeIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số Shape bắt đầu khi nối Connector (connect)."" },
                  ""beginShapeName"": { ""type"": ""string"", ""description"": ""Tên Shape bắt đầu khi nối Connector (connect)."" },
                  ""endShapeIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số Shape kết thúc khi nối Connector (connect)."" },
                  ""endShapeName"": { ""type"": ""string"", ""description"": ""Tên Shape kết thúc khi nối Connector (connect)."" },
                  ""beginSite"": { ""type"": ""integer"", ""description"": ""Điểm neo (ConnectionSite) trên Shape bắt đầu (tính từ 1)."" },
                  ""endSite"": { ""type"": ""integer"", ""description"": ""Điểm neo (ConnectionSite) trên Shape kết thúc (tính từ 1)."" },
                  ""inlineShapeIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số InlineShape chứa SmartArt (tính từ 1)."" },
                  ""nodeIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số node trong SmartArt (tính từ 1)."" },
                  ""nodeText"": { ""type"": ""string"", ""description"": ""Nội dung văn bản cho node SmartArt (updateSmartArtNode, addSmartArtNode)."" },
                  ""position"": { ""type"": ""string"", ""description"": ""Vị trí thêm node SmartArt (ví dụ: below, after, before)."" },
                  ""updates"": {
                    ""type"": ""array"",
                    ""description"": ""Danh sách cập nhật chi tiết cho nhiều Shape trong repositionBatch."",
                    ""items"": {
                      ""type"": ""object"",
                      ""properties"": {
                        ""shapeIndex"": { ""type"": ""integer"" },
                        ""shapeName"": { ""type"": ""string"" },
                        ""text"": { ""type"": ""string"" },
                        ""leftCm"": { ""type"": ""number"" },
                        ""topCm"": { ""type"": ""number"" },
                        ""widthCm"": { ""type"": ""number"" },
                        ""heightCm"": { ""type"": ""number"" },
                        ""fillHex"": { ""type"": ""string"" },
                        ""lineHex"": { ""type"": ""string"" },
                        ""fontColorHex"": { ""type"": ""string"" },
                        ""fontSize"": { ""type"": ""number"" }
                      }
                    }
                  }
                },
                ""required"": [""action""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""word_mail_merge"",
              ""description"": ""Trộn thư (Mail Merge) hàng loạt từ mẫu Word ({{Field}}, «Field», <<Field>>, MERGEFIELD) và dữ liệu Excel/CSV/JSON ra file gộp, nhiều file riêng hoặc chèn vào tài liệu đang mở."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""templatePath"": { ""type"": ""string"", ""description"": ""Đường dẫn file mẫu .docx (bỏ trống để dùng tài liệu Word đang mở)."" },
                  ""dataFilePath"": { ""type"": ""string"", ""description"": ""Đường dẫn file dữ liệu nguồn (.xlsx, .csv, .txt)."" },
                  ""records"": {
                    ""type"": ""array"",
                    ""description"": ""Danh sách bản ghi JSON thay thế trực tiếp nếu không truyền dataFilePath."",
                    ""items"": { ""type"": ""object"" }
                  },
                  ""outputMode"": { ""type"": ""string"", ""enum"": [""combinedDocx"", ""combinedPdf"", ""separateDocx"", ""separatePdf"", ""insertIntoActive""], ""description"": ""Chế độ xuất kết quả (mặc định combinedDocx)."" },
                  ""outputPath"": { ""type"": ""string"", ""description"": ""Đường dẫn file đích (.docx hoặc .pdf) cho combinedDocx / combinedPdf.""},
                  ""outputDirectory"": { ""type"": ""string"", ""description"": ""Thư mục đích cho separateDocx / separatePdf.""},
                  ""fileNamePattern"": { ""type"": ""string"", ""description"": ""Mẫu tên file khi xuất từng file riêng (ví dụ: HopDong_{HoTen}_{index})."" },
                  ""separatorType"": { ""type"": ""string"", ""enum"": [""sectionBreak"", ""pageBreak"", ""none""], ""description"": ""Kiểu ngắt giữa các bản ghi khi gộp (mặc định sectionBreak)."" },
                  ""overwriteExisting"": { ""type"": ""boolean"", ""description"": ""Ghi đè nếu file đích đã tồn tại."" }
                }
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""insert_word_element"",
              ""description"": ""Chèn thành phần chuyên dụng trong Word: công thức toán (equation), trang trắng (blankPage), trang bìa (coverPage), chuyển văn bản thành bảng (convertTextToTable), tham chiếu chéo (crossReference), ký tự đặc biệt (symbol), dòng chữ ký (signatureLine) và chèn file văn bản (insertTextFile)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""equation"", ""blankPage"", ""coverPage"", ""convertTextToTable"", ""crossReference"", ""symbol"", ""signatureLine"", ""insertTextFile""] },
                  ""paragraphIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số đoạn bắt đầu (tính từ 1)."" },
                  ""endParagraphIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số đoạn kết thúc (dùng cho convertTextToTable)."" },
                  ""text"": { ""type"": ""string"", ""description"": ""Nội dung công thức toán (equation) hoặc văn bản."" },
                  ""title"": { ""type"": ""string"", ""description"": ""Tiêu đề chính (coverPage)."" },
                  ""subtitle"": { ""type"": ""string"", ""description"": ""Tiêu đề phụ (coverPage)."" },
                  ""author"": { ""type"": ""string"", ""description"": ""Tác giả (coverPage)."" },
                  ""organization"": { ""type"": ""string"", ""description"": ""Đơn vị/Cơ quan (coverPage)."" },
                  ""year"": { ""type"": ""string"", ""description"": ""Năm (coverPage)."" },
                  ""roleTitle"": { ""type"": ""string"", ""description"": ""Chức danh người ký (signatureLine)."" },
                  ""signerName"": { ""type"": ""string"", ""description"": ""Tên người ký (signatureLine)."" },
                  ""separator"": { ""type"": ""string"", ""description"": ""Ký tự phân cách cột (convertTextToTable)."" },
                  ""referenceType"": { ""type"": ""string"", ""description"": ""Loại mục tham chiếu (crossReference)."" },
                  ""referenceKind"": { ""type"": ""string"", ""description"": ""Kiểu nội dung tham chiếu (crossReference)."" },
                  ""referenceItem"": { ""type"": ""integer"", ""description"": ""Chỉ số mục tham chiếu (crossReference)."" },
                  ""bookmarkName"": { ""type"": ""string"", ""description"": ""Tên bookmark tham chiếu (crossReference)."" },
                  ""symbolCode"": { ""type"": ""integer"", ""description"": ""Mã ký tự Unicode/Symbol (symbol)."" },
                  ""fontName"": { ""type"": ""string"", ""description"": ""Tên font của ký tự đặc biệt (symbol)."" },
                  ""filePath"": { ""type"": ""string"", ""description"": ""Đường dẫn file văn bản/Word cần chèn (insertTextFile)."" }
                },
                ""required"": [""action""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""list_vba_modules"",
              ""description"": ""Liệt kê toàn bộ Module, Class, UserForm, Sheet và ThisWorkbook/ThisDocument trong dự án VBA của file Excel hoặc Word đang mở (kèm danh sách Sub/Function)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""includeCode"": { ""type"": ""boolean"", ""description"": ""Đặt true nếu muốn đọc kèm toàn bộ mã nguồn ngắn từ các module (mặc định false)."" }
                },
                ""required"": [""host""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""read_vba_module"",
              ""description"": ""Đọc chi tiết mã nguồn VBA của một Module, Sheet, ThisWorkbook/ThisDocument hoặc UserForm theo tên module."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""moduleName"": { ""type"": ""string"", ""description"": ""Tên module VBA cần đọc (ví dụ: Module1, Sheet1, ThisWorkbook, ThisDocument)."" },
                  ""startLine"": { ""type"": ""integer"", ""description"": ""Dòng bắt đầu (tùy chọn, tính từ 1)."" },
                  ""endLine"": { ""type"": ""integer"", ""description"": ""Dòng kết thúc (tùy chọn)."" }
                },
                ""required"": [""host"", ""moduleName""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""write_vba_module"",
              ""description"": ""Cập nhật hoặc tạo mới mã VBA trong VBProject (tự động hỏi xác nhận người dùng kèm xem trước code và lưu bản sao dự phòng code cũ để khôi phục)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""host"": { ""type"": ""string"", ""enum"": [""excel"", ""word""] },
                  ""moduleName"": { ""type"": ""string"", ""description"": ""Tên module cần sửa hoặc tạo mới (ví dụ: Module1)."" },
                  ""mode"": { ""type"": ""string"", ""enum"": [""replace"", ""create"", ""replaceLines"", ""insertLines""], ""description"": ""Chế độ sửa: replace (thay toàn bộ code module), create (tạo Standard Module mới), replaceLines (thay thế số dòng từ startLine), insertLines (chèn dòng tại startLine)."" },
                  ""code"": { ""type"": ""string"", ""description"": ""Mã nguồn VBA đầy đủ hoặc đoạn mã cần chèn/thay thế."" },
                  ""startLine"": { ""type"": ""integer"", ""description"": ""Dòng bắt đầu (dùng cho replaceLines / insertLines, tính từ 1)."" },
                  ""lineCount"": { ""type"": ""integer"", ""description"": ""Số dòng cần thay thế (dùng cho replaceLines)."" },
                  ""createIfMissing"": { ""type"": ""boolean"", ""description"": ""Tự tạo Standard Module mới nếu moduleName chưa tồn tại."" },
                  ""description"": { ""type"": ""string"", ""description"": ""Tóm tắt ngắn gọn nội dung sửa bằng tiếng Việt để hiển thị cho người dùng xác nhận."" }
                },
                ""required"": [""host"", ""moduleName"", ""code""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""edit_excel_structure"",
              ""description"": ""Chỉnh sửa cấu trúc và chuẩn hóa dữ liệu Excel: chèn/xóa/ẩn/hiện dòng và cột, sao chép/xóa/ẩn sheet, AutoFilter, Freeze Panes, sắp xếp (sortRange), xóa trùng (removeDuplicates), tìm & thay thế (findReplace), chuyển bảng mã tiếng Việt TCVN3/VNI sang Unicode (convertVietnameseEncoding), chuẩn hóa ngày tháng (normalizeDates), tách cột (splitColumn) và gộp nhiều sheet/file (consolidateData)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""insertRows"", ""deleteRows"", ""insertColumns"", ""deleteColumns"", ""hideRows"", ""showRows"", ""hideColumns"", ""showColumns"", ""copySheet"", ""deleteSheet"", ""setSheetVisibility"", ""autoFilter"", ""freezePanes"", ""sortRange"", ""removeDuplicates"", ""findReplace"", ""convertVietnameseEncoding"", ""normalizeDates"", ""splitColumn"", ""consolidateData""], ""description"": ""Thao tác cấu trúc hoặc chuẩn hóa dữ liệu Excel cần thực hiện."" },
                  ""sheetName"": { ""type"": ""string"", ""description"": ""Tên sheet mục tiêu (mặc định sheet đang active)."" },
                  ""newSheetName"": { ""type"": ""string"", ""description"": ""Tên sheet mới (dùng cho copySheet)."" },
                  ""targetAddress"": { ""type"": ""string"", ""description"": ""Phạm vi ô mục tiêu (ví dụ: A1:F20)."" },
                  ""startIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số dòng hoặc cột bắt đầu (tính từ 1)."" },
                  ""count"": { ""type"": ""integer"", ""description"": ""Số lượng dòng hoặc cột cần chèn/xóa/ẩn/hiện (mặc định 1)."" },
                  ""visibility"": { ""type"": ""string"", ""enum"": [""visible"", ""hidden"", ""veryHidden""], ""description"": ""Trạng thái hiển thị sheet (dùng cho setSheetVisibility)."" },
                  ""enable"": { ""type"": ""boolean"", ""description"": ""Bật (true) hoặc tắt (false) cho autoFilter / freezePanes."" },
                  ""freezeRow"": { ""type"": ""integer"", ""description"": ""Số dòng cố định từ trên xuống (dùng cho freezePanes)."" },
                  ""freezeCol"": { ""type"": ""integer"", ""description"": ""Số cột cố định từ trái sang (dùng cho freezePanes)."" },
                  ""hasHeaders"": { ""type"": ""boolean"", ""description"": ""Vùng dữ liệu có hàng tiêu đề (dùng cho sortRange, removeDuplicates)."" },
                  ""sortKeys"": {
                    ""type"": ""array"",
                    ""description"": ""Danh sách khóa sắp xếp cho sortRange."",
                    ""items"": {
                      ""type"": ""object"",
                      ""properties"": {
                        ""column"": { ""type"": ""string"", ""description"": ""Chữ cái cột (ví dụ: A, C) hoặc tên tiêu đề cột."" },
                        ""descending"": { ""type"": ""boolean"", ""description"": ""Sắp xếp giảm dần (true) hoặc tăng dần (false)."" }
                      },
                      ""required"": [""column""]
                    }
                  },
                  ""duplicateColumns"": { ""type"": ""array"", ""items"": { ""type"": ""string"" }, ""description"": ""Danh sách cột kiểm tra trùng lặp (chữ cái cột hoặc chỉ số cột)."" },
                  ""findText"": { ""type"": ""string"", ""description"": ""Chuỗi cần tìm (dùng cho findReplace)."" },
                  ""replaceText"": { ""type"": ""string"", ""description"": ""Chuỗi thay thế (dùng cho findReplace)."" },
                  ""matchCase"": { ""type"": ""boolean"", ""description"": ""Phân biệt chữ hoa/thường (dùng cho findReplace)."" },
                  ""matchEntireCell"": { ""type"": ""boolean"", ""description"": ""Khớp toàn bộ nội dung ô (dùng cho findReplace)."" },
                  ""encoding"": { ""type"": ""string"", ""enum"": [""auto"", ""tcvn3"", ""vni""], ""description"": ""Bảng mã nguồn cần chuyển sang Unicode cho convertVietnameseEncoding (mặc định auto)."" },
                  ""targetDateFormat"": { ""type"": ""string"", ""description"": ""Định dạng ngày đích cho normalizeDates (ví dụ: dd/mm/yyyy hoặc yyyy-mm-dd)."" },
                  ""delimiter"": { ""type"": ""string"", ""description"": ""Ký tự phân tách cột cho splitColumn (ví dụ: ',', '-', '|', ';')."" },
                  ""sourceSheets"": { ""type"": ""array"", ""items"": { ""type"": ""string"" }, ""description"": ""Danh sách tên sheet nguồn cần gộp cho consolidateData."" },
                  ""sourceFiles"": { ""type"": ""array"", ""items"": { ""type"": ""string"" }, ""description"": ""Danh sách đường dẫn file Excel/CSV nguồn cần gộp cho consolidateData."" },
                  ""destinationSheet"": { ""type"": ""string"", ""description"": ""Tên sheet đích cho consolidateData."" },
                  ""destinationCell"": { ""type"": ""string"", ""description"": ""Ô bắt đầu ghi dữ liệu gộp cho consolidateData (mặc định A1)."" },
                  ""includeSourceColumn"": { ""type"": ""boolean"", ""description"": ""Thêm cột ghi tên nguồn (sheet/file) khi chạy consolidateData (mặc định false)."" }
                },
                ""required"": [""action""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""insert_excel_chart"",
              ""description"": ""Chèn biểu đồ Excel gốc trên trang tính (Column, Bar, Line, Pie, Area, Scatter, Doughnut, Combo) từ sourceRange hoặc danh sách series."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""chartType"": { ""type"": ""string"", ""enum"": [""column"", ""bar"", ""line"", ""pie"", ""area"", ""scatter"", ""doughnut"", ""combo""], ""description"": ""Loại biểu đồ Excel (mặc định column)."" },
                  ""sheetName"": { ""type"": ""string"", ""description"": ""Tên sheet chứa biểu đồ (mặc định sheet đang active)."" },
                  ""sourceRange"": { ""type"": ""string"", ""description"": ""Phạm vi dữ liệu nguồn của biểu đồ (ví dụ: A1:D10)."" },
                  ""targetCell"": { ""type"": ""string"", ""description"": ""Ô góc trên bên trái đặt biểu đồ (ví dụ: F2)."" },
                  ""title"": { ""type"": ""string"", ""description"": ""Tiêu đề biểu đồ."" },
                  ""categoryAxisTitle"": { ""type"": ""string"", ""description"": ""Tiêu đề trục danh mục (X)."" },
                  ""valueAxisTitle"": { ""type"": ""string"", ""description"": ""Tiêu đề trục giá trị (Y)."" },
                  ""showLegend"": { ""type"": ""boolean"", ""description"": ""Hiển thị chú giải (mặc định true)."" },
                  ""showDataLabels"": { ""type"": ""boolean"", ""description"": ""Hiển thị nhãn dữ liệu (mặc định false)."" },
                  ""leftCm"": { ""type"": ""number"", ""description"": ""Tọa độ trái (cm)."" },
                  ""topCm"": { ""type"": ""number"", ""description"": ""Tọa độ trên (cm)."" },
                  ""widthCm"": { ""type"": ""number"", ""description"": ""Chiều rộng biểu đồ (cm, mặc định 14.0)."" },
                  ""heightCm"": { ""type"": ""number"", ""description"": ""Chiều cao biểu đồ (cm, mặc định 8.5)."" },
                  ""series"": {
                    ""type"": ""array"",
                    ""description"": ""Danh sách chuỗi dữ liệu tùy chỉnh (nếu không dùng sourceRange đơn lẻ)."",
                    ""items"": {
                      ""type"": ""object"",
                      ""properties"": {
                        ""name"": { ""type"": ""string"" },
                        ""valuesRange"": { ""type"": ""string"" },
                        ""categoriesRange"": { ""type"": ""string"" }
                      },
                      ""required"": [""name"", ""valuesRange""]
                    }
                  }
                },
                ""required"": [""chartType""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""insert_excel_pivot"",
              ""description"": ""Tạo PivotTable Excel từ sourceRange hoặc Excel Table (tableName) với cấu hình rowFields, columnFields, filterFields và dataFields."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""sourceSheetName"": { ""type"": ""string"", ""description"": ""Tên sheet chứa dữ liệu nguồn."" },
                  ""sourceRange"": { ""type"": ""string"", ""description"": ""Phạm vi dữ liệu nguồn (ví dụ: A1:F100)."" },
                  ""tableName"": { ""type"": ""string"", ""description"": ""Tên Excel Table (ListObject) làm nguồn dữ liệu."" },
                  ""destinationSheetName"": { ""type"": ""string"", ""description"": ""Tên sheet đích đặt PivotTable (tạo mới nếu cần)."" },
                  ""destinationCell"": { ""type"": ""string"", ""description"": ""Ô bắt đầu đặt PivotTable (mặc định A3)."" },
                  ""pivotTableName"": { ""type"": ""string"", ""description"": ""Tên PivotTable muốn đặt."" },
                  ""rowFields"": { ""type"": ""array"", ""items"": { ""type"": ""string"" }, ""description"": ""Danh sách tên cột đưa vào vùng Rows."" },
                  ""columnFields"": { ""type"": ""array"", ""items"": { ""type"": ""string"" }, ""description"": ""Danh sách tên cột đưa vào vùng Columns."" },
                  ""filterFields"": { ""type"": ""array"", ""items"": { ""type"": ""string"" }, ""description"": ""Danh sách tên cột đưa vào vùng Filters."" },
                  ""dataFields"": {
                    ""type"": ""array"",
                    ""description"": ""Danh sách trường tổng hợp dữ liệu (Values)."",
                    ""items"": {
                      ""type"": ""object"",
                      ""properties"": {
                        ""fieldName"": { ""type"": ""string"" },
                        ""function"": { ""type"": ""string"", ""enum"": [""sum"", ""count"", ""average"", ""max"", ""min"", ""product""], ""description"": ""Hàm tổng hợp (mặc định sum)."" },
                        ""caption"": { ""type"": ""string"" },
                        ""numberFormat"": { ""type"": ""string"" }
                      },
                      ""required"": [""fieldName""]
                    }
                  }
                }
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""manage_excel_shapes"",
              ""description"": ""Liệt kê, chèn hình khối (insertShape), chèn ảnh (insertImage), cập nhật (update) hoặc xóa (delete) các Shape/hình ảnh trên trang tính Excel."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""list"", ""insertShape"", ""insertImage"", ""update"", ""delete""], ""description"": ""Thao tác cần thực hiện trên Shapes Excel."" },
                  ""sheetName"": { ""type"": ""string"", ""description"": ""Tên sheet mục tiêu (mặc định sheet đang active)."" },
                  ""shapeType"": { ""type"": ""string"", ""enum"": [""rectangle"", ""roundedRectangle"", ""oval"", ""diamond"", ""triangle"", ""rightArrow"", ""leftArrow"", ""upArrow"", ""downArrow"", ""line"", ""textbox"", ""callout"", ""flowchartProcess"", ""flowchartDecision""], ""description"": ""Loại hình khối (dùng cho insertShape)."" },
                  ""shapeIndex"": { ""type"": ""integer"", ""description"": ""Chỉ số Shape (tính từ 1)."" },
                  ""shapeName"": { ""type"": ""string"", ""description"": ""Tên Shape."" },
                  ""shapeIndices"": { ""type"": ""array"", ""items"": { ""type"": ""integer"" }, ""description"": ""Danh sách chỉ số Shape (dùng cho update hàng loạt hoặc delete)."" },
                  ""text"": { ""type"": ""string"", ""description"": ""Văn bản bên trong Shape."" },
                  ""targetCell"": { ""type"": ""string"", ""description"": ""Ô neo Shape/ảnh (ví dụ: E2)."" },
                  ""leftCm"": { ""type"": ""number"" },
                  ""topCm"": { ""type"": ""number"" },
                  ""widthCm"": { ""type"": ""number"" },
                  ""heightCm"": { ""type"": ""number"" },
                  ""endLeftCm"": { ""type"": ""number"" },
                  ""endTopCm"": { ""type"": ""number"" },
                  ""fillHex"": { ""type"": ""string"", ""description"": ""Màu nền HEX (ví dụ: #DBEAFE)."" },
                  ""lineHex"": { ""type"": ""string"", ""description"": ""Màu viền HEX (ví dụ: #1E40AF)."" },
                  ""fontColorHex"": { ""type"": ""string"", ""description"": ""Màu chữ HEX."" },
                  ""fontSize"": { ""type"": ""number"" },
                  ""base64Image"": { ""type"": ""string"", ""description"": ""Dữ liệu Base64 hoặc data URI của ảnh (dùng cho insertImage)."" },
                  ""imageBase64"": { ""type"": ""string"", ""description"": ""Bí danh của base64Image."" },
                  ""imagePath"": { ""type"": ""string"", ""description"": ""Đường dẫn file ảnh (.png, .jpg, .jpeg, .bmp, .gif) cho insertImage."" },
                  ""lockAspectRatio"": { ""type"": ""boolean"", ""description"": ""Giữ nguyên tỷ lệ khung hình (mặc định true)."" },
                  ""updates"": {
                    ""type"": ""array"",
                    ""items"": {
                      ""type"": ""object"",
                      ""properties"": {
                        ""shapeIndex"": { ""type"": ""integer"" },
                        ""shapeName"": { ""type"": ""string"" },
                        ""text"": { ""type"": ""string"" },
                        ""leftCm"": { ""type"": ""number"" },
                        ""topCm"": { ""type"": ""number"" },
                        ""widthCm"": { ""type"": ""number"" },
                        ""heightCm"": { ""type"": ""number"" },
                        ""fillHex"": { ""type"": ""string"" },
                        ""lineHex"": { ""type"": ""string"" },
                        ""fontColorHex"": { ""type"": ""string"" },
                        ""fontSize"": { ""type"": ""number"" }
                      }
                    }
                  }
                },
                ""required"": [""action""]
              }
            }
          },
          {
            ""type"": ""function"",
            ""function"": {
              ""name"": ""excel_review_and_export"",
              ""description"": ""Đọc/thêm/xóa ghi chú ô Excel (listComments, addComment, deleteComment), thiết lập trang in (pageSetup), lưu workbook (saveWorkbook) và xuất PDF (exportPdf)."",
              ""parameters"": {
                ""type"": ""object"",
                ""properties"": {
                  ""action"": { ""type"": ""string"", ""enum"": [""listComments"", ""addComment"", ""deleteComment"", ""pageSetup"", ""saveWorkbook"", ""exportPdf""], ""description"": ""Thao tác kiểm duyệt, thiết lập in hoặc lưu/xuất Excel."" },
                  ""sheetName"": { ""type"": ""string"", ""description"": ""Tên sheet mục tiêu (mặc định sheet đang active)."" },
                  ""cellAddress"": { ""type"": ""string"", ""description"": ""Địa chỉ ô gắn/xóa comment (ví dụ: B5)."" },
                  ""text"": { ""type"": ""string"", ""description"": ""Nội dung ghi chú ô (dùng cho addComment)."" },
                  ""paperSize"": { ""type"": ""string"", ""description"": ""Khổ giấy in (ví dụ: A4, Letter)."" },
                  ""orientation"": { ""type"": ""string"", ""enum"": [""portrait"", ""landscape""], ""description"": ""Hướng trang in (portrait hoặc landscape)."" },
                  ""marginTopCm"": { ""type"": ""number"" },
                  ""marginBottomCm"": { ""type"": ""number"" },
                  ""marginLeftCm"": { ""type"": ""number"" },
                  ""marginRightCm"": { ""type"": ""number"" },
                  ""fitToPagesWide"": { ""type"": ""integer"", ""description"": ""Thu vừa theo chiều ngang số trang."" },
                  ""fitToPagesTall"": { ""type"": ""integer"", ""description"": ""Thu vừa theo chiều dọc số trang (0 = tự động)."" },
                  ""printTitleRows"": { ""type"": ""string"", ""description"": ""Các dòng tiêu đề lặp lại khi in (ví dụ: $1:$2)."" },
                  ""headerText"": { ""type"": ""string"" },
                  ""footerText"": { ""type"": ""string"" },
                  ""printGridlines"": { ""type"": ""boolean"" },
                  ""outputPath"": { ""type"": ""string"", ""description"": ""Đường dẫn file đích cho exportPdf (.pdf) hoặc saveWorkbook (.xlsx, .xlsm, .csv)."" },
                  ""exportAllSheets"": { ""type"": ""boolean"", ""description"": ""Xuất toàn bộ workbook ra PDF (true) hay chỉ sheet hiện tại (false)."" },
                  ""overwriteExisting"": { ""type"": ""boolean"", ""description"": ""Ghi đè nếu file đích đã tồn tại."" }
                },
                ""required"": [""action""]
              }
            }
          }
        ]";

        private static readonly HashSet<string> CommonToolNames = new HashSet<string>(StringComparer.Ordinal)
        {
            "list_open_office_documents",
            "read_open_office_document",
            "scan_workspace",
            "inspect_range",
            "write_range_data",
            "apply_styling",
            "manage_structure",
            "capture_visual_preview"
        };

        private static readonly HashSet<string> WordToolNames = new HashSet<string>(StringComparer.Ordinal)
        {
            FormattedWordWrite.ToolName,
            "rebuild_formatted_document",
            "edit_word_paragraphs",
            "edit_word_table",
            "format_word_layout",
            "word_review_and_export",
            "insert_word_chart",
            "insert_word_smartart",
            "insert_word_shape",
            "manage_word_shapes",
            "insert_word_element",
            "word_mail_merge"
        };

        private static readonly HashSet<string> ExcelToolNames = new HashSet<string>(StringComparer.Ordinal)
        {
            "list_open_excel_workbooks",
            "read_open_excel_workbook",
            "reconcile_excel_tables",
            "apply_formula_plan",
            "edit_excel_structure",
            "insert_excel_chart",
            "insert_excel_pivot",
            "manage_excel_shapes",
            "excel_review_and_export"
        };

        private static readonly HashSet<string> VbaToolNames = new HashSet<string>(StringComparer.Ordinal)
        {
            "list_vba_modules",
            "read_vba_module",
            "write_vba_module"
        };

        private static readonly Dictionary<string, string> SpecializedIntents = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["word_mail_merge"] = @"trộn thư|mail.?merge|mergefield|hàng loạt",
            ["insert_word_chart"] = @"biểu đồ|chart|dashboard|đồ thị",
            ["insert_word_smartart"] = @"smart.?art|sơ đồ|lưu đồ|org.?chart",
            ["insert_word_shape"] = @"shape|hình khối|hình vẽ|sơ đồ|lưu đồ|connector|đường nối",
            ["manage_word_shapes"] = @"shape|hình khối|hình vẽ|smart.?art|sơ đồ|lưu đồ|connector|đường nối",
            ["insert_excel_chart"] = @"biểu đồ|chart|dashboard|đồ thị|trực quan",
            ["insert_excel_pivot"] = @"pivot|dashboard|tổng hợp|consolidat|thống kê",
            ["manage_excel_shapes"] = @"shape|hình khối|hình vẽ|connector|đường nối|sơ đồ"
        };

        private static readonly Lazy<List<AiToolDefinition>> CachedToolDefinitions = new Lazy<List<AiToolDefinition>>(() =>
            JsonSerializer.Deserialize<List<AiToolDefinition>>(ToolsSchemaJson) ?? new List<AiToolDefinition>());

        public static List<AiToolDefinition> GetOpenAiToolsDeclaration() => CachedToolDefinitions.Value;

        internal static bool IsSourceToolAllowed(string name, string host, string? goal)
        {
            return name switch
            {
                "scan_workspace" => AgentSourceIntent.RequestsWorkspaceScan(goal, host),
                "inspect_range" => string.IsNullOrWhiteSpace(goal) || AgentSourceIntent.Classify(goal) == OfficeRequestMode.Write ||
                    AgentSourceIntent.RequestsActiveOfficeContent(goal),
                "list_open_office_documents" or "read_open_office_document" =>
                    AgentSourceIntent.RequestsOpenOfficeSource(goal, host, "word") ||
                    AgentSourceIntent.RequestsOpenOfficeSource(goal, host, "excel"),
                "list_open_excel_workbooks" or "read_open_excel_workbook" =>
                    AgentSourceIntent.RequestsOpenOfficeSource(goal, host, "excel"),
                "reconcile_excel_tables" => AgentSourceIntent.RequestsReconciliation(goal),
                _ => true
            };
        }

        public static List<AiToolDefinition> GetOpenAiToolsDeclaration(string? host, string? userGoal = null)
            => GetOpenAiToolsDeclaration(host, userGoal, null);

        internal static List<AiToolDefinition> GetOpenAiToolsDeclaration(string? host, string? userGoal, ISet<string>? workspaceTools)
        {
            var allTools = CachedToolDefinitions.Value;
            var isWord = string.Equals(host?.Trim(), "word", StringComparison.OrdinalIgnoreCase);
            var isExcel = string.Equals(host?.Trim(), "excel", StringComparison.OrdinalIgnoreCase);
            var includeVba = string.IsNullOrWhiteSpace(userGoal) || HasExplicitVbaRequest(userGoal!);

            var filtered = new List<AiToolDefinition>(allTools.Count);
            foreach (var tool in allTools)
            {
                var name = tool?.Function?.Name ?? string.Empty;
                if (string.IsNullOrEmpty(name)) continue;

                if (name == "web_lookup")
                {
                    if (RequestsWebLookup(userGoal)) filtered.Add(tool!);
                    continue;
                }
                if (VbaToolNames.Contains(name))
                {
                    if (includeVba) filtered.Add(tool!);
                    continue;
                }

                if (CommonToolNames.Contains(name))
                {
                    filtered.Add(isExcel && name == "write_range_data" && ExcelFillScope.IsScopedRequest(userGoal)
                        ? WithExcelMissingFields(tool!) : tool!);
                    continue;
                }

                if ((isWord || isExcel) && !string.IsNullOrWhiteSpace(userGoal) &&
                    SpecializedIntents.TryGetValue(name, out var intent) &&
                    !System.Text.RegularExpressions.Regex.IsMatch(userGoal!, intent, System.Text.RegularExpressions.RegexOptions.IgnoreCase) &&
                    workspaceTools?.Contains(name) != true)
                {
                    continue;
                }

                if (isWord)
                {
                    if (WordToolNames.Contains(name)) filtered.Add(tool!);
                    continue;
                }

                if (isExcel)
                {
                    if (ExcelToolNames.Contains(name)) filtered.Add(tool!);
                    continue;
                }

                filtered.Add(tool!);
            }

            return filtered;
        }

        private static AiToolDefinition WithExcelMissingFields(AiToolDefinition tool)
        {
            var parameters = JsonNode.Parse(tool.Function.Parameters.GetRawText())!;
            parameters["properties"]!["missing"] = JsonNode.Parse(
                "{\"type\":\"array\",\"items\":{\"type\":\"string\"},\"description\":\"Ô hoặc trường Excel thiếu dữ liệu, kèm lý do.\"}");
            return new AiToolDefinition { Type = tool.Type, Function = new AiToolFunctionSchema
                {
                    Name = tool.Function.Name, Description = tool.Function.Description,
                    Parameters = JsonSerializer.SerializeToElement(parameters)
                } };
        }

        private static bool RequestsWebLookup(string? goal)
        {
            const string lookup = @"\b(?:(?:tra cứu|tìm kiếm|tìm|kiểm tra|so chiếu)\s+(?:(?:thông tin|nguồn)\s+)?(?:trên\s+)?(?:web|internet|mạng)|search (?:the )?web|web search|fact[- ]check)\b";
            if (string.IsNullOrWhiteSpace(goal)) return false;
            return Regex.IsMatch(goal, lookup, RegexOptions.IgnoreCase) &&
                !Regex.IsMatch(goal, @"\b(?:không(?: cần| được)?|đừng|chớ|do not|don't|never)\s+" + lookup, RegexOptions.IgnoreCase);
        }

        internal static bool IsReadOperation(string tool, JsonElement args)
        {
            var action = GetString(args, "action")?.Trim().ToLowerInvariant();
            return tool switch
            {
                "edit_word_table" or "edit_word_paragraphs" => action == null || action == "read",
                "manage_word_shapes" => action == null || action == "list" || action == "readsmartart",
                "manage_excel_shapes" => action == null || action == "list",
                "word_review_and_export" => action == null || action == "listcomments" || action == "gettrackchanges" || action == "listrevisions",
                "excel_review_and_export" => action == null || action == "listcomments",
                "format_word_layout" when action == "border" && args.TryGetProperty("border", out var border) =>
                    border.ValueKind == JsonValueKind.Object &&
                    border.EnumerateObject().Count(p => string.Equals(p.Name, "operation", StringComparison.OrdinalIgnoreCase)) == 1 &&
                    string.Equals(GetString(border, "operation")?.Trim(), "read", StringComparison.OrdinalIgnoreCase),
                _ => false
            };
        }

        internal static List<AiToolDefinition> GetToolsForRequest(string host, string goal, bool allowWrite, ISet<string>? workspaceTools)
        {
            var available = GetOpenAiToolsDeclaration(host, goal, workspaceTools);
            if (allowWrite) return available;

            var readable = new List<AiToolDefinition>();
            foreach (var tool in available)
            {
                var name = tool.Function.Name;
                if (!OfficeAgentLoop.IsWriteTool(name))
                {
                    readable.Add(tool);
                    continue;
                }

                var actions = name switch
                {
                    "edit_word_table" or "edit_word_paragraphs" => new[] { "read" },
                    "manage_word_shapes" => new[] { "list", "readSmartArt" },
                    "manage_excel_shapes" => new[] { "list" },
                    "word_review_and_export" => new[] { "listComments", "getTrackChanges" },
                    "excel_review_and_export" => new[] { "listComments" },
                    "format_word_layout" => new[] { "border" },
                    _ => Array.Empty<string>()
                };
                if (actions.Length == 0) continue;

                var schema = JsonNode.Parse(tool.Function.Parameters.GetRawText())!.AsObject();
                var properties = schema["properties"]!.AsObject();
                var readFields = name switch
                {
                    "edit_word_table" => new[] { "tableIndex" },
                    "edit_word_paragraphs" => new[] { "paragraphIndex", "endParagraphIndex" },
                    "manage_word_shapes" => new[] { "shapeIndex", "inlineShapeIndex" },
                    "format_word_layout" => new[] { "border", "sectionIndex" },
                    _ => Array.Empty<string>()
                };
                foreach (var property in properties.Select(p => p.Key).ToArray())
                    if (property != "action" && !readFields.Contains(property)) properties.Remove(property);
                properties["action"]!["enum"] = JsonSerializer.SerializeToNode(actions);
                if (schema["required"] is JsonArray required)
                    foreach (var property in required.Where(p => p != null && !properties.ContainsKey(p.GetValue<string>())).ToArray())
                        required.Remove(property);
                if (name == "format_word_layout")
                {
                    var border = properties["border"]!.AsObject();
                    foreach (var property in border["properties"]!.AsObject().Select(p => p.Key).ToArray())
                        if (property is not ("target" or "operation" or "paragraphIndex" or "tableIndex" or "row" or "column" or "shapeIndex" or "sectionIndex"))
                            border["properties"]!.AsObject().Remove(property);
                    border["properties"]!["operation"]!["enum"] = new JsonArray((JsonNode?)"read");
                    border["required"] = new JsonArray((JsonNode?)"target", (JsonNode?)"operation");
                    schema["required"] = new JsonArray((JsonNode?)"action", (JsonNode?)"border");
                }
                readable.Add(new AiToolDefinition { Type = tool.Type, Function = new AiToolFunctionSchema
                    { Name = name, Description = "Chỉ đọc tài liệu hoặc vùng được yêu cầu.", Parameters = JsonSerializer.SerializeToElement(schema) } });
            }
            return readable;
        }

        public static async Task<HostActionResult> ExecuteToolAsync(
            string toolName,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct = default)
        {
            options ??= new AgentExecutionOptions();
            var host = NormalizeHost(options.Host);
            var requestedHost = GetString(args, "host");
            if (!IsSourceToolAllowed(toolName, host, options.UserGoal) ||
                (requestedHost != null && !string.Equals(NormalizeHost(requestedHost), host, StringComparison.Ordinal)))
                return AgentTargetBlocked(host, "Yêu cầu hiện tại chưa cho phép đọc nguồn hoặc ứng dụng Office này.");
            using var excelWrite = host == "excel" && OfficeAgentLoop.IsWriteTool(toolName) && !IsReadOperation(toolName, args)
                ? ExcelWriteScope.Begin(options.Selection, ExcelWriteScope.RequestsHiddenCells(options.UserGoal)) : null;

            if (options.DryRun)
            {
                return new HostActionResult
                {
                    Success = true,
                    Host = host,
                    Action = toolName,
                    Message = $"Chế độ mô phỏng (Dry-run): Lệnh {toolName} đã được kiểm tra an toàn."
                };
            }

            try
            {
                if (host == "word" && toolName != "write_vba_module" && OfficeAgentLoop.IsWriteTool(toolName) &&
                    !IsReadOperation(toolName, args) && !WordWriteContent.IsCleanPayload(args))
                    return WordWriteContent.Reject(toolName);
                return toolName switch
                {
                    "web_lookup" when options.LookupWebAsync != null && RequestsWebLookup(options.UserGoal) =>
                        new HostActionResult { Success = true, Host = host, Action = toolName,
                            Details = await options.LookupWebAsync(GetString(args, "query") ?? "", ct).ConfigureAwait(false) },
                    "list_open_office_documents" or "read_open_office_document" =>
                        await ExecuteOpenOfficeDocumentToolAsync(toolName, host, args, options, ct).ConfigureAwait(false),
                    "list_open_excel_workbooks" or "read_open_excel_workbook" =>
                        await ExecuteOpenExcelWorkbookToolAsync(toolName, host, args, options, ct).ConfigureAwait(false),
                    "reconcile_excel_tables" => await ExecuteReconciliationAsync(host, args, options, ct).ConfigureAwait(false),
                    "scan_workspace" => await ExecuteScanWorkspaceAsync(host, args, options, ct).ConfigureAwait(false),
                    "inspect_range" => await ExecuteInspectRangeAsync(host, args, options, ct).ConfigureAwait(false),
                    "write_range_data" => await ExecuteWriteRangeDataAsync(host, args, options, ct).ConfigureAwait(false),
                    "rebuild_formatted_document" => await ExecuteRebuildFormattedDocAsync(args, options, ct).ConfigureAwait(false),
                    FormattedWordWrite.ToolName when options.WordAdapter is IFormattedWordHost writer =>
                        await FormattedWordWrite.ExecuteAsync(writer, args, options.Selection?.DocumentKey,
                            options.Confirmed == false ? _ => Task.FromResult(false) : options.RequestUserConfirmation, ct).ConfigureAwait(false),
                    "apply_formula_plan" => await ExecuteApplyFormulaPlanAsync(args, options, ct).ConfigureAwait(false),
                    "apply_styling" => await ExecuteApplyStylingAsync(host, args, options, ct).ConfigureAwait(false),
                    "manage_structure" => await ExecuteManageStructureAsync(host, args, options, ct).ConfigureAwait(false),
                    "edit_word_paragraphs" => await ExecuteEditWordParagraphsAsync(args, options, ct).ConfigureAwait(false),
                    "edit_word_table" => await ExecuteEditWordTableAsync(args, options, ct).ConfigureAwait(false),
                    "format_word_layout" => await ExecuteFormatWordLayoutAsync(args, options, ct).ConfigureAwait(false),
                    "word_review_and_export" => await ExecuteWordReviewAndExportAsync(args, options, ct).ConfigureAwait(false),
                    "insert_word_chart" => await ExecuteInsertWordChartAsync(args, options, ct).ConfigureAwait(false),
                    "insert_word_smartart" => await ExecuteInsertWordSmartArtAsync(args, options, ct).ConfigureAwait(false),
                    "insert_word_shape" => await ExecuteInsertWordShapeAsync(args, options, ct).ConfigureAwait(false),
                    "manage_word_shapes" => await ExecuteManageWordShapesAsync(args, options, ct).ConfigureAwait(false),
                    "insert_word_element" => await ExecuteInsertWordElementAsync(args, options, ct).ConfigureAwait(false),
                    "word_mail_merge" => await ExecuteWordMailMergeAsync(args, options, ct).ConfigureAwait(false),
                    "capture_visual_preview" => await ExecuteCaptureVisualPreviewAsync(host, args, options, ct).ConfigureAwait(false),
                    "list_vba_modules" => await ExecuteListVbaModulesAsync(host, args, options, ct).ConfigureAwait(false),
                    "read_vba_module" => await ExecuteReadVbaModuleAsync(host, args, options, ct).ConfigureAwait(false),
                    "write_vba_module" => await ExecuteWriteVbaModuleAsync(host, args, options, ct).ConfigureAwait(false),
                    "edit_excel_structure" => await ExecuteEditExcelStructureAsync(args, options, ct).ConfigureAwait(false),
                    "insert_excel_chart" => await ExecuteInsertExcelChartAsync(args, options, ct).ConfigureAwait(false),
                    "insert_excel_pivot" => await ExecuteInsertExcelPivotAsync(args, options, ct).ConfigureAwait(false),
                    "manage_excel_shapes" => await ExecuteManageExcelShapesAsync(args, options, ct).ConfigureAwait(false),
                    "excel_review_and_export" => await ExecuteExcelReviewAndExportAsync(args, options, ct).ConfigureAwait(false),
                    "execute_office_script" => new HostActionResult
                    {
                        Success = false,
                        Host = host,
                        SelfCorrectionNeeded = true,
                        ErrorType = "NATIVE_COM_TOOL_REQUIRED",
                        Error = "Phiên bản C# VSTO không chạy mã JavaScript Office.js. Hãy dùng trực tiếp công cụ native: write_range_data, apply_formula_plan, apply_styling, manage_structure hoặc rebuild_formatted_document."
                    },
                    _ => new HostActionResult
                    {
                        Success = false,
                        Host = host,
                        Error = $"Công cụ không được hỗ trợ: {toolName}"
                    }
                };
            }
            catch (Exception ex)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Error = ex.Message
                };
            }
        }

        public static async Task<WordInspectAuditResult> RunDocumentAuditInspectionAsync(
            string? originalText,
            AgentExecutionOptions options,
            CancellationToken ct = default)
        {
            if (options.WordAdapter == null)
            {
                return new WordInspectAuditResult { IsClean = true };
            }

            try
            {
                return await options.WordAdapter.InspectDocumentForAuditAsync(originalText, "Times New Roman", ct).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                return new WordInspectAuditResult
                {
                    IsClean = false,
                    Issues = new List<WordLayoutIssue>
                    {
                        new WordLayoutIssue { Type = "AUDIT_ERROR", Message = ex.Message }
                    },
                    MechanicalIssues = new List<WordLayoutIssue>
                    {
                        new WordLayoutIssue { Type = "AUDIT_ERROR", Message = ex.Message }
                    }
                };
            }
        }

        private static async Task<HostActionResult> ExecuteScanWorkspaceAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (host == "excel")
            {
                if (options.ExcelAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "excel", Error = "Excel COM Adapter chưa sẵn sàng." };
                }
                var sampleRows = GetInt(args, "sampleRows") ?? 5;
                var scan = await options.ExcelAdapter.ScanWorkbookAsync(sampleRows, ct).ConfigureAwait(false);
                if (string.IsNullOrEmpty(scan.Digest))
                {
                    scan.Digest = Excel.WorkbookScanAnalyzer.GenerateWorkbookDigest(scan);
                }
                return new HostActionResult
                {
                    Success = true,
                    Host = "excel",
                    Action = "scan_workspace",
                    Message = scan.Digest,
                    Details = scan
                };
            }

            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Error = "Word COM Adapter chưa sẵn sàng." };
            }
            var wordScan = await options.WordAdapter.ScanDocumentAsync(ct).ConfigureAwait(false);
            return new HostActionResult
            {
                Success = wordScan.Success,
                Host = "word",
                Action = "scan_workspace",
                Message = wordScan.Summary,
                Details = wordScan
            };
        }

        private static async Task<HostActionResult> ExecuteOpenOfficeDocumentToolAsync(
            string action, string host, JsonElement args, AgentExecutionOptions options, CancellationToken ct)
        {
            var connection = options.OpenOfficeDocuments
                ?? throw new InvalidOperationException("Kết nối đọc chéo Office chưa sẵn sàng trong add-in này.");
            var app = GetString(args, "app")?.Trim().ToLowerInvariant();
            if (app != "word" && app != "excel")
                throw new ArgumentException("Chọn ứng dụng nguồn Word hoặc Excel.");
            if (!AgentSourceIntent.RequestsOpenOfficeSource(options.UserGoal, host, app))
                return AgentTargetBlocked(host, "Yêu cầu hiện tại chưa cho phép đọc nguồn " + app + ".");
            var documents = await connection.ListAsync(app, ct).ConfigureAwait(false);
            if (action == "list_open_office_documents")
                return new HostActionResult
                {
                    Success = true, Host = host, Action = action, Details = documents,
                    Message = documents.Count > 0 ? $"Tìm thấy {documents.Count} file nguồn trong {app}."
                        : $"Không tìm thấy file trong {app}. Hãy mở file và kiểm tra add-in nguồn cùng phiên bản."
                };

            var processId = GetInt(args, "processId");
            var documentId = GetString(args, "documentId");
            OpenOfficeDocument? source = null;
            foreach (var document in documents)
                if (document.ProcessId == processId && document.Id == documentId && document.App == app)
                {
                    source = document;
                    break;
                }
            if (source == null)
                throw new ArgumentException("File nguồn đã đóng hoặc ID không khớp. Hãy liệt kê lại.");

            var request = new OpenOfficeReadRequest
            {
                DocumentId = source.Id, SheetName = GetString(args, "sheetName"), Address = GetString(args, "address"),
                StartRow = GetInt(args, "startRow") ?? 1, StartColumn = GetInt(args, "startColumn") ?? 1,
                RowCount = GetInt(args, "rowCount") ?? 50, ColumnCount = GetInt(args, "columnCount") ?? 20,
                StartItem = GetInt(args, "startItem") ?? 1, ItemCount = GetInt(args, "itemCount") ?? 30,
                TableIndex = GetInt(args, "tableIndex")
            };
            if (app == "excel") request.ToExcelRequest();
            var key = (app, source.ProcessId, source.Id);
            if (!options.ApprovedOfficeSources.Contains(key))
            {
                if (options.RequestUserConfirmation == null)
                    return new HostActionResult { Host = host, Action = action, RequiresConfirmation = true,
                        Message = $"Cần xác nhận trước khi đọc {source.Name}." };
                var denied = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    Host = host, ActionType = action, Title = $"Đọc file {app} {source.Name}",
                    PreviewText = $"Phiên Office {source.ProcessId}" + (string.IsNullOrEmpty(source.Folder) ? "" : $" · {source.Folder}"),
                    Warning = "Nội dung được đọc có thể được gửi cho mô hình AI trong lượt chat này.",
                    RequiresExplicitConfirmation = true
                }, ct).ConfigureAwait(false);
                if (denied != null) return denied;
                options.ApprovedOfficeSources.Add(key);
            }

            var result = await connection.ReadAsync(source, request, ct).ConfigureAwait(false);
            result.Action = action;
            if (result.Success)
                result.Details = new { source.App, source.Name, source.ProcessId, source.Id, content = result.Details };
            return result;
        }

        private static async Task<HostActionResult> ExecuteOpenExcelWorkbookToolAsync(
            string toolName, string host, JsonElement args, AgentExecutionOptions options, CancellationToken ct)
        {
            if (host != "excel" || !(options.ExcelAdapter is IOpenExcelWorkbookHost adapter))
                throw new InvalidOperationException("Chức năng này cần Excel desktop.");

            var workbooks = await adapter.ListOpenWorkbooksAsync(ct).ConfigureAwait(false);
            if (toolName == "list_open_excel_workbooks")
                return new HostActionResult { Success = true, Host = host, Action = toolName,
                    Message = $"Có {workbooks.Count} workbook đang mở trong phiên Excel này.",
                    Details = new { count = workbooks.Count, workbooks } };

            var id = GetString(args, "workbookId");
            OpenExcelWorkbook? source = null;
            foreach (var workbook in workbooks)
                if (workbook.Id == id) { source = workbook; break; }
            if (source == null)
                throw new ArgumentException("Workbook không còn mở hoặc ID không hợp lệ. Hãy liệt kê lại workbook.");

            var denied = await ConfirmExcelSourceAsync(host, toolName, source, options, ct).ConfigureAwait(false);
            if (denied != null) return denied;

            var request = new ExcelInspectRequest
            {
                SheetName = GetString(args, "sheetName"),
                TargetAddress = GetString(args, "targetAddress"),
                StartRow = Math.Max(1, GetInt(args, "startRow") ?? 1),
                RowCount = Math.Max(1, Math.Min(100, GetInt(args, "rowCount") ?? 50)),
                StartCol = Math.Max(1, GetInt(args, "startCol") ?? 1),
                ColCount = Math.Max(1, Math.Min(40, GetInt(args, "colCount") ?? 20))
            };
            if (!string.IsNullOrWhiteSpace(request.TargetAddress) &&
                (string.IsNullOrWhiteSpace(request.SheetName) ||
                 !Regex.IsMatch(request.TargetAddress!, @"^\$?[A-Za-z]{1,3}\$?[1-9]\d*(?::\$?[A-Za-z]{1,3}\$?[1-9]\d*)?$")))
                throw new ArgumentException("Vùng đọc phải là địa chỉ A1 trên sheet đã chỉ định.");
            var read = await adapter.ReadOpenWorkbookAsync(source.Id, request, ct).ConfigureAwait(false);
            read.Action = toolName;
            if (read.Success && !string.IsNullOrWhiteSpace(request.SheetName))
                read.Details = new { workbookId = source.Id, workbookName = source.Name, range = read.Details };
            return read;
        }

        private static async Task<HostActionResult?> ConfirmExcelSourceAsync(string host, string toolName,
            OpenExcelWorkbook source, AgentExecutionOptions options, CancellationToken ct)
        {
            if (options.ApprovedExcelSourceIds.Contains(source.Id)) return null;
            if (options.RequestUserConfirmation == null)
                return new HostActionResult { Host = host, Action = toolName, RequiresConfirmation = true,
                    Message = $"Cần xác nhận trước khi đọc {source.Name}." };
            var confirmation = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
            {
                Host = host, ActionType = toolName, Title = $"Đọc workbook {source.Name}",
                Warning = "Nội dung được đọc có thể được gửi cho mô hình AI trong lượt chat này.",
                RequiresExplicitConfirmation = true
            }, ct).ConfigureAwait(false);
            if (confirmation == null) options.ApprovedExcelSourceIds.Add(source.Id);
            return confirmation;
        }

        private static async Task<HostActionResult> ExecuteReconciliationAsync(
            string host, JsonElement args, AgentExecutionOptions options, CancellationToken ct)
        {
            if (host != "excel" || !(options.ExcelAdapter is IExcelReconciliationHost adapter))
                throw new InvalidOperationException("Chức năng đối chiếu cần Excel desktop.");

            ExcelReconciliationSource ReadSource(string name)
            {
                if (!args.TryGetProperty(name, out var source) || source.ValueKind != JsonValueKind.Object)
                    throw new ArgumentException($"Thiếu nguồn {name}.");

                var result = new ExcelReconciliationSource
                {
                    WorkbookId = GetString(source, "workbookId")?.Trim(),
                    SheetName = GetString(source, "sheetName"),
                    Address = GetString(source, "address")?.Trim(),
                    TableName = GetString(source, "tableName")?.Trim(),
                    KeyColumn = GetString(source, "keyColumn")?.Trim() ?? string.Empty,
                    AmountColumn = GetString(source, "amountColumn")?.Trim()
                };
                if (result.KeyColumn.Length == 0 ||
                    (string.IsNullOrEmpty(result.TableName) == string.IsNullOrEmpty(result.Address)) ||
                    (!string.IsNullOrEmpty(result.Address) && string.IsNullOrWhiteSpace(result.SheetName)))
                    throw new ArgumentException($"Nguồn {name} cần cột khóa và đúng một Excel Table hoặc một vùng kèm tên sheet.");
                return result;
            }

            var left = ReadSource("left");
            var right = ReadSource("right");
            if (string.IsNullOrEmpty(left.AmountColumn) != string.IsNullOrEmpty(right.AmountColumn))
                throw new ArgumentException("Chỉ định cột số liệu cho cả hai nguồn để so sánh tổng.");
            var initialWorkbook = options.Selection?.DocumentKey;
            if (!string.IsNullOrEmpty(initialWorkbook))
            {
                if (string.IsNullOrEmpty(left.WorkbookId)) left.WorkbookId = initialWorkbook;
                if (string.IsNullOrEmpty(right.WorkbookId)) right.WorkbookId = initialWorkbook;
            }
            var ids = new[] { left.WorkbookId, right.WorkbookId }.Where(id => !string.IsNullOrEmpty(id) && id != initialWorkbook)
                .Distinct().ToArray();
            if (ids.Length > 0)
            {
                if (!AgentSourceIntent.RequestsOpenOfficeSource(options.UserGoal, host, "excel"))
                    return AgentTargetBlocked(host, "Yêu cầu đối chiếu chưa cho phép đọc workbook khác.");
                if (!(options.ExcelAdapter is IOpenExcelWorkbookHost workbookHost))
                    throw new InvalidOperationException("Không thể xác định workbook nguồn.");
                var workbooks = await workbookHost.ListOpenWorkbooksAsync(ct).ConfigureAwait(false);
                foreach (var id in ids)
                {
                    var source = workbooks.FirstOrDefault(book => book.Id == id) ??
                        throw new ArgumentException("Workbook nguồn không còn mở hoặc ID không hợp lệ.");
                    if (source.Id == initialWorkbook || string.IsNullOrEmpty(initialWorkbook) && source.IsActive) continue;
                    var denied = await ConfirmExcelSourceAsync(host, "reconcile_excel_tables", source, options, ct).ConfigureAwait(false);
                    if (denied != null) return denied;
                }
            }
            return await adapter.ReconcileAsync(left, right, ct).ConfigureAwait(false);
        }

        private static async Task<HostActionResult> ExecuteInspectRangeAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (host == "excel")
            {
                if (options.ExcelAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "excel", Error = "Excel COM Adapter chưa sẵn sàng." };
                }
                var addr = GetString(args, "targetAddress");
                var sheet = GetString(args, "sheetName");
                if (!string.IsNullOrWhiteSpace(sheet) && options.Selection?.SheetName is string activeSheet &&
                    !string.Equals(sheet, activeSheet, StringComparison.OrdinalIgnoreCase) &&
                    options.UserGoal?.IndexOf(sheet, StringComparison.OrdinalIgnoreCase) < 0 &&
                    !AgentSourceIntent.RequestsWorkspaceScan(options.UserGoal, host))
                    return AgentTargetBlocked(host, "Yêu cầu hiện tại chưa chỉ định sheet khác.");
                var startRow = GetInt(args, "startRow");
                var rowCount = GetInt(args, "rowCount");
                var startCol = GetInt(args, "startCol");
                var colCount = GetInt(args, "colCount");
                var includeMetadata = GetBool(args, "includeMetadata");
                var compactFormulas = GetBool(args, "compactFormulas");

                if (startRow.HasValue || rowCount.HasValue || startCol.HasValue || colCount.HasValue || includeMetadata.HasValue || compactFormulas.HasValue)
                {
                    return await options.ExcelAdapter.InspectRangeWithOptionsAsync(new ExcelInspectRequest
                    {
                        SheetName = sheet,
                        TargetAddress = addr,
                        StartRow = Math.Max(1, startRow ?? 1),
                        RowCount = Math.Max(1, rowCount ?? 100),
                        StartCol = Math.Max(1, startCol ?? 1),
                        ColCount = Math.Max(1, colCount ?? 40),
                        IncludeMetadata = includeMetadata ?? false,
                        CompactFormulas = compactFormulas ?? true
                    }, ct).ConfigureAwait(false);
                }

                return await options.ExcelAdapter.InspectRangeAsync(addr, sheet, ct).ConfigureAwait(false);
            }

            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var startParagraph = GetInt(args, "startParagraph");
            var paragraphCount = GetInt(args, "paragraphCount");
            var tableIndex = GetInt(args, "tableIndex");
            var includeTables = GetBool(args, "includeTables");
            var includeHeadersFooters = GetBool(args, "includeHeadersFooters");
            var includeShapes = GetBool(args, "includeShapes");

            var hasRangeParams = startParagraph.HasValue || paragraphCount.HasValue || tableIndex.HasValue ||
                                 includeTables.HasValue || includeHeadersFooters.HasValue || includeShapes.HasValue;

            var info = hasRangeParams
                ? await options.WordAdapter.InspectDocumentRangeAsync(new WordInspectRequest
                {
                    StartParagraph = Math.Max(1, startParagraph ?? 1),
                    ParagraphCount = Math.Max(1, paragraphCount ?? 50),
                    TableIndex = tableIndex,
                    IncludeTables = includeTables ?? tableIndex.HasValue,
                    IncludeHeadersFooters = includeHeadersFooters ?? false,
                    IncludeShapes = includeShapes ?? false
                }, ct).ConfigureAwait(false)
                : await options.WordAdapter.InspectSelectionAndBodyAsync(ct).ConfigureAwait(false);

            return new HostActionResult
            {
                Success = info.Success,
                Host = "word",
                Action = "inspect_range",
                Message = info.Message,
                Details = info
            };
        }

        private static async Task<HostActionResult> ExecuteWriteRangeDataAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (host == "excel")
            {
                if (options.ExcelAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "excel", Error = "Excel COM Adapter chưa sẵn sàng." };
                }
                var matrix = Extract2DStringMatrix(args, "values") ?? Extract2DStringMatrix(args, "data") ?? new List<List<string>>();
                var addr = GetString(args, "targetAddress")?.Replace(" ", string.Empty);
                var sheet = GetString(args, "sheetName");
                var fp = GetString(args, "fingerprint");
                var preserve = GetBool(args, "preserveFormulas") ?? true;
                if (options.ExcelFillTarget is ExcelFillSnapshot fill &&
                    options.ExcelAdapter is IExcelAttachmentFillHost fillHost)
                    return await ExcelAttachmentFill.ExecuteMatrixAsync(args, options, fill, fillHost, matrix, addr, sheet, ct).ConfigureAwait(false);
                if (ExcelFillScope.IsScopedRequest(options.UserGoal))
                    return AgentTargetBlocked("excel", "Không xác định được vùng và sheet Excel đích để ghi an toàn.");
                return await options.ExcelAdapter.UpdateRangeAsync(matrix, fp, preserve, addr, sheet, ct).ConfigureAwait(false);
            }

            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var mode = GetString(args, "mode") ?? "replaceSelection";
            var text = GetString(args, "text") ?? GetString(args, "content") ?? GetString(args, "newText") ?? string.Empty;

            var hasBlocks = args.ValueKind == JsonValueKind.Object && args.TryGetProperty("blocks", out var blocksProp) && blocksProp.ValueKind == JsonValueKind.Array && blocksProp.GetArrayLength() > 0;
            var rebuild = mode == "rebuild_formatted_document" || mode == "rebuildDocument" || hasBlocks;
            var replaceAll = mode == "replaceDocument" || mode == "replaceAll" || mode == "replaceBody";
            if (!rebuild && !replaceAll && mode != "replaceSelection" && mode != "insertAfterSelection" && mode != "replaceExactMatch")
                return InvalidWordContent("write_range_data", "Chế độ ghi Word không hợp lệ.");

            var invalid = rebuild ? InvalidRebuildContent(args, text) :
                !WordWriteContent.IsClean(text) || (mode != "replaceExactMatch" && string.IsNullOrWhiteSpace(text));
            if (invalid) return InvalidWordContent("write_range_data");

            if ((rebuild || replaceAll) && !(options.WordAdapter is IScopedWordWriteHost))
            {
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = mode,
                    IsDocumentEdit = true,
                    RequiresExplicitConfirmation = true,
                    Host = "word",
                    Title = "Xác nhận thay thế toàn bộ tài liệu Word",
                    PreviewText = text.Length > 300 ? text.Substring(0, 300) : text,
                    Warning = "Hành động này sẽ thay thế toàn bộ tài liệu Word. Bạn có chắc chắn muốn áp dụng không?"
                }, ct).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            HostActionResult result;
            if (rebuild)
            {
                result = await RebuildFromArgsAsync(args, text, options, ct).ConfigureAwait(false);
            }
            else if (replaceAll)
            {
                result = await ExecuteWordWriteAsync(options, new WordScopedWrite
                    { Operation = WordWriteOperation.ReplaceDocument, Text = text }, ct).ConfigureAwait(false);
            }
            else if (mode == "replaceExactMatch")
            {
                var findText = GetString(args, "findText") ?? string.Empty;
                result = await options.WordAdapter.ReplaceExactMatchAsync(findText, text, 0, ct).ConfigureAwait(false);
            }
            else if (mode == "insertAfterSelection")
            {
                result = await options.WordAdapter.InsertAfterSelectionAsync(text, ct).ConfigureAwait(false);
            }
            else
            {
                result = await ExecuteWordWriteAsync(options, new WordScopedWrite
                    { Operation = WordWriteOperation.ReplaceSelection, Text = text }, ct).ConfigureAwait(false);
            }

            if (result.Success && !options.DryRun &&
                (!(options.WordAdapter is IScopedWordWriteHost) || mode == "replaceExactMatch" || mode == "insertAfterSelection"))
            {
                return await RunWordPostAuditAndFixAsync(result, options.WordAdapter, ct).ConfigureAwait(false);
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteRebuildFormattedDocAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var text = GetString(args, "text") ?? GetString(args, "content") ?? string.Empty;
            if (InvalidRebuildContent(args, text)) return InvalidWordContent("rebuild_formatted_document");

            if (!(options.WordAdapter is IScopedWordWriteHost))
            {
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = "rebuild_formatted_document",
                    IsDocumentEdit = true,
                    RequiresExplicitConfirmation = true,
                    Host = "word",
                    Title = "Xác nhận dựng lại tài liệu Word theo chuẩn A4",
                    Warning = "Thao tác sẽ tái tạo lại toàn bộ tài liệu Word bằng file OpenXML chuẩn. Bạn có đồng ý áp dụng không?"
                }, ct).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            return await RebuildFromArgsAsync(args, text, options, ct).ConfigureAwait(false);
        }

        private static async Task<HostActionResult> RebuildFromArgsAsync(
            JsonElement args,
            string fallbackText,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            var base64 = GetString(args, "base64");
            byte[] docxBytes;
            if (!string.IsNullOrWhiteSpace(base64))
            {
                docxBytes = Convert.FromBase64String(base64!);
                if (!WordWriteContent.IsCleanDocx(docxBytes)) return WordWriteContent.Reject("rebuild_formatted_document");
            }
            else
            {
                List<SemanticDocxBlock> blocks;
                if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("blocks", out var blocksProp) && blocksProp.ValueKind == JsonValueKind.Array && blocksProp.GetArrayLength() > 0)
                {
                    blocks = JsonSerializer.Deserialize<List<SemanticDocxBlock>>(blocksProp.GetRawText()) ?? new List<SemanticDocxBlock>();
                }
                else
                {
                    blocks = WordDocxRenderer.ParseTextToSemanticBlocks(fallbackText);
                }
                DocxRenderOptions? renderOpts = null;
                if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("options", out var optsEl) && optsEl.ValueKind == JsonValueKind.Object)
                {
                    renderOpts = JsonSerializer.Deserialize<DocxRenderOptions>(optsEl.GetRawText());
                }
                docxBytes = WordDocxRenderer.RenderDocxBytes(blocks, renderOpts);
            }

            var res = await ExecuteWordWriteAsync(options, new WordScopedWrite
                { Operation = WordWriteOperation.RebuildDocument, DocumentBytes = docxBytes }, ct).ConfigureAwait(false);
            if (res.Success && string.IsNullOrEmpty(res.Action))
            {
                res.Action = "rebuild_formatted_document";
            }
            return res;
        }

        private static Task<HostActionResult> ExecuteWordWriteAsync(AgentExecutionOptions options, WordScopedWrite request, CancellationToken ct)
        {
            if (options.WordAdapter is IScopedWordWriteHost scoped)
                return scoped.ExecuteScopedWordWriteAsync(request, options.Selection?.DocumentKey,
                    options.Confirmed == false ? _ => Task.FromResult(false) : options.RequestUserConfirmation, ct);

            var adapter = options.WordAdapter!;
            return request.Operation switch
            {
                WordWriteOperation.ReplaceSelection => adapter.ReplaceSelectionAsync(request.Text, ct),
                WordWriteOperation.ReplaceDocument => adapter.ReplaceDocumentAsync(request.Text, ct),
                WordWriteOperation.RebuildDocument => adapter.RebuildFormattedDocumentAsync(request.DocumentBytes!, ct),
                _ => adapter.EditWordParagraphsAsync(request.Paragraphs!, ct)
            };
        }

        private static async Task<HostActionResult> ExecuteApplyFormulaPlanAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.ExcelAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "excel", Error = "Excel COM Adapter chưa sẵn sàng." };
            }

            var rawFormula = (GetString(args, "formula") ?? string.Empty).Trim();
            if (!string.IsNullOrEmpty(rawFormula) && !rawFormula.StartsWith("=", StringComparison.Ordinal))
            {
                rawFormula = "=" + rawFormula;
            }

            var formulaCheck = ActionSchemaValidator.ValidateSafeFormula(rawFormula);
            if (!formulaCheck.IsValid)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    SelfCorrectionNeeded = true,
                    ErrorType = "UNSAFE_OR_INVALID_FORMULA",
                    Error = formulaCheck.Error
                };
            }

            var isNewCol = GetBool(args, "isNewColumn") ?? false;
            var action = new ExcelFormulaAction
            {
                Type = isNewCol ? "insertExcelColumn" : "writeFormulaPlan",
                SheetName = GetString(args, "sheetName"),
                TargetAddress = GetString(args, "targetAddress"),
                FormulasR1C1 = formulaCheck.Formula,
                Header = GetString(args, "headerTitle") ?? "Cột mới",
                OverwriteMode = GetString(args, "overwriteMode") ?? "all"
            };

            var batch = new List<ExcelFormulaAction> { action };
            if (!isNewCol && options.Selection != null)
            {
                action.ExpectedDocumentKey = options.Selection.DocumentKey;
                action.SheetName ??= options.Selection.SheetName;
                if (string.IsNullOrWhiteSpace(action.SheetName) || string.IsNullOrWhiteSpace(action.TargetAddress))
                    return AgentTargetBlocked("excel", "Hãy xác định sheet và vùng cần ghi công thức.");
                action.PreviewOnly = true;
                var prepared = await options.ExcelAdapter.ApplyFormulaBatchAsync(batch, ct).ConfigureAwait(false);
                if (!(prepared.Details is AgentEditPreview preview) || !prepared.Success)
                    return AgentTargetBlocked("excel", prepared.Error ?? "Chưa tạo được bản xem trước công thức.");
                var confirmation = await ConfirmAgentPreviewAsync(options, "excel", "apply_formula_plan", preview).ConfigureAwait(false);
                if (confirmation != null) return confirmation;
                action.PreviewOnly = false;
                action.ExpectedFingerprint = preview.Fingerprint;
            }
            var res = await options.ExcelAdapter.ApplyFormulaBatchAsync(batch, ct).ConfigureAwait(false);
            if (!res.Success)
            {
                res.SelfCorrectionNeeded = true;
                if (string.IsNullOrEmpty(res.ErrorType)) res.ErrorType = "APPLY_BATCH_FAILED";
                return res;
            }

            if (res.WriteCheck == null && res.Warnings != null)
            {
                var critical = res.Warnings.FindAll(w =>
                    !string.IsNullOrEmpty(w) &&
                    (w.Contains("#N/A") || w.Contains("#VALUE!") || w.Contains("#REF!") || w.Contains("#DIV/0!") || w.Contains("#NAME?")));
                if (critical.Count > 0)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "excel",
                        SelfCorrectionNeeded = true,
                        ErrorType = "FORMULA_EVALUATION_ERROR",
                        ErrorSummary = "Công thức đã áp dụng nhưng phát hiện lỗi tính toán: " + string.Join("; ", critical),
                        Warnings = res.Warnings,
                        Details = res.Details,
                        Recommendation = "Hãy kiểm tra dữ liệu nguồn và nguyên nhân ở các ô lỗi."
                    };
                }
            }

            res.Action = action.Type;
            return res;
        }

        private static async Task<HostActionResult> ExecuteApplyStylingAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (host == "excel")
            {
                if (options.ExcelAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "excel", Error = "Excel COM Adapter chưa sẵn sàng." };
                }
                var onlyConditional = OfficeToolProjection.ConditionalOnly(host, options.UserGoal ?? "");
                if (onlyConditional && !OfficeToolProjection.ValidConditionalArguments(args))
                    return AgentTargetBlocked("excel", "Hãy chỉ định vùng Excel và quy tắc cần thêm. Yêu cầu này không thay đổi định dạng chung.");
                return await options.ExcelAdapter.StandardFormatExcelAsync(new ExcelFormatOptions
                {
                    ConditionalOnly = onlyConditional,
                    SheetName = GetString(args, "sheetName"),
                    FontName = GetString(args, "fontName") ?? "Times New Roman",
                    FontSize = GetDouble(args, "fontSize") ?? 11,
                    Bold = GetBool(args, "bold"),
                    Italic = GetBool(args, "italic"),
                    FontColor = GetString(args, "fontColor") ?? GetString(args, "color"),
                    FillColor = GetString(args, "fillColor"),
                    TargetAddress = GetString(args, "targetAddress"),
                    Align = GetString(args, "align"),
                    CleanSpaces = GetBool(args, "cleanSpaces") ?? false,
                    NumberFormat = GetString(args, "numberFormat"),
                    HorizontalAlign = GetString(args, "horizontalAlign"),
                    VerticalAlign = GetString(args, "verticalAlign"),
                    WrapText = GetBool(args, "wrapText"),
                    ColumnWidth = GetDouble(args, "columnWidth"),
                    RowHeight = GetDouble(args, "rowHeight"),
                    BorderStyle = GetString(args, "borderStyle"),
                    Merge = GetBool(args, "merge"),
                    Unmerge = GetBool(args, "unmerge"),
                    ConditionalFormatType = GetString(args, "conditionalFormatType"),
                    ConditionalFormula1 = GetString(args, "conditionalFormula1"),
                    ConditionalFormula2 = GetString(args, "conditionalFormula2"),
                    ConditionalFillColor = GetString(args, "conditionalFillColor"),
                    ConditionalFontColor = GetString(args, "conditionalFontColor")
                }, ct).ConfigureAwait(false);
            }

            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var scope = GetString(args, "scope") ?? "document";
            var wordOpts = new WordFormatOptions
            {
                FontName = GetString(args, "fontName") ?? "Times New Roman",
                FontSize = GetDouble(args, "fontSize"),
                Bold = GetBool(args, "bold"),
                Italic = GetBool(args, "italic"),
                Align = GetString(args, "align"),
                FontColor = GetString(args, "fontColor") ?? GetString(args, "color"),
                Scope = scope,
                LineSpacing = 18,
                CleanSpaces = GetBool(args, "cleanSpaces") ?? false
            };

            if (string.Equals(scope, "selection", StringComparison.OrdinalIgnoreCase))
            {
                return await options.WordAdapter.FormatSelectionAsync(wordOpts, ct).ConfigureAwait(false);
            }
            return await options.WordAdapter.StandardFormatWordAsync(wordOpts, ct).ConfigureAwait(false);
        }

        private static async Task<HostActionResult> ExecuteManageStructureAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            var actionType = GetString(args, "actionType") ?? string.Empty;
            if (actionType == "createTable")
            {
                var headers = GetStringList(args, "headers");
                if (host == "excel")
                {
                    if (options.ExcelAdapter == null)
                    {
                        return new HostActionResult { Success = false, Host = "excel", Error = "Excel COM Adapter chưa sẵn sàng." };
                    }
                    var rows = Extract2DObjectMatrix(args, "rows");
                    return await options.ExcelAdapter.CreateTableAsync(headers, rows, GetString(args, "tableName"), GetString(args, "sheetName"), ct).ConfigureAwait(false);
                }
                if (options.WordAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "word", Error = "Word COM Adapter chưa sẵn sàng." };
                }
                var strRows = Extract2DStringMatrix(args, "rows") ?? new List<List<string>>();
                return await options.WordAdapter.InsertTableAsync(headers, strRows, GetString(args, "tableTitle"), ct).ConfigureAwait(false);
            }

            if (actionType == "createSheet" || actionType == "renameSheet")
            {
                if (options.ExcelAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "excel", Error = "Excel COM Adapter chưa sẵn sàng." };
                }
                return await options.ExcelAdapter.ManageWorksheetAsync(
                    actionType,
                    GetString(args, "sheetName"),
                    GetString(args, "newSheetName") ?? GetString(args, "newName"),
                    ct).ConfigureAwait(false);
            }

            if (actionType == "setDataValidation")
            {
                if (options.ExcelAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "excel", Error = "Excel COM Adapter chưa sẵn sàng." };
                }
                return await options.ExcelAdapter.ApplyFormulaBatchAsync(new List<ExcelFormulaAction>
                {
                    new ExcelFormulaAction
                    {
                        Type = "setDataValidation",
                        SheetName = GetString(args, "sheetName"),
                        TargetAddress = GetString(args, "targetAddress"),
                        ValidationType = "list",
                        Source = GetString(args, "validationSource") ?? "Có, Không"
                    }
                }, ct).ConfigureAwait(false);
            }

            if (actionType == "autoFilter" || actionType == "freezePanes")
            {
                if (options.ExcelAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "excel", Action = actionType, Error = "Excel COM Adapter chưa sẵn sàng." };
                }

                return await options.ExcelAdapter.ExecuteExcelStructureAsync(new ExcelStructureRequest
                {
                    Action = actionType,
                    SheetName = GetString(args, "sheetName"),
                    TargetAddress = GetString(args, "targetAddress"),
                    Enable = GetBool(args, "enable"),
                    FreezeRow = GetInt(args, "freezeRow"),
                    FreezeCol = GetInt(args, "freezeCol")
                }, ct).ConfigureAwait(false);
            }

            if (actionType == "insertProcessDiagram")
            {
                if (options.WordAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "word", Error = "Word COM Adapter chưa sẵn sàng." };
                }
                var steps = new List<ProcessDiagramStep>();
                if (args.TryGetProperty("diagramSteps", out var stepsEl) && stepsEl.ValueKind == JsonValueKind.Array)
                {
                    steps = JsonSerializer.Deserialize<List<ProcessDiagramStep>>(stepsEl.GetRawText()) ?? new List<ProcessDiagramStep>();
                }
                return await options.WordAdapter.InsertProcessDiagramAsync(GetString(args, "diagramTitle") ?? "Quy trình", steps, ct).ConfigureAwait(false);
            }

            if (actionType == "insertMermaidDiagram")
            {
                var check = ActionSchemaValidator.ValidateMermaidInput(GetString(args, "mermaidCode"));
                if (!check.Valid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = host,
                        Action = "insertMermaidDiagram",
                        SelfCorrectionNeeded = true,
                        Error = check.Error
                    };
                }

                var diagramTitle = GetString(args, "diagramTitle") ?? "Sơ đồ Mermaid";
                var insertIntoDocument = GetBool(args, "insertIntoDocument") ??
                                         (string.Equals(host, "word", StringComparison.OrdinalIgnoreCase) ||
                                          string.Equals(host, "excel", StringComparison.OrdinalIgnoreCase));
                var widthCm = GetDouble(args, "widthCm");
                var heightCm = GetDouble(args, "heightCm");
                var paragraphIndex = GetInt(args, "paragraphIndex");

                if (paragraphIndex.HasValue && paragraphIndex.Value < 1)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = host,
                        Action = "insertMermaidDiagram",
                        SelfCorrectionNeeded = true,
                        Error = "paragraphIndex phải lớn hơn hoặc bằng 1."
                    };
                }

                if (insertIntoDocument && options.RenderMermaidToPngAsync != null)
                {
                    if (string.Equals(host, "word", StringComparison.OrdinalIgnoreCase) && options.WordAdapter != null)
                    {
                        var pngBase64 = await options.RenderMermaidToPngAsync(check.Code!, ct).ConfigureAwait(false);
                        if (!string.IsNullOrWhiteSpace(pngBase64))
                        {
                            var imageReq = new WordInsertImageRequest
                            {
                                Base64Image = pngBase64,
                                AltTextTitle = diagramTitle,
                                WidthCm = widthCm,
                                HeightCm = heightCm,
                                LockAspectRatio = true,
                                Align = "center",
                                WrapType = "inline",
                                ParagraphIndex = paragraphIndex
                            };
                            var insertRes = await options.WordAdapter.InsertImageWithOptionsAsync(imageReq, ct).ConfigureAwait(false);
                            if (!insertRes.Success)
                            {
                                if (string.IsNullOrEmpty(insertRes.Action)) insertRes.Action = "insertMermaidDiagram";
                                if (string.IsNullOrEmpty(insertRes.Host)) insertRes.Host = "word";
                                return insertRes;
                            }

                            return new HostActionResult
                            {
                                Success = true,
                                Host = "word",
                                Action = "insertMermaidDiagram",
                                Message = $"Đã vẽ sơ đồ Mermaid '{diagramTitle}' và chèn thành ảnh vào tài liệu Word.",
                                Details = new
                                {
                                    mermaidCode = check.Code,
                                    title = diagramTitle,
                                    insertedIntoDocument = true,
                                    widthCm,
                                    heightCm,
                                    paragraphIndex,
                                    imageResult = insertRes.Details
                                }
                            };
                        }
                    }
                    else if (string.Equals(host, "excel", StringComparison.OrdinalIgnoreCase) && options.ExcelAdapter != null)
                    {
                        var pngBase64 = await options.RenderMermaidToPngAsync(check.Code!, ct).ConfigureAwait(false);
                        if (!string.IsNullOrWhiteSpace(pngBase64))
                        {
                            var targetCell = GetString(args, "targetCell") ?? GetString(args, "targetAddress");
                            var leftCm = GetDouble(args, "leftCm");
                            var topCm = GetDouble(args, "topCm");
                            var excelReq = new ExcelManageShapesRequest
                            {
                                Action = "insertImage",
                                SheetName = GetString(args, "sheetName"),
                                Base64Image = pngBase64,
                                ShapeName = diagramTitle,
                                TargetCell = targetCell,
                                LeftCm = leftCm,
                                TopCm = topCm,
                                WidthCm = widthCm,
                                HeightCm = heightCm,
                                LockAspectRatio = true
                            };
                            var insertRes = await options.ExcelAdapter.ManageExcelShapesAsync(excelReq, ct).ConfigureAwait(false);
                            if (!insertRes.Success)
                            {
                                if (string.IsNullOrEmpty(insertRes.Action)) insertRes.Action = "insertMermaidDiagram";
                                if (string.IsNullOrEmpty(insertRes.Host)) insertRes.Host = "excel";
                                return insertRes;
                            }

                            return new HostActionResult
                            {
                                Success = true,
                                Host = "excel",
                                Action = "insertMermaidDiagram",
                                Message = $"Đã vẽ sơ đồ Mermaid '{diagramTitle}' và chèn thành ảnh vào trang tính Excel.",
                                Details = new
                                {
                                    mermaidCode = check.Code,
                                    title = diagramTitle,
                                    insertedIntoDocument = true,
                                    widthCm,
                                    heightCm,
                                    targetCell,
                                    imageResult = insertRes.Details
                                }
                            };
                        }
                    }
                }

                return new HostActionResult
                {
                    Success = true,
                    Host = host,
                    Action = "insertMermaidDiagram",
                    Message = "Sơ đồ Mermaid hợp lệ đã sẵn sàng hiển thị.",
                    Details = new { mermaidCode = check.Code, title = diagramTitle }
                };
            }

            if (actionType == "insertImage")
            {
                var imageB64 = GetString(args, "imageBase64") ?? GetString(args, "base64Image") ?? GetString(args, "base64");
                var imagePath = GetString(args, "imagePath")?.Trim();
                var altTextTitle = GetString(args, "altTextTitle");
                var widthCm = GetDouble(args, "widthCm");
                var heightCm = GetDouble(args, "heightCm");
                var lockAspectRatio = GetBool(args, "lockAspectRatio");

                if (string.Equals(host, "excel", StringComparison.OrdinalIgnoreCase))
                {
                    if (options.ExcelAdapter == null)
                    {
                        return new HostActionResult { Success = false, Host = "excel", Action = "insertImage", Error = "Excel COM Adapter chưa sẵn sàng." };
                    }

                    var validationError = ValidateImageInputForHost("excel", "insertImage", imageB64, imagePath);
                    if (validationError != null) return validationError;

                    var excelImgReq = new ExcelManageShapesRequest
                    {
                        Action = "insertImage",
                        SheetName = GetString(args, "sheetName"),
                        Base64Image = string.IsNullOrWhiteSpace(imageB64) ? null : imageB64,
                        ImagePath = string.IsNullOrWhiteSpace(imagePath) ? null : imagePath,
                        ShapeName = altTextTitle,
                        TargetCell = GetString(args, "targetCell") ?? GetString(args, "targetAddress"),
                        LeftCm = GetDouble(args, "leftCm"),
                        TopCm = GetDouble(args, "topCm"),
                        WidthCm = widthCm,
                        HeightCm = heightCm,
                        LockAspectRatio = lockAspectRatio ?? true
                    };
                    var excelImgRes = await options.ExcelAdapter.ManageExcelShapesAsync(excelImgReq, ct).ConfigureAwait(false);
                    if (excelImgRes.Success && string.IsNullOrEmpty(excelImgRes.Action))
                    {
                        excelImgRes.Action = "insertImage";
                    }
                    return excelImgRes;
                }

                if (options.WordAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "word", Action = "insertImage", Error = "Word COM Adapter chưa sẵn sàng." };
                }

                var align = GetString(args, "align");
                var wrapType = GetString(args, "wrapType");
                var paragraphIndex = GetInt(args, "paragraphIndex");

                var wordValidationError = ValidateImageInputForHost("word", "insertImage", imageB64, imagePath);
                if (wordValidationError != null) return wordValidationError;

                if (paragraphIndex.HasValue && paragraphIndex.Value < 1)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "insertImage",
                        SelfCorrectionNeeded = true,
                        Error = "paragraphIndex phải lớn hơn hoặc bằng 1."
                    };
                }

                var hasExtendedOptions = !string.IsNullOrWhiteSpace(imagePath) ||
                                         widthCm.HasValue ||
                                         heightCm.HasValue ||
                                         lockAspectRatio.HasValue ||
                                         !string.IsNullOrWhiteSpace(align) ||
                                         !string.IsNullOrWhiteSpace(wrapType) ||
                                         paragraphIndex.HasValue;

                if (!hasExtendedOptions && !string.IsNullOrWhiteSpace(imageB64))
                {
                    return await options.WordAdapter.InsertImageAsync(imageB64!, altTextTitle, ct).ConfigureAwait(false);
                }

                var imgReq = new WordInsertImageRequest
                {
                    Base64Image = string.IsNullOrWhiteSpace(imageB64) ? null : imageB64,
                    ImagePath = string.IsNullOrWhiteSpace(imagePath) ? null : imagePath,
                    AltTextTitle = altTextTitle,
                    WidthCm = widthCm,
                    HeightCm = heightCm,
                    LockAspectRatio = lockAspectRatio ?? true,
                    Align = align,
                    WrapType = string.IsNullOrWhiteSpace(wrapType) ? "inline" : wrapType!.Trim(),
                    ParagraphIndex = paragraphIndex
                };
                var imgRes = await options.WordAdapter.InsertImageWithOptionsAsync(imgReq, ct).ConfigureAwait(false);
                if (imgRes.Success && string.IsNullOrEmpty(imgRes.Action))
                {
                    imgRes.Action = "insertImage";
                }
                return imgRes;
            }

            if (actionType == "insertDocxSection")
            {
                if (options.WordAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "word", Action = "insertDocxSection", Error = "Word COM Adapter chưa sẵn sàng." };
                }

                var filePath = GetString(args, "filePath")?.Trim();
                if (!string.IsNullOrWhiteSpace(filePath))
                {
                    var pathCheck = ValidateToolFilePath(filePath!, ".docx", ".doc", ".rtf");
                    if (!pathCheck.IsValid)
                    {
                        return new HostActionResult
                        {
                            Success = false,
                            Host = "word",
                            Action = "insertDocxSection",
                            SelfCorrectionNeeded = true,
                            ErrorType = "INVALID_FILE_PATH",
                            Error = pathCheck.Error
                        };
                    }
                }

                var sectionReq = new WordInsertDocxSectionRequest
                {
                    Base64Docx = GetString(args, "base64Docx") ?? GetString(args, "base64"),
                    FilePath = string.IsNullOrWhiteSpace(filePath) ? null : filePath,
                    InsertLocation = GetString(args, "insertLocation") ?? "End",
                    DividerType = GetString(args, "dividerType") ?? "none",
                    AddPageBreak = GetBool(args, "addPageBreak") ?? false,
                    DayHeader = GetString(args, "dayHeader"),
                    InsertSignatureOnly = GetBool(args, "insertSignatureOnly") ?? false,
                    FontName = GetString(args, "fontName") ?? "Times New Roman",
                    FontSize = (float)(GetDouble(args, "fontSize") ?? 14.0)
                };
                if (!string.IsNullOrWhiteSpace(sectionReq.Base64Docx) &&
                    !WordWriteContent.IsCleanDocx(Convert.FromBase64String(sectionReq.Base64Docx!)))
                    return WordWriteContent.Reject("insertDocxSection");
                return await options.WordAdapter.InsertDocxSectionAsync(sectionReq, ct).ConfigureAwait(false);
            }

            return new HostActionResult { Success = false, Error = $"Tác vụ cấu trúc không được hỗ trợ: {actionType}" };
        }

        private static async Task<HostActionResult> ExecuteEditWordParagraphsAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "edit_word_paragraphs", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var action = (GetString(args, "action") ?? "read").Trim();
            var paragraphIndex = GetInt(args, "paragraphIndex") ?? 1;
            var endParagraphIndex = GetInt(args, "endParagraphIndex");
            var text = GetString(args, "text") ?? GetString(args, "content") ?? GetString(args, "newText");

            if (paragraphIndex < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "edit_word_paragraphs",
                    SelfCorrectionNeeded = true,
                    Error = "paragraphIndex phải lớn hơn hoặc bằng 1."
                };
            }

            if (endParagraphIndex.HasValue && endParagraphIndex.Value < paragraphIndex)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "edit_word_paragraphs",
                    SelfCorrectionNeeded = true,
                    Error = "endParagraphIndex phải lớn hơn hoặc bằng paragraphIndex."
                };
            }

            var isMultiDelete = string.Equals(action, "delete", StringComparison.OrdinalIgnoreCase) &&
                                endParagraphIndex.HasValue && endParagraphIndex.Value > paragraphIndex;
            if (isMultiDelete && !(options.WordAdapter is IScopedWordWriteHost))
            {
                var count = endParagraphIndex!.Value - paragraphIndex + 1;
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = "edit_word_paragraphs_delete",
                    IsDocumentEdit = true,
                    Host = "word",
                    Title = $"Xác nhận xóa {count} đoạn văn bản Word",
                    Warning = $"Thao tác sẽ xóa các đoạn từ {paragraphIndex} đến {endParagraphIndex.Value} ({count} đoạn). Bạn có chắc chắn muốn tiếp tục không?"
                }).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            var req = new WordParagraphEditRequest
            {
                Action = action,
                ParagraphIndex = paragraphIndex,
                EndParagraphIndex = endParagraphIndex,
                Text = text,
                StyleName = GetString(args, "styleName"),
                Align = GetString(args, "align")
            };

            var result = await ExecuteWordWriteAsync(options, new WordScopedWrite
                { Operation = WordWriteOperation.EditParagraphs, Paragraphs = PinWordParagraph(req, options) }, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "edit_word_paragraphs";
            }

            var isContentMutation = string.Equals(action, "replace", StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(action, "insertBefore", StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(action, "insertAfter", StringComparison.OrdinalIgnoreCase);

            if (result.Success && !options.DryRun && isContentMutation && !string.IsNullOrEmpty(text) &&
                !(options.WordAdapter is IScopedWordWriteHost))
            {
                return await RunWordPostAuditAndFixAsync(result, options.WordAdapter, ct).ConfigureAwait(false);
            }
            return result;
        }

        private static WordParagraphEditRequest PinWordParagraph(WordParagraphEditRequest request, AgentExecutionOptions options)
        {
            if (string.Equals(request.Action, "read", StringComparison.OrdinalIgnoreCase) ||
                !OfficeToolProjection.SelectedParagraph("word", options.UserGoal ?? "")) return request;
            if (!(options.WordAdapter is IScopedWordWriteHost) || options.Selection?.Start == null ||
                options.Selection.End == null || !string.Equals(request.Action, "replace", StringComparison.OrdinalIgnoreCase) ||
                request.EndParagraphIndex.HasValue && request.EndParagraphIndex.Value != request.ParagraphIndex)
                throw new InvalidOperationException("Chọn một đoạn Word để sửa.");
            request.SelectedStart = options.Selection.Start;
            request.SelectedEnd = options.Selection.End;
            return request;
        }

        private static async Task<HostActionResult> ExecuteEditWordTableAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "edit_word_table", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var action = (GetString(args, "action") ?? "read").Trim();
            var explicitTable = GetInt(args, "tableIndex");
            var tableIndex = explicitTable ?? 1;
            if (tableIndex < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "edit_word_table",
                    SelfCorrectionNeeded = true,
                    Error = "tableIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var column = GetInt(args, "column");
            var columnText = GetString(args, "columnText");
            var deleting = string.Equals(action, "deleteColumn", StringComparison.OrdinalIgnoreCase);
            var sorting = string.Equals(action, "sortRows", StringComparison.OrdinalIgnoreCase);
            var useSelection = deleting && AgentSelection.IsSelectionRequest(options.UserGoal);
            var sortSelection = sorting && AgentSelection.IsSelectionRequest(options.UserGoal);
            if (sorting && sortSelection)
            {
                var captured = options.Selection;
                if (captured?.TableIndex == null || explicitTable.HasValue && explicitTable != captured.TableIndex)
                    return AgentTargetBlocked("word", "Đặt con trỏ trong đúng bảng cần sắp xếp và chỉ rõ dải hàng.");
                tableIndex = captured.TableIndex.Value;
            }
            else if (sorting && !explicitTable.HasValue)
                return AgentTargetBlocked("word", "Cần chỉ rõ bảng và dải hàng cần sắp xếp.");
            if (useSelection)
            {
                if (options.Selection == null)
                    return AgentTargetBlocked("word", "Chưa chụp được vùng chọn Word.");
                var tableInGoal = Regex.Match(options.UserGoal ?? "", @"\bbảng\s*#?\s*(\d+)\b", RegexOptions.IgnoreCase);
                var columnInGoal = Regex.Match(options.UserGoal ?? "", @"\bcột\s+(?:số\s+)?(\d+)\b", RegexOptions.IgnoreCase);
                var requestedTable = int.TryParse(tableInGoal.Groups[1].Value, out var tableNumber) ? (int?)tableNumber : explicitTable;
                var requestedColumn = int.TryParse(columnInGoal.Groups[1].Value, out var columnNumber) ? (int?)columnNumber : column;
                var error = options.Selection.ResolveWord(requestedTable, requestedColumn, out tableIndex, out column);
                if (error.Length > 0 || explicitTable.HasValue && explicitTable.Value != tableIndex)
                    return AgentTargetBlocked("word", error.Length > 0 ? error : "Chỉ số bảng không khớp vùng chọn.");
            }

            if (deleting)
            {
                if (!string.IsNullOrWhiteSpace(columnText))
                {
                    var read = await options.WordAdapter.EditWordTableAsync(
                        new WordTableEditRequest { Action = "read", TableIndex = tableIndex }, ct).ConfigureAwait(false);
                    if (!read.Success) return read;
                    try
                    {
                        if (!(read.Details is WordTableData table))
                            throw new InvalidOperationException("Không đọc được lưới để xác định cột. Hãy hỏi người dùng chọn số cột.");
                        var resolved = WordTableGrid.ResolveColumn(table, columnText!);
                        if (column.HasValue && column.Value != resolved)
                            throw new InvalidOperationException($"Nhãn “{columnText}” ở cột {resolved}, khác với số cột đã chọn. Hãy xác nhận lại cột cần xóa.");
                        column = resolved;
                    }
                    catch (InvalidOperationException ex)
                    {
                        return new HostActionResult { Host = "word", Action = action, ErrorType = "WordTableColumnSelection", Error = ex.Message };
                    }
                }
                if (options.Selection == null)
                {
                    var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                    {
                    ActionType = "edit_word_table_deleteColumn",
                    IsDocumentEdit = true,
                    Host = "word",
                    Title = $"Xác nhận xóa cột {(column.HasValue ? column.Value.ToString() : string.Empty)} của bảng {tableIndex}".Trim(),
                    Warning = $"Thao tác sẽ xóa vĩnh viễn một cột khỏi bảng #{tableIndex} trong tài liệu Word. Bạn có chắc chắn muốn thực hiện không?"
                }).ConfigureAwait(false);
                    if (confirm != null) return confirm;
                }
            }

            List<string>? rowValues = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("rowValues", out var rvEl) && rvEl.ValueKind == JsonValueKind.Array)
            {
                rowValues = GetStringList(args, "rowValues");
            }

            var req = new WordTableEditRequest
            {
                Action = action,
                TableIndex = tableIndex,
                Row = GetInt(args, "row"),
                Column = column,
                ColumnText = columnText,
                EndRow = GetInt(args, "endRow"),
                EndColumn = GetInt(args, "endColumn"),
                ExpectedCheckpointFingerprint = sorting ? options.SortCheckpointFingerprint : null,
                SortUnit = GetString(args, "sortUnit"),
                SortDirection = GetString(args, "sortDirection"),
                SortKeyType = GetString(args, "sortKeyType"),
                SortColumns = ReadSortNumbers(args, "sortColumns"),
                SortOrder = ReadSortNumbers(args, "sortOrder"),
                SplitRows = GetInt(args, "splitRows"),
                SplitColumns = GetInt(args, "splitColumns"),
                Text = GetString(args, "text"),
                RowValues = rowValues,
                ColumnWidthCm = GetDouble(args, "columnWidthCm"),
                Align = GetString(args, "align"),
                Borders = GetBool(args, "borders"),
                ShadingHex = GetString(args, "shadingHex"),
                Bold = GetBool(args, "bold"),
                HeaderRow = GetBool(args, "headerRow")
            };

            if (sorting && (options.Selection == null || options.RequestUserConfirmation == null))
                return AgentTargetBlocked("word", "Cần xác minh tài liệu và xác nhận bản xem trước sắp xếp.");
            if ((deleting || sorting) && options.Selection != null)
            {
                req.ExpectedDocumentKey = options.Selection.DocumentKey;
                req.ExpectedTargetKey = useSelection || sortSelection ? options.Selection.TargetKey : null;
                req.PreviewOnly = true;
                var prepared = await options.WordAdapter.EditWordTableAsync(req, ct).ConfigureAwait(false);
                if (!(prepared.Details is AgentEditPreview preview) || !prepared.Success)
                    return AgentTargetBlocked("word", prepared.Error ?? "Chưa tạo được bản xem trước Word.");
                var confirm = await ConfirmAgentPreviewAsync(options, "word",
                    sorting ? "edit_word_table_sortRows" : "edit_word_table_deleteColumn", preview).ConfigureAwait(false);
                if (confirm != null) return confirm;
                req.PreviewOnly = false;
                req.ExpectedFingerprint = preview.Fingerprint;
            }
            var result = await options.WordAdapter.EditWordTableAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "edit_word_table";
            }
            return result;
        }

        private static List<int>? ReadSortNumbers(JsonElement args, string name)
        {
            if (args.ValueKind != JsonValueKind.Object || !args.TryGetProperty(name, out var list)) return null;
            if (list.ValueKind != JsonValueKind.Array) return new List<int> { 0 };
            var result = new List<int>();
            foreach (var item in list.EnumerateArray())
                result.Add(item.ValueKind == JsonValueKind.Number && item.TryGetInt32(out var number) ? number : 0);
            return result;
        }

        private static async Task<HostActionResult> ExecuteFormatWordLayoutAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "format_word_layout", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var req = new WordLayoutActionRequest
            {
                Action = (GetString(args, "action") ?? "pageSetup").Trim(),
                Border = args.TryGetProperty("border", out var border) && border.ValueKind != JsonValueKind.Null
                    ? JsonSerializer.Deserialize<WordBorderRequest>(border.GetRawText(), CaseInsensitiveJsonOptions)
                    : null,
                SectionIndex = GetInt(args, "sectionIndex"),
                PaperSize = GetString(args, "paperSize"),
                Orientation = GetString(args, "orientation"),
                MarginTopCm = GetDouble(args, "marginTopCm"),
                MarginBottomCm = GetDouble(args, "marginBottomCm"),
                MarginLeftCm = GetDouble(args, "marginLeftCm"),
                MarginRightCm = GetDouble(args, "marginRightCm"),
                Target = GetString(args, "target"),
                Text = GetString(args, "text"),
                Align = GetString(args, "align"),
                AddPageNumber = GetBool(args, "addPageNumber"),
                DifferentFirstPage = GetBool(args, "differentFirstPage"),
                BreakType = GetString(args, "breakType"),
                ParagraphIndex = GetInt(args, "paragraphIndex"),
                EndParagraphIndex = GetInt(args, "endParagraphIndex"),
                StyleName = GetString(args, "styleName"),
                ListType = GetString(args, "listType"),
                DisplayText = GetString(args, "displayText"),
                Url = GetString(args, "url"),
                BookmarkName = GetString(args, "bookmarkName"),
                ActionMode = GetString(args, "actionMode"),
                MaxHeadingLevel = GetInt(args, "maxHeadingLevel")
            };

            if (req.Action.Equals("border", StringComparison.OrdinalIgnoreCase) && AgentSelection.IsSelectionRequest(options.UserGoal))
            {
                if (req.Border == null || options.Selection?.Start == null || options.Selection.End == null ||
                    req.ParagraphIndex.HasValue || req.EndParagraphIndex.HasValue || req.Border.TableIndex.HasValue ||
                    req.Border.Row.HasValue || req.Border.Column.HasValue || req.Border.ShapeIndex.HasValue ||
                    !Regex.IsMatch(req.Border.Target ?? string.Empty, @"\A(?:paragraph|table|cell)\z", RegexOptions.IgnoreCase))
                    return AgentTargetBlocked("word", "Hãy chọn đúng đoạn, bảng hoặc ô và dùng đích theo vùng chọn đã gửi.");
                req.BorderSelection = options.Selection;
            }
            var result = await options.WordAdapter.ApplyWordLayoutActionAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "format_word_layout";
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteWordReviewAndExportAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "word_review_and_export", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var action = (GetString(args, "action") ?? "listComments").Trim();
            var commentIndex = GetInt(args, "commentIndex");
            var revisionIndex = GetInt(args, "revisionIndex");
            var decision = GetString(args, "decision");
            var outputPath = GetString(args, "outputPath");
            var overwriteExisting = GetBool(args, "overwriteExisting") ?? false;

            if (string.Equals(action, "deleteComment", StringComparison.OrdinalIgnoreCase) &&
                (!commentIndex.HasValue || commentIndex.Value <= 0))
            {
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = "word_delete_all_comments",
                    IsDocumentEdit = true,
                    Host = "word",
                    Title = "Xác nhận xóa toàn bộ nhận xét (Comments)",
                    Warning = "commentIndex chưa được chỉ định hoặc <= 0 nên thao tác này sẽ xóa TẤT CẢ comment trong tài liệu Word. Bạn có chắc chắn muốn tiếp tục không?"
                }).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            if (string.Equals(action, "resolveRevision", StringComparison.OrdinalIgnoreCase) &&
                (!revisionIndex.HasValue || revisionIndex.Value <= 0))
            {
                var decLabel = string.IsNullOrWhiteSpace(decision) ? "accept" : decision!.Trim();
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = "word_resolve_all_revisions",
                    IsDocumentEdit = true,
                    Host = "word",
                    Title = $"Xác nhận {decLabel} toàn bộ Track Changes",
                    Warning = $"revisionIndex chưa được chỉ định hoặc <= 0 nên thao tác này sẽ {decLabel} TẤT CẢ thay đổi (Track Changes) trong tài liệu. Bạn có chắc chắn muốn tiếp tục không?"
                }).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            var isExportPdf = string.Equals(action, "exportPdf", StringComparison.OrdinalIgnoreCase);
            var isSaveDoc = string.Equals(action, "saveDocument", StringComparison.OrdinalIgnoreCase);

            if (isExportPdf && string.IsNullOrWhiteSpace(outputPath))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "word_review_and_export",
                    SelfCorrectionNeeded = true,
                    ErrorType = "MISSING_OUTPUT_PATH",
                    Error = "Cần chỉ định rõ đường dẫn file PDF đích (outputPath) để xuất PDF."
                };
            }

            if ((isExportPdf || isSaveDoc) && !string.IsNullOrWhiteSpace(outputPath))
            {
                var trimmedPath = outputPath!.Trim();
                var allowedExts = isExportPdf
                    ? new[] { ".pdf" }
                    : new[] { ".docx", ".doc", ".docm", ".rtf" };

                var pathCheck = ValidateToolFilePath(trimmedPath, allowedExts);
                if (!pathCheck.IsValid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "word_review_and_export",
                        SelfCorrectionNeeded = true,
                        ErrorType = "INVALID_OUTPUT_PATH",
                        Error = pathCheck.Error
                    };
                }

                var checkFullPath = pathCheck.FullPath;
                if (!string.IsNullOrWhiteSpace(checkFullPath) && File.Exists(checkFullPath) && !overwriteExisting)
                {
                    var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                    {
                        ActionType = $"word_overwrite_{action}",
                        Host = "word",
                        Title = "Xác nhận ghi đè file đã tồn tại",
                        PreviewText = checkFullPath,
                        Warning = $"File '{checkFullPath}' đã tồn tại. Bạn có đồng ý ghi đè không?"
                    }).ConfigureAwait(false);
                    if (confirm != null) return confirm;
                    overwriteExisting = true;
                }
            }

            var req = new WordReviewActionRequest
            {
                Action = action,
                ParagraphIndex = GetInt(args, "paragraphIndex"),
                Text = GetString(args, "text"),
                Author = GetString(args, "author"),
                CommentIndex = commentIndex,
                Enabled = GetBool(args, "enabled"),
                Decision = decision,
                RevisionIndex = revisionIndex,
                OutputPath = outputPath,
                OverwriteExisting = overwriteExisting
            };

            var result = await options.WordAdapter.ExecuteWordReviewOrExportAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "word_review_and_export";
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteInsertWordChartAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "insert_word_chart", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var chartType = (GetString(args, "chartType") ?? "column").Trim();
            var allowedChartTypes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "column", "bar", "line", "pie", "area", "scatter", "doughnut"
            };
            if (!allowedChartTypes.Contains(chartType))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_chart",
                    SelfCorrectionNeeded = true,
                    Error = $"Loại biểu đồ '{chartType}' không hợp lệ. Chỉ hỗ trợ: column, bar, line, pie, area, scatter, doughnut."
                };
            }

            var paragraphIndex = GetInt(args, "paragraphIndex");
            if (paragraphIndex.HasValue && paragraphIndex.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_chart",
                    SelfCorrectionNeeded = true,
                    Error = "paragraphIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var categories = GetStringList(args, "categories");
            var series = new List<WordChartSeries>();
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("series", out var seriesEl) && seriesEl.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in seriesEl.EnumerateArray())
                {
                    if (item.ValueKind != JsonValueKind.Object) continue;
                    var sName = GetString(item, "name") ?? $"Chuỗi {series.Count + 1}";
                    var values = new List<double>();
                    if (item.TryGetProperty("values", out var valsEl) && valsEl.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var v in valsEl.EnumerateArray())
                        {
                            if (v.ValueKind == JsonValueKind.Number && v.TryGetDouble(out var d))
                            {
                                values.Add(d);
                            }
                            else if (v.ValueKind == JsonValueKind.String &&
                                     double.TryParse(v.GetString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var parsed))
                            {
                                values.Add(parsed);
                            }
                        }
                    }
                    series.Add(new WordChartSeries { Name = sName, Values = values });
                }
            }

            if (series.Count == 0)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_chart",
                    SelfCorrectionNeeded = true,
                    ErrorType = "MISSING_CHART_SERIES",
                    Error = "Biểu đồ cần ít nhất một chuỗi dữ liệu (series) với mảng values."
                };
            }

            var req = new WordChartRequest
            {
                ChartType = chartType,
                Title = GetString(args, "title"),
                Categories = categories,
                Series = series,
                ShowLegend = GetBool(args, "showLegend") ?? true,
                ShowDataLabels = GetBool(args, "showDataLabels") ?? false,
                CategoryAxisTitle = GetString(args, "categoryAxisTitle"),
                ValueAxisTitle = GetString(args, "valueAxisTitle"),
                WidthCm = GetDouble(args, "widthCm"),
                HeightCm = GetDouble(args, "heightCm"),
                ParagraphIndex = paragraphIndex
            };

            var result = await options.WordAdapter.InsertChartAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "insert_word_chart";
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteInsertWordSmartArtAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "insert_word_smartart", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var layout = (GetString(args, "layout") ?? "hierarchy").Trim();
            var allowedLayouts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "hierarchy", "orgChart", "horizontalHierarchy", "labeledHierarchy", "process", "cycle", "list"
            };
            if (!allowedLayouts.Contains(layout))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_smartart",
                    SelfCorrectionNeeded = true,
                    Error = $"Bố cục SmartArt '{layout}' không hợp lệ. Chỉ hỗ trợ: hierarchy, orgChart, horizontalHierarchy, labeledHierarchy, process, cycle, list."
                };
            }

            var paragraphIndex = GetInt(args, "paragraphIndex");
            if (paragraphIndex.HasValue && paragraphIndex.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_smartart",
                    SelfCorrectionNeeded = true,
                    Error = "paragraphIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var nodes = args.ValueKind == JsonValueKind.Object && args.TryGetProperty("nodes", out var nodesEl) && nodesEl.ValueKind == JsonValueKind.Array
                ? ParseSmartArtNodes(nodesEl)
                : new List<WordSmartArtNode>();

            if (nodes.Count == 0)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_smartart",
                    SelfCorrectionNeeded = true,
                    ErrorType = "MISSING_SMARTART_NODES",
                    Error = "SmartArt cần ít nhất một node trong mảng nodes."
                };
            }

            var req = new WordSmartArtRequest
            {
                Layout = layout,
                Title = GetString(args, "title"),
                Nodes = nodes,
                WidthCm = GetDouble(args, "widthCm"),
                HeightCm = GetDouble(args, "heightCm"),
                ParagraphIndex = paragraphIndex
            };

            var result = await options.WordAdapter.InsertSmartArtAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "insert_word_smartart";
            }
            return result;
        }

        private static List<WordSmartArtNode> ParseSmartArtNodes(JsonElement arrayEl)
        {
            var list = new List<WordSmartArtNode>();
            foreach (var item in arrayEl.EnumerateArray())
            {
                if (item.ValueKind != JsonValueKind.Object) continue;
                List<WordSmartArtNode>? children = null;
                if (item.TryGetProperty("children", out var childrenEl) && childrenEl.ValueKind == JsonValueKind.Array)
                {
                    children = ParseSmartArtNodes(childrenEl);
                }
                list.Add(new WordSmartArtNode
                {
                    Id = GetString(item, "id") ?? string.Empty,
                    Label = GetString(item, "label") ?? GetString(item, "text") ?? GetString(item, "name") ?? string.Empty,
                    ParentId = GetString(item, "parentId"),
                    Children = children
                });
            }
            return list;
        }

        private static async Task<HostActionResult> ExecuteInsertWordShapeAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "insert_word_shape", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var shapeType = (GetString(args, "shapeType") ?? "rectangle").Trim();
            var allowedShapes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "rectangle", "roundedRectangle", "oval", "diamond", "triangle",
                "rightArrow", "leftArrow", "upArrow", "downArrow", "line",
                "textbox", "callout", "flowchartProcess", "flowchartDecision"
            };
            if (!allowedShapes.Contains(shapeType))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_shape",
                    SelfCorrectionNeeded = true,
                    Error = $"Loại hình khối '{shapeType}' không hợp lệ."
                };
            }

            var paragraphIndex = GetInt(args, "paragraphIndex");
            if (paragraphIndex.HasValue && paragraphIndex.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_shape",
                    SelfCorrectionNeeded = true,
                    Error = "paragraphIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var req = new WordShapeRequest
            {
                ShapeType = shapeType,
                Text = GetString(args, "text"),
                LeftCm = GetDouble(args, "leftCm"),
                TopCm = GetDouble(args, "topCm"),
                WidthCm = GetDouble(args, "widthCm"),
                HeightCm = GetDouble(args, "heightCm"),
                EndLeftCm = GetDouble(args, "endLeftCm"),
                EndTopCm = GetDouble(args, "endTopCm"),
                FillHex = GetString(args, "fillHex"),
                LineHex = GetString(args, "lineHex"),
                FontColorHex = GetString(args, "fontColorHex"),
                FontSize = GetDouble(args, "fontSize"),
                Align = GetString(args, "align"),
                WrapType = GetString(args, "wrapType") ?? "inFront",
                ParagraphIndex = paragraphIndex
            };

            var result = await options.WordAdapter.InsertShapeAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "insert_word_shape";
            }
            return result;
        }

        private static readonly JsonSerializerOptions CaseInsensitiveJsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        private static async Task<HostActionResult> ExecuteManageWordShapesAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "manage_word_shapes", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var action = (GetString(args, "action") ?? "list").Trim();
            var allowedActions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "list", "update", "repositionBatch", "reflowToPage", "delete",
                "connect", "readSmartArt", "updateSmartArtNode", "addSmartArtNode", "deleteSmartArtNode"
            };
            if (!allowedActions.Contains(action))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "manage_word_shapes",
                    SelfCorrectionNeeded = true,
                    Error = $"Action '{action}' không hợp lệ cho manage_word_shapes."
                };
            }

            var shapeIndex = GetInt(args, "shapeIndex");
            if (shapeIndex.HasValue && shapeIndex.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "manage_word_shapes",
                    SelfCorrectionNeeded = true,
                    Error = "shapeIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var beginShapeIndex = GetInt(args, "beginShapeIndex");
            var endShapeIndex = GetInt(args, "endShapeIndex");
            var inlineShapeIndex = GetInt(args, "inlineShapeIndex");
            var nodeIndex = GetInt(args, "nodeIndex");
            if ((beginShapeIndex.HasValue && beginShapeIndex.Value < 1) ||
                (endShapeIndex.HasValue && endShapeIndex.Value < 1) ||
                (inlineShapeIndex.HasValue && inlineShapeIndex.Value < 1) ||
                (nodeIndex.HasValue && nodeIndex.Value < 1))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "manage_word_shapes",
                    SelfCorrectionNeeded = true,
                    Error = "beginShapeIndex, endShapeIndex, inlineShapeIndex và nodeIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var targetPage = GetInt(args, "targetPage");
            if (targetPage.HasValue && targetPage.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "manage_word_shapes",
                    SelfCorrectionNeeded = true,
                    Error = "targetPage phải lớn hơn hoặc bằng 1."
                };
            }

            var anchorParagraphIndex = GetInt(args, "anchorParagraphIndex");
            if (anchorParagraphIndex.HasValue && anchorParagraphIndex.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "manage_word_shapes",
                    SelfCorrectionNeeded = true,
                    Error = "anchorParagraphIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var shapeName = GetString(args, "shapeName");
            List<int>? shapeIndices = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("shapeIndices", out var indicesEl) && indicesEl.ValueKind == JsonValueKind.Array)
            {
                shapeIndices = new List<int>();
                foreach (var item in indicesEl.EnumerateArray())
                {
                    if (item.TryGetInt32(out var idx))
                    {
                        shapeIndices.Add(idx);
                    }
                }
            }

            List<WordShapeUpdateItem>? updates = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("updates", out var updatesEl) && updatesEl.ValueKind == JsonValueKind.Array)
            {
                updates = JsonSerializer.Deserialize<List<WordShapeUpdateItem>>(updatesEl.GetRawText(), CaseInsensitiveJsonOptions);
            }

            if (string.Equals(action, "delete", StringComparison.OrdinalIgnoreCase))
            {
                var isDeleteAll = !shapeIndex.HasValue &&
                                  string.IsNullOrWhiteSpace(shapeName) &&
                                  (shapeIndices == null || shapeIndices.Count == 0);
                var isMultiDelete = shapeIndices != null && shapeIndices.Count >= 2;
                if (isDeleteAll || isMultiDelete)
                {
                    var label = isDeleteAll ? "toàn bộ các Shape" : $"{shapeIndices!.Count} Shape";
                    var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                    {
                        ActionType = "manage_word_shapes_delete",
                        IsDocumentEdit = true,
                        Host = "word",
                        Title = $"Xác nhận xóa {label} trong Word",
                        Warning = isDeleteAll
                            ? "Thao tác sẽ xóa toàn bộ các Shape trong tài liệu Word. Bạn có chắc chắn muốn tiếp tục không?"
                            : $"Thao tác sẽ xóa {shapeIndices!.Count} Shape đã chọn khỏi tài liệu Word. Bạn có chắc chắn muốn tiếp tục không?"
                    }).ConfigureAwait(false);
                    if (confirm != null) return confirm;
                }
            }

            var req = new WordManageShapesRequest
            {
                Action = action,
                ShapeIndex = shapeIndex,
                ShapeName = shapeName,
                ShapeIndices = shapeIndices,
                Text = GetString(args, "text"),
                LeftCm = GetDouble(args, "leftCm"),
                TopCm = GetDouble(args, "topCm"),
                WidthCm = GetDouble(args, "widthCm"),
                HeightCm = GetDouble(args, "heightCm"),
                DeltaXCm = GetDouble(args, "deltaXCm"),
                DeltaYCm = GetDouble(args, "deltaYCm"),
                TargetPage = targetPage,
                AnchorParagraphIndex = anchorParagraphIndex,
                FillHex = GetString(args, "fillHex"),
                LineHex = GetString(args, "lineHex"),
                FontColorHex = GetString(args, "fontColorHex"),
                FontSize = GetDouble(args, "fontSize"),
                BeginShapeIndex = beginShapeIndex,
                BeginShapeName = GetString(args, "beginShapeName"),
                EndShapeIndex = endShapeIndex,
                EndShapeName = GetString(args, "endShapeName"),
                BeginSite = GetInt(args, "beginSite"),
                EndSite = GetInt(args, "endSite"),
                InlineShapeIndex = inlineShapeIndex,
                NodeIndex = nodeIndex,
                NodeText = GetString(args, "nodeText"),
                Position = GetString(args, "position"),
                Updates = updates
            };

            var result = await options.WordAdapter.ManageWordShapesAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "manage_word_shapes";
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteCaptureVisualPreviewAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            var target = GetString(args, "target") ?? GetString(args, "targetAddress") ?? GetString(args, "targetPage");
            var sheetName = GetString(args, "sheetName");

            VisualPreviewResult preview;
            if (host == "word")
            {
                if (options.WordAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "word", Action = "capture_visual_preview", Error = "Word COM Adapter chưa sẵn sàng." };
                }
                preview = await options.WordAdapter.CaptureVisualPreviewAsync(target, ct).ConfigureAwait(false);
            }
            else
            {
                if (options.ExcelAdapter == null)
                {
                    return new HostActionResult { Success = false, Host = "excel", Action = "capture_visual_preview", Error = "Excel COM Adapter chưa sẵn sàng." };
                }
                preview = await options.ExcelAdapter.CaptureVisualPreviewAsync(target, sheetName, ct).ConfigureAwait(false);
            }

            var resolvedHost = string.IsNullOrWhiteSpace(preview.Host) ? host : preview.Host;
            var mime = string.IsNullOrWhiteSpace(preview.MimeType) ? "image/png" : preview.MimeType;

            return new HostActionResult
            {
                Success = preview.Success,
                Host = resolvedHost,
                Action = "capture_visual_preview",
                Message = !string.IsNullOrWhiteSpace(preview.Message)
                    ? preview.Message
                    : (preview.Success
                        ? $"Đã chụp ảnh xem trước ({preview.WidthPx}x{preview.HeightPx}px)."
                        : (preview.Error ?? "Không thể chụp ảnh xem trước.")),
                Error = preview.Error,
                TransientImageBase64 = preview.Success ? preview.Base64Image : null,
                TransientImageMimeType = preview.Success ? mime : null,
                Details = new
                {
                    preview.WidthPx,
                    preview.HeightPx,
                    preview.PageNumber,
                    preview.ScopeDescription,
                    hasImage = !string.IsNullOrWhiteSpace(preview.Base64Image)
                }
            };
        }

        private static async Task<HostActionResult> ExecuteWordMailMergeAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "word_mail_merge", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var outputMode = (GetString(args, "outputMode") ?? "combinedDocx").Trim();
            var allowedModes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "combinedDocx", "combinedPdf", "separateDocx", "separatePdf", "insertIntoActive"
            };
            if (!allowedModes.Contains(outputMode))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "word_mail_merge",
                    SelfCorrectionNeeded = true,
                    Error = $"outputMode '{outputMode}' không hợp lệ. Chỉ hỗ trợ: combinedDocx, combinedPdf, separateDocx, separatePdf, insertIntoActive."
                };
            }

            var templatePath = GetString(args, "templatePath")?.Trim();
            if (!string.IsNullOrWhiteSpace(templatePath))
            {
                var tplCheck = ValidateToolFilePath(templatePath, ".docx");
                if (!tplCheck.IsValid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "word_mail_merge",
                        SelfCorrectionNeeded = true,
                        ErrorType = "INVALID_TEMPLATE_PATH",
                        Error = tplCheck.Error
                    };
                }
                if (!string.IsNullOrWhiteSpace(tplCheck.FullPath))
                {
                    templatePath = tplCheck.FullPath;
                }
            }

            var dataFilePath = GetString(args, "dataFilePath")?.Trim();
            if (!string.IsNullOrWhiteSpace(dataFilePath))
            {
                var dataCheck = ValidateToolFilePath(dataFilePath, ".xlsx", ".xlsm", ".csv", ".txt");
                if (!dataCheck.IsValid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "word_mail_merge",
                        SelfCorrectionNeeded = true,
                        ErrorType = "INVALID_DATA_PATH",
                        Error = dataCheck.Error
                    };
                }
                if (!string.IsNullOrWhiteSpace(dataCheck.FullPath))
                {
                    dataFilePath = dataCheck.FullPath;
                }
            }

            var records = ParseMailMergeRecords(args);
            if (string.IsNullOrWhiteSpace(dataFilePath) && (records == null || records.Count == 0))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "word_mail_merge",
                    SelfCorrectionNeeded = true,
                    ErrorType = "MISSING_MERGE_DATA",
                    Error = "Cần chỉ định 'dataFilePath' (.xlsx, .csv, .txt) hoặc truyền mảng 'records' để trộn thư."
                };
            }

            var outputPath = GetString(args, "outputPath")?.Trim();
            var outputDirectory = GetString(args, "outputDirectory")?.Trim();
            var overwriteExisting = GetBool(args, "overwriteExisting") ?? false;

            var isCombined = string.Equals(outputMode, "combinedDocx", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(outputMode, "combinedPdf", StringComparison.OrdinalIgnoreCase);
            var isSeparate = string.Equals(outputMode, "separateDocx", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(outputMode, "separatePdf", StringComparison.OrdinalIgnoreCase);
            var isInsertActive = string.Equals(outputMode, "insertIntoActive", StringComparison.OrdinalIgnoreCase);

            if (isCombined)
            {
                if (string.IsNullOrWhiteSpace(outputPath))
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "word_mail_merge",
                        SelfCorrectionNeeded = true,
                        ErrorType = "MISSING_OUTPUT_PATH",
                        Error = $"Cần chỉ định rõ 'outputPath' cho chế độ '{outputMode}'."
                    };
                }

                var ext = string.Equals(outputMode, "combinedPdf", StringComparison.OrdinalIgnoreCase) ? ".pdf" : ".docx";
                var outCheck = ValidateToolFilePath(outputPath, ext);
                if (!outCheck.IsValid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "word_mail_merge",
                        SelfCorrectionNeeded = true,
                        ErrorType = "INVALID_OUTPUT_PATH",
                        Error = outCheck.Error
                    };
                }
                if (!string.IsNullOrWhiteSpace(outCheck.FullPath))
                {
                    outputPath = outCheck.FullPath;
                }

                if (!string.IsNullOrWhiteSpace(outCheck.FullPath) && File.Exists(outCheck.FullPath) && !overwriteExisting)
                {
                    var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                    {
                        ActionType = "word_mail_merge_overwrite",
                        Host = "word",
                        Title = "Xác nhận ghi đè file kết quả trộn thư",
                        PreviewText = outCheck.FullPath,
                        Warning = $"File '{outCheck.FullPath}' đã tồn tại. Bạn có đồng ý ghi đè không?"
                    }).ConfigureAwait(false);
                    if (confirm != null) return confirm;
                    overwriteExisting = true;
                }
            }
            else if (isSeparate)
            {
                if (string.IsNullOrWhiteSpace(outputDirectory))
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "word_mail_merge",
                        SelfCorrectionNeeded = true,
                        ErrorType = "MISSING_OUTPUT_DIRECTORY",
                        Error = $"Cần chỉ định rõ 'outputDirectory' cho chế độ '{outputMode}'."
                    };
                }

                var dirCheck = ValidateToolDirectoryPath(outputDirectory);
                if (!dirCheck.IsValid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "word_mail_merge",
                        SelfCorrectionNeeded = true,
                        ErrorType = "INVALID_OUTPUT_DIRECTORY",
                        Error = dirCheck.Error
                    };
                }
                if (!string.IsNullOrWhiteSpace(dirCheck.FullPath))
                {
                    outputDirectory = dirCheck.FullPath;
                }

                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = "word_mail_merge_separate",
                    Host = "word",
                    Title = $"Xác nhận xuất hàng loạt file ({outputMode})",
                    PreviewText = outputDirectory,
                    Warning = $"Thao tác sẽ tạo nhiều file kết quả trộn thư trong thư mục '{outputDirectory}'. Bạn có chắc chắn muốn tiếp tục không?"
                }).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }
            else if (isInsertActive)
            {
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = "word_mail_merge_insert_active",
                    IsDocumentEdit = true,
                    Host = "word",
                    Title = "Xác nhận trộn thư chèn trực tiếp vào tài liệu Word đang mở",
                    Warning = "Thao tác sẽ chèn nội dung trộn thư hàng loạt vào tài liệu Word đang mở. Bạn có chắc chắn muốn tiếp tục không?"
                }).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            var req = new WordMailMergeRequest
            {
                TemplatePath = string.IsNullOrWhiteSpace(templatePath) ? null : templatePath,
                DataFilePath = string.IsNullOrWhiteSpace(dataFilePath) ? null : dataFilePath,
                Records = records,
                OutputMode = outputMode,
                OutputPath = string.IsNullOrWhiteSpace(outputPath) ? null : outputPath,
                OutputDirectory = string.IsNullOrWhiteSpace(outputDirectory) ? null : outputDirectory,
                FileNamePattern = GetString(args, "fileNamePattern"),
                SeparatorType = GetString(args, "separatorType") ?? "sectionBreak",
                OverwriteExisting = overwriteExisting
            };

            var result = await options.WordAdapter.ExecuteMailMergeAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "word_mail_merge";
            }
            return result;
        }

        private static List<Dictionary<string, string>>? ParseMailMergeRecords(JsonElement args)
        {
            if (args.ValueKind != JsonValueKind.Object ||
                !args.TryGetProperty("records", out var recEl) ||
                recEl.ValueKind != JsonValueKind.Array)
            {
                return null;
            }

            var list = new List<Dictionary<string, string>>();
            foreach (var item in recEl.EnumerateArray())
            {
                if (item.ValueKind != JsonValueKind.Object) continue;
                var row = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var prop in item.EnumerateObject())
                {
                    row[prop.Name] = prop.Value.ValueKind switch
                    {
                        JsonValueKind.String => prop.Value.GetString() ?? string.Empty,
                        JsonValueKind.Null or JsonValueKind.Undefined => string.Empty,
                        _ => prop.Value.ToString()
                    };
                }
                list.Add(row);
            }
            return list;
        }

        private static async Task<HostActionResult> ExecuteInsertWordElementAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.WordAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "word", Action = "insert_word_element", Error = "Word COM Adapter chưa sẵn sàng." };
            }

            var action = (GetString(args, "action") ?? "blankPage").Trim();
            var allowedActions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "equation", "blankPage", "coverPage", "convertTextToTable",
                "crossReference", "symbol", "signatureLine", "insertTextFile"
            };
            if (!allowedActions.Contains(action))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_element",
                    SelfCorrectionNeeded = true,
                    Error = $"Action '{action}' không hợp lệ cho insert_word_element."
                };
            }

            var paragraphIndex = GetInt(args, "paragraphIndex");
            var endParagraphIndex = GetInt(args, "endParagraphIndex");
            if (paragraphIndex.HasValue && paragraphIndex.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_element",
                    SelfCorrectionNeeded = true,
                    Error = "paragraphIndex phải lớn hơn hoặc bằng 1."
                };
            }
            if (endParagraphIndex.HasValue && paragraphIndex.HasValue && endParagraphIndex.Value < paragraphIndex.Value)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_element",
                    SelfCorrectionNeeded = true,
                    Error = "endParagraphIndex phải lớn hơn hoặc bằng paragraphIndex."
                };
            }

            var text = GetString(args, "text");
            if (string.Equals(action, "equation", StringComparison.OrdinalIgnoreCase) && string.IsNullOrWhiteSpace(text))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = "insert_word_element",
                    SelfCorrectionNeeded = true,
                    Error = "Thiếu nội dung biểu thức (text) cho action 'equation'."
                };
            }

            var filePath = GetString(args, "filePath")?.Trim();
            if (string.Equals(action, "insertTextFile", StringComparison.OrdinalIgnoreCase))
            {
                if (string.IsNullOrWhiteSpace(filePath))
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "insert_word_element",
                        SelfCorrectionNeeded = true,
                        ErrorType = "MISSING_FILE_PATH",
                        Error = "Cần chỉ định rõ đường dẫn file (filePath) cho action 'insertTextFile'."
                    };
                }

                var pathCheck = ValidateToolFilePath(filePath!, ".txt", ".docx", ".doc", ".rtf", ".md", ".html", ".htm", ".xml");
                if (!pathCheck.IsValid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "word",
                        Action = "insert_word_element",
                        SelfCorrectionNeeded = true,
                        ErrorType = "INVALID_FILE_PATH",
                        Error = pathCheck.Error
                    };
                }
            }

            var title = GetString(args, "title");
            if (string.Equals(action, "coverPage", StringComparison.OrdinalIgnoreCase))
            {
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = "insert_word_element_coverPage",
                    IsDocumentEdit = true,
                    Host = "word",
                    Title = "Xác nhận chèn trang bìa (Cover Page) đầu tài liệu Word",
                    PreviewText = title,
                    Warning = "Thao tác sẽ chèn một trang bìa mới vào đầu tài liệu Word. Bạn có chắc chắn muốn tiếp tục không?"
                }).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            var req = new WordInsertUtilityRequest
            {
                Action = action,
                ParagraphIndex = paragraphIndex,
                EndParagraphIndex = endParagraphIndex,
                Text = text,
                Title = title,
                Subtitle = GetString(args, "subtitle"),
                Author = GetString(args, "author"),
                Organization = GetString(args, "organization"),
                Year = GetString(args, "year"),
                RoleTitle = GetString(args, "roleTitle"),
                SignerName = GetString(args, "signerName"),
                Separator = GetString(args, "separator"),
                ReferenceType = GetString(args, "referenceType"),
                ReferenceKind = GetString(args, "referenceKind"),
                ReferenceItem = GetInt(args, "referenceItem"),
                BookmarkName = GetString(args, "bookmarkName"),
                SymbolCode = GetInt(args, "symbolCode"),
                FontName = GetString(args, "fontName"),
                FilePath = string.IsNullOrWhiteSpace(filePath) ? null : filePath
            };

            var result = await options.WordAdapter.ExecuteWordInsertUtilityAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "insert_word_element";
            }
            return result;
        }

        private static (bool IsValid, string? FullPath, string? Error) ValidateToolFilePath(
            string? rawPath,
            params string[] allowedExtensions)
        {
            if (string.IsNullOrWhiteSpace(rawPath))
            {
                return (false, null, "Đường dẫn file không được để trống.");
            }

            var trimmed = rawPath!.Trim();
            if (trimmed.StartsWith("\\\\", StringComparison.Ordinal) ||
                trimmed.StartsWith("//", StringComparison.Ordinal))
            {
                return (false, null, "Không cho phép truy cập đường dẫn mạng UNC.");
            }

            var segments = trimmed.Split(new[] { '\\', '/' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var seg in segments)
            {
                if (string.Equals(seg, "..", StringComparison.Ordinal))
                {
                    return (false, null, "Không cho phép đường dẫn chứa ký tự duyệt thư mục ('..').");
                }
            }

            if (Path.IsPathRooted(trimmed))
            {
                string? candidateDir = null;
                try
                {
                    candidateDir = Path.GetDirectoryName(Path.GetFullPath(trimmed));
                }
                catch
                {
                    // WordPathGuard will return the exact invalid path error
                }

                var guard = WordPathGuard.ValidateSafeOutputPath(
                    trimmed,
                    candidateDir,
                    Environment.CurrentDirectory,
                    allowedExtensions);
                return guard.IsValid
                    ? (true, guard.FullPath, null)
                    : (false, null, guard.Error);
            }

            var ext = Path.GetExtension(trimmed);
            foreach (var allowed in allowedExtensions)
            {
                if (string.Equals(ext, allowed, StringComparison.OrdinalIgnoreCase))
                {
                    return (true, null, null);
                }
            }

            return (false, null, $"Phần mở rộng file '{ext}' không hợp lệ. Chỉ chấp nhận: {string.Join(", ", allowedExtensions)}.");
        }

        private static (bool IsValid, string? FullPath, string? Error) ValidateToolDirectoryPath(string? rawDir)
        {
            if (string.IsNullOrWhiteSpace(rawDir))
            {
                return (false, null, "Đường dẫn thư mục không được để trống.");
            }

            var trimmed = rawDir!.Trim();
            if (trimmed.StartsWith("\\\\", StringComparison.Ordinal) ||
                trimmed.StartsWith("//", StringComparison.Ordinal))
            {
                return (false, null, "Không cho phép truy cập đường dẫn mạng UNC.");
            }

            var segments = trimmed.Split(new[] { '\\', '/' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var seg in segments)
            {
                if (string.Equals(seg, "..", StringComparison.Ordinal))
                {
                    return (false, null, "Không cho phép đường dẫn chứa ký tự duyệt thư mục ('..').");
                }
            }

            if (Path.IsPathRooted(trimmed))
            {
                string? candidateDir = null;
                try
                {
                    candidateDir = Path.GetFullPath(trimmed);
                }
                catch
                {
                    // WordPathGuard will return the exact invalid path error
                }

                var guard = WordPathGuard.ValidateSafeOutputDirectory(trimmed, candidateDir, Environment.CurrentDirectory);
                return guard.IsValid
                    ? (true, guard.FullPath, null)
                    : (false, null, guard.Error);
            }

            return (true, null, null);
        }

        private static async Task<HostActionResult> RunWordPostAuditAndFixAsync(
            HostActionResult resultPayload,
            IWordHostAdapter wordAdapter,
            CancellationToken ct)
        {
            try
            {
                var audit = await wordAdapter.AuditWordLayoutAsync("Times New Roman", ct).ConfigureAwait(false);
                if (audit.IsClean)
                {
                    resultPayload.Audit = new WordLayoutAuditSummary { Clean = true };
                    return resultPayload;
                }

                var fixRes = await wordAdapter.LintAndFixWordDocumentAsync("Times New Roman", ct).ConfigureAwait(false);
                resultPayload.Audit = new WordLayoutAuditSummary
                {
                    Clean = fixRes.IsClean,
                    FixedIssues = fixRes.FixedIssues ?? audit.Issues,
                    Issues = fixRes.Issues
                };
                if (!fixRes.IsClean)
                {
                    resultPayload.SelfCorrectionNeeded = true;
                    resultPayload.ErrorType = "WORD_LAYOUT_ISSUES_DETECTED";
                    resultPayload.ErrorSummary = $"Phát hiện {fixRes.Issues.Count} vấn đề bố cục Word chưa tự sửa được.";
                }
                return resultPayload;
            }
            catch
            {
                return resultPayload;
            }
        }

        internal static HostActionResult AgentTargetBlocked(string host, string message) =>
            new HostActionResult { Host = host, ErrorType = "AgentTargetBlocked", Error = message };

        private static Task<HostActionResult?> ConfirmAgentPreviewAsync(AgentExecutionOptions options, string host, string action, AgentEditPreview preview) =>
            options.ReadActiveDocumentKey != null && options.RequestUserConfirmation == null
                ? Task.FromResult<HostActionResult?>(AgentTargetBlocked(host, "Cần hiển thị bản xem trước và xác nhận trước khi ghi."))
                : EnsureConfirmedAsync(options, new AgentConfirmationRequest
            {
                Host = host,
                ActionType = action,
                IsDocumentEdit = true,
                Title = "Xác nhận thay đổi đã xem trước",
                PreviewText = preview.Summary,
                Warning = "Agent chỉ áp dụng nếu tài liệu và vùng đích vẫn khớp bản xem trước."
            });

        private static async Task<HostActionResult?> EnsureConfirmedAsync(AgentExecutionOptions options,
            AgentConfirmationRequest req, CancellationToken ct = default)
        {
            if (options.Confirmed == false)
            {
                return new HostActionResult
                {
                    Success = false,
                    Cancelled = true,
                    Host = req.Host,
                    Action = req.ActionType,
                    Message = string.IsNullOrWhiteSpace(req.Title)
                        ? "Người dùng đã hủy thao tác Word."
                        : $"Người dùng đã hủy thao tác: {req.Title}."
                };
            }

            if (options.RequestUserConfirmation != null)
            {
                var approved = await options.RequestUserConfirmation(req).ConfigureAwait(false);
                if (!approved)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Cancelled = true,
                        Host = req.Host,
                        Action = req.ActionType,
                        Message = string.IsNullOrWhiteSpace(req.Title)
                            ? "Người dùng đã hủy thao tác Word."
                            : $"Người dùng đã hủy thao tác: {req.Title}."
                    };
                }
                if (req.RequiresExplicitConfirmation && options.ReadActiveDocumentKey != null &&
                    (string.IsNullOrEmpty(options.Selection?.DocumentKey) ||
                     !string.Equals(options.Selection!.DocumentKey, await options.ReadActiveDocumentKey(ct).ConfigureAwait(false), StringComparison.Ordinal)))
                    return AgentTargetBlocked(req.Host, "Tài liệu đích đã thay đổi trong lúc chờ xác nhận.");
                return null;
            }

            if (options.Confirmed == true && !req.RequiresExplicitConfirmation) return null;

            if (options.RequireConfirmation || req.RequiresExplicitConfirmation)
            {
                return new HostActionResult
                {
                    Success = false,
                    RequiresConfirmation = true,
                    Host = req.Host,
                    Action = req.ActionType,
                    Message = string.IsNullOrWhiteSpace(req.Title)
                        ? "Thao tác Word yêu cầu người dùng xác nhận trước khi thực thi."
                        : $"Thao tác '{req.Title}' yêu cầu người dùng xác nhận trước khi thực thi."
                };
            }

            return null;
        }

        private static HostActionResult InvalidWordContent(string action, string? message = null)
        {
            var result = WordWriteContent.Reject(action);
            if (message != null) result.Error = message;
            return result;
        }

        private static bool InvalidRebuildContent(JsonElement args, string text)
        {
            if (!string.IsNullOrWhiteSpace(GetString(args, "base64"))) return false;
            if (args.TryGetProperty("blocks", out var blocks) && blocks.ValueKind == JsonValueKind.Array && blocks.GetArrayLength() > 0)
                return !WordWriteContent.IsCleanPayload(args);
            return string.IsNullOrWhiteSpace(text) || !WordWriteContent.IsClean(text);
        }

        private static IVbaHostAdapter? ResolveVbaAdapter(AgentExecutionOptions options) =>
            options.VbaAdapter ?? (options.ExcelAdapter as IVbaHostAdapter) ?? (options.WordAdapter as IVbaHostAdapter);

        private static async Task<HostActionResult> ExecuteListVbaModulesAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            var vba = ResolveVbaAdapter(options);
            if (vba == null)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "list_vba_modules",
                    Error = "Adapter kiểm tra VBA chưa sẵn sàng cho ứng dụng hiện tại."
                };
            }

            var includeCode = GetBool(args, "includeCode") ?? false;
            var scan = await vba.ListVbaModulesAsync(includeCode, ct).ConfigureAwait(false);
            if (!scan.Success)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "list_vba_modules",
                    Error = scan.Error ?? "Không thể đọc danh sách module VBA.",
                    ErrorType = scan.ErrorType,
                    Recommendation = scan.Recommendation,
                    Details = scan
                };
            }

            var lines = new List<string>
            {
                $"Dự án VBA '{scan.ProjectName}' có {scan.Modules.Count} thành phần:"
            };
            foreach (var mod in scan.Modules)
            {
                var procs = mod.Procedures.Count > 0 ? $" | Thủ tục: {string.Join(", ", mod.Procedures)}" : string.Empty;
                lines.Add($"- {mod.Name} ({mod.ComponentType}, {mod.LineCount} dòng){procs}");
                if (includeCode && !string.IsNullOrWhiteSpace(mod.Code))
                {
                    lines.Add("```vba\n" + mod.Code + "\n```");
                }
            }

            return new HostActionResult
            {
                Success = true,
                Host = host,
                Action = "list_vba_modules",
                Message = string.Join("\n", lines),
                Details = scan
            };
        }

        private static async Task<HostActionResult> ExecuteReadVbaModuleAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            var vba = ResolveVbaAdapter(options);
            if (vba == null)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "read_vba_module",
                    Error = "Adapter đọc VBA chưa sẵn sàng."
                };
            }

            var moduleName = GetString(args, "moduleName")?.Trim();
            if (string.IsNullOrWhiteSpace(moduleName))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "read_vba_module",
                    SelfCorrectionNeeded = true,
                    Error = "Thiếu tham số moduleName. Hãy gọi list_vba_modules trước để lấy tên module chính xác."
                };
            }

            var startLine = GetInt(args, "startLine");
            var endLine = GetInt(args, "endLine");
            var read = await vba.ReadVbaModuleAsync(moduleName!, startLine, endLine, ct).ConfigureAwait(false);
            if (!read.Success)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "read_vba_module",
                    SelfCorrectionNeeded = !read.TrustAccessRequired && !read.IsLocked,
                    Error = read.Error ?? $"Không đọc được module '{moduleName}'.",
                    ErrorType = read.ErrorType,
                    Recommendation = read.Recommendation,
                    Details = read
                };
            }

            var header = $"Module '{read.ModuleName}' ({read.ComponentType}, dòng {read.StartLine}-{read.EndLine}/{read.LineCount}):";
            var formattedCode = string.IsNullOrEmpty(read.Code) ? "(Module trống)" : $"```vba\n{read.Code}\n```";
            return new HostActionResult
            {
                Success = true,
                Host = host,
                Action = "read_vba_module",
                Message = $"{header}\n{formattedCode}",
                Details = read
            };
        }

        private static readonly Regex ExplicitVbaRequestRegex = new Regex(
            @"(?<![\p{L}\p{N}_])(?:vba|macros?|module\d*|modules|userform\d*|thisworkbook|thisdocument|scripts?|sub\s+[a-z_]|function\s+[a-z_]|mã\s*vba|viết\s*code|chạy\s*code|hàm\s+tự\s+động)(?![\p{L}\p{N}_])",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

        private static bool HasExplicitVbaRequest(string userGoal) =>
            ExplicitVbaRequestRegex.IsMatch(userGoal);

        private static async Task<HostActionResult> ExecuteWriteVbaModuleAsync(
            string host,
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (!string.IsNullOrWhiteSpace(options.UserGoal) && !HasExplicitVbaRequest(options.UserGoal!))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "write_vba_module",
                    SelfCorrectionNeeded = true,
                    ErrorType = "VBA_NOT_REQUESTED",
                    Error = "Người dùng KHÔNG yêu cầu viết mã VBA/Macro. Hãy dùng công cụ Word native ('inspect_range' với includeShapes=true, 'manage_word_shapes', 'insert_word_smartart', 'insert_word_shape', 'edit_word_paragraphs')."
                };
            }

            var vba = ResolveVbaAdapter(options);
            if (vba == null)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "write_vba_module",
                    Error = "Adapter ghi VBA chưa sẵn sàng."
                };
            }

            var moduleName = GetString(args, "moduleName")?.Trim();
            var code = GetString(args, "code") ?? string.Empty;
            var mode = (GetString(args, "mode") ?? "replace").Trim();
            var startLine = GetInt(args, "startLine");
            var lineCount = GetInt(args, "lineCount");
            var createIfMissing = GetBool(args, "createIfMissing") ?? false;
            var desc = GetString(args, "description")?.Trim();

            if (string.IsNullOrWhiteSpace(moduleName))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "write_vba_module",
                    SelfCorrectionNeeded = true,
                    Error = "Thiếu moduleName."
                };
            }

            // Inspect current project access / previous module content for safe preview
            var existingScan = await vba.ListVbaModulesAsync(includeCode: false, ct).ConfigureAwait(false);
            if (!existingScan.Success)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = "write_vba_module",
                    Error = existingScan.Error ?? "Không thể truy cập VBProject.",
                    ErrorType = existingScan.ErrorType,
                    Recommendation = existingScan.Recommendation,
                    Details = existingScan
                };
            }

            if (options.Confirmed == false)
            {
                return new HostActionResult
                {
                    Success = false,
                    Cancelled = true,
                    Host = host,
                    Action = "write_vba_module",
                    Message = $"Người dùng đã hủy ghi mã VBA cho module '{moduleName}'."
                };
            }

            if (options.RequestUserConfirmation != null)
            {
                var normalizedCode = code.TrimEnd();
                var previewExcerpt = normalizedCode.Length > 1800
                    ? normalizedCode.Substring(0, 1800) + "\n... (đã rút gọn xem trước)"
                    : normalizedCode;
                var warningText = !string.IsNullOrWhiteSpace(desc)
                    ? $"{desc}\n\nLưu ý: Sửa VBA qua COM không hỗ trợ Ctrl+Z trong Office. Add-in sẽ sao lưu code gốc để khôi phục 1 chạm."
                    : "Thao tác này sẽ ghi trực tiếp mã VBA vào VBProject (không dùng Ctrl+Z được). Add-in sẽ tự lưu bản sao dự phòng code gốc.";

                var approved = await options.RequestUserConfirmation(new AgentConfirmationRequest
                {
                    ActionType = "write_vba_module",
                    Host = host,
                    Title = $"Xác nhận {(string.Equals(mode, "create", StringComparison.OrdinalIgnoreCase) ? "tạo mới" : "sửa")} VBA: {moduleName} ({mode})",
                    Warning = warningText,
                    PreviewText = previewExcerpt
                }).ConfigureAwait(false);

                if (!approved)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Cancelled = true,
                        Host = host,
                        Action = "write_vba_module",
                        Message = $"Người dùng đã từ chối ghi mã VBA vào module '{moduleName}'."
                    };
                }
            }
            else if (options.RequireConfirmation && options.Confirmed != true)
            {
                return new HostActionResult
                {
                    Success = false,
                    RequiresConfirmation = true,
                    Host = host,
                    Action = "write_vba_module",
                    Message = $"Ghi mã VBA vào '{moduleName}' yêu cầu xác nhận từ người dùng."
                };
            }

            var writeReq = new VbaWriteRequest
            {
                ModuleName = moduleName!,
                Mode = mode,
                Code = code,
                StartLine = startLine,
                LineCount = lineCount,
                CreateIfMissing = createIfMissing
            };

            return await vba.WriteVbaModuleAsync(writeReq, ct).ConfigureAwait(false);
        }

        private static HostActionResult? ValidateImageInputForHost(
            string host,
            string action,
            string? imageB64,
            string? imagePath)
        {
            if (string.IsNullOrWhiteSpace(imageB64) && string.IsNullOrWhiteSpace(imagePath))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = host,
                    Action = action,
                    SelfCorrectionNeeded = true,
                    Error = "Thiếu dữ liệu ảnh (imageBase64/base64Image hoặc imagePath)."
                };
            }

            if (!string.IsNullOrWhiteSpace(imagePath))
            {
                var pathCheck = ValidateToolFilePath(imagePath!, ".png", ".jpg", ".jpeg", ".bmp", ".gif");
                if (!pathCheck.IsValid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = host,
                        Action = action,
                        SelfCorrectionNeeded = true,
                        ErrorType = "INVALID_IMAGE_PATH",
                        Error = pathCheck.Error
                    };
                }
            }

            return null;
        }

        private static async Task<HostActionResult> ExecuteEditExcelStructureAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.ExcelAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "excel", Action = "edit_excel_structure", Error = "Excel COM Adapter chưa sẵn sàng." };
            }

            var action = (GetString(args, "action") ?? string.Empty).Trim();
            var allowedActions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "insertRows", "deleteRows", "insertColumns", "deleteColumns",
                "hideRows", "showRows", "hideColumns", "showColumns",
                "copySheet", "deleteSheet", "setSheetVisibility",
                "autoFilter", "freezePanes", "sortRange", "removeDuplicates", "findReplace",
                "convertVietnameseEncoding", "normalizeDates", "splitColumn", "consolidateData"
            };
            if (!allowedActions.Contains(action))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "edit_excel_structure",
                    SelfCorrectionNeeded = true,
                    Error = $"Action '{action}' không hợp lệ cho edit_excel_structure."
                };
            }

            var startIndex = GetInt(args, "startIndex");
            if (startIndex.HasValue && startIndex.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "edit_excel_structure",
                    SelfCorrectionNeeded = true,
                    Error = "startIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var count = GetInt(args, "count");
            if (count.HasValue && count.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "edit_excel_structure",
                    SelfCorrectionNeeded = true,
                    Error = "count phải lớn hơn hoặc bằng 1."
                };
            }

            var freezeRow = GetInt(args, "freezeRow");
            var freezeCol = GetInt(args, "freezeCol");
            if ((freezeRow.HasValue && freezeRow.Value < 0) || (freezeCol.HasValue && freezeCol.Value < 0))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "edit_excel_structure",
                    SelfCorrectionNeeded = true,
                    Error = "freezeRow và freezeCol phải lớn hơn hoặc bằng 0."
                };
            }

            var findText = GetString(args, "findText");
            if (string.Equals(action, "findReplace", StringComparison.OrdinalIgnoreCase) && string.IsNullOrEmpty(findText))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "edit_excel_structure",
                    SelfCorrectionNeeded = true,
                    Error = "Thiếu chuỗi cần tìm (findText) cho action 'findReplace'."
                };
            }

            var delimiter = GetString(args, "delimiter");
            if (string.Equals(action, "splitColumn", StringComparison.OrdinalIgnoreCase) && string.IsNullOrEmpty(delimiter))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "edit_excel_structure",
                    SelfCorrectionNeeded = true,
                    Error = "Thiếu ký tự phân tách (delimiter) cho action 'splitColumn'."
                };
            }

            List<string>? sourceSheets = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("sourceSheets", out var ssEl) && ssEl.ValueKind == JsonValueKind.Array)
            {
                sourceSheets = GetStringList(args, "sourceSheets");
            }

            List<string>? sourceFiles = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("sourceFiles", out var sfEl) && sfEl.ValueKind == JsonValueKind.Array)
            {
                var rawFiles = GetStringList(args, "sourceFiles");
                if (rawFiles.Count > 0)
                {
                    sourceFiles = new List<string>(rawFiles.Count);
                    foreach (var rawFile in rawFiles)
                    {
                        var fileCheck = WordPathGuard.ValidateSafeInputPath(
                            rawFile,
                            null,
                            Environment.CurrentDirectory,
                            ".xlsx", ".xlsm", ".csv", ".txt");
                        if (!fileCheck.IsValid)
                        {
                            return new HostActionResult
                            {
                                Success = false,
                                Host = "excel",
                                Action = "edit_excel_structure",
                                SelfCorrectionNeeded = true,
                                ErrorType = "INVALID_FILE_PATH",
                                Error = fileCheck.Error
                            };
                        }
                        sourceFiles.Add(fileCheck.FullPath);
                    }
                }
            }

            if (string.Equals(action, "consolidateData", StringComparison.OrdinalIgnoreCase) &&
                (sourceSheets == null || sourceSheets.Count == 0) &&
                (sourceFiles == null || sourceFiles.Count == 0))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "edit_excel_structure",
                    SelfCorrectionNeeded = true,
                    Error = "Action 'consolidateData' cần ít nhất 'sourceSheets' hoặc 'sourceFiles'."
                };
            }

            var sheetName = GetString(args, "sheetName");
            var targetAddress = GetString(args, "targetAddress");
            var normalizeDates = string.Equals(action, "normalizeDates", StringComparison.OrdinalIgnoreCase);
            var useSelection = normalizeDates && AgentSelection.IsSelectionRequest(options.UserGoal);
            if (useSelection)
            {
                if (options.Selection == null)
                    return AgentTargetBlocked("excel", "Chưa chụp được vùng chọn Excel.");
                var goalAddress = Regex.Match(options.UserGoal ?? "",
                    @"(?<![\p{L}\d])\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?(?![\p{L}\d])", RegexOptions.IgnoreCase);
                if (goalAddress.Success)
                {
                    string? candidate = goalAddress.Value;
                    var explicitError = options.Selection.ResolveExcel(ref sheetName, ref candidate);
                    if (explicitError.Length > 0) return AgentTargetBlocked("excel", explicitError);
                }
                var error = options.Selection.ResolveExcel(ref sheetName, ref targetAddress);
                if (error.Length > 0) return AgentTargetBlocked("excel", error);
            }

            var destructive = OfficeWriteSafety.IsDestructiveExcelAction(action);
            var scopedHost = options.ExcelAdapter as IScopedExcelWriteHost;
            if (destructive && scopedHost == null)
            {
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = $"edit_excel_structure_{action}",
                    IsDocumentEdit = true,
                    RequiresExplicitConfirmation = true,
                    Host = "excel",
                    Title = $"Xác nhận thực hiện '{action}' trên Excel",
                    PreviewText = !string.IsNullOrWhiteSpace(sheetName) || !string.IsNullOrWhiteSpace(targetAddress)
                        ? $"Sheet: {sheetName ?? "(active)"}, Vùng: {targetAddress ?? "(auto)"}"
                        : null,
                    Warning = $"Thao tác '{action}' sẽ xóa dữ liệu hoặc cấu trúc trên Excel (khó hoàn tác qua COM). Bạn có chắc chắn muốn tiếp tục không?"
                }).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            List<ExcelSortKey>? sortKeys = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("sortKeys", out var skEl) && skEl.ValueKind == JsonValueKind.Array)
            {
                sortKeys = new List<ExcelSortKey>();
                foreach (var item in skEl.EnumerateArray())
                {
                    if (item.ValueKind != JsonValueKind.Object) continue;
                    var col = GetString(item, "column");
                    if (string.IsNullOrWhiteSpace(col)) continue;
                    sortKeys.Add(new ExcelSortKey
                    {
                        Column = col!.Trim(),
                        Descending = GetBool(item, "descending") ?? false
                    });
                }
            }

            List<string>? duplicateColumns = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("duplicateColumns", out var dcEl) && dcEl.ValueKind == JsonValueKind.Array)
            {
                duplicateColumns = GetStringList(args, "duplicateColumns");
            }

            var req = new ExcelStructureRequest
            {
                Action = action,
                SheetName = sheetName,
                NewSheetName = GetString(args, "newSheetName"),
                TargetAddress = targetAddress,
                StartIndex = startIndex,
                Count = count,
                Visibility = GetString(args, "visibility"),
                Enable = GetBool(args, "enable"),
                FreezeRow = freezeRow,
                FreezeCol = freezeCol,
                HasHeaders = GetBool(args, "hasHeaders"),
                SortKeys = sortKeys,
                DuplicateColumns = duplicateColumns,
                FindText = findText,
                ReplaceText = GetString(args, "replaceText"),
                MatchCase = GetBool(args, "matchCase"),
                MatchEntireCell = GetBool(args, "matchEntireCell"),
                Encoding = GetString(args, "encoding"),
                TargetDateFormat = GetString(args, "targetDateFormat"),
                Delimiter = delimiter,
                SourceSheets = sourceSheets,
                SourceFiles = sourceFiles,
                DestinationSheet = GetString(args, "destinationSheet"),
                DestinationCell = GetString(args, "destinationCell"),
                IncludeSourceColumn = GetBool(args, "includeSourceColumn") ?? false
            };

            if (destructive && scopedHost != null)
            {
                req.ExpectedDocumentKey = options.Selection?.DocumentKey;
                return await scopedHost.ExecuteDestructiveExcelWriteAsync(req,
                    options.Confirmed == false ? _ => Task.FromResult(false) : options.RequestUserConfirmation, ct).ConfigureAwait(false);
            }

            if (normalizeDates && options.Selection != null)
            {
                req.ExpectedDocumentKey = options.Selection.DocumentKey;
                req.SheetName ??= options.Selection.SheetName;
                if (string.IsNullOrWhiteSpace(req.SheetName) || string.IsNullOrWhiteSpace(req.TargetAddress))
                    return AgentTargetBlocked("excel", "Hãy xác định sheet và vùng Excel cần chuẩn hóa.");
                req.ExpectedTargetKey = useSelection ? options.Selection.TargetKey : null;
                req.PreviewOnly = true;
                var prepared = await options.ExcelAdapter.ExecuteExcelStructureAsync(req, ct).ConfigureAwait(false);
                if (!(prepared.Details is AgentEditPreview preview) || !prepared.Success)
                    return AgentTargetBlocked("excel", prepared.Error ?? "Chưa tạo được bản xem trước Excel.");
                var confirm = await ConfirmAgentPreviewAsync(options, "excel", "edit_excel_structure_normalizeDates", preview).ConfigureAwait(false);
                if (confirm != null) return confirm;
                req.PreviewOnly = false;
                req.ExpectedFingerprint = preview.Fingerprint;
            }

            var result = await options.ExcelAdapter.ExecuteExcelStructureAsync(req, ct).ConfigureAwait(false);
            if (normalizeDates && req.ExpectedFingerprint != null && !result.Success)
                return AgentTargetBlocked("excel", result.Error ?? "Vùng Excel cần được kiểm tra lại.");
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "edit_excel_structure";
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteInsertExcelChartAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.ExcelAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "excel", Action = "insert_excel_chart", Error = "Excel COM Adapter chưa sẵn sàng." };
            }

            var chartType = (GetString(args, "chartType") ?? "column").Trim();
            var allowedChartTypes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "column", "bar", "line", "pie", "area", "scatter", "doughnut", "combo"
            };
            if (!allowedChartTypes.Contains(chartType))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "insert_excel_chart",
                    SelfCorrectionNeeded = true,
                    Error = $"Loại biểu đồ '{chartType}' không hợp lệ. Chỉ hỗ trợ: column, bar, line, pie, area, scatter, doughnut, combo."
                };
            }

            var sourceRange = GetString(args, "sourceRange")?.Trim();
            List<ExcelChartSeries>? series = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("series", out var seriesEl) && seriesEl.ValueKind == JsonValueKind.Array)
            {
                series = new List<ExcelChartSeries>();
                foreach (var item in seriesEl.EnumerateArray())
                {
                    if (item.ValueKind != JsonValueKind.Object) continue;
                    var valuesRange = GetString(item, "valuesRange")?.Trim();
                    if (string.IsNullOrWhiteSpace(valuesRange)) continue;
                    series.Add(new ExcelChartSeries
                    {
                        Name = GetString(item, "name") ?? $"Chuỗi {series.Count + 1}",
                        ValuesRange = valuesRange!,
                        CategoriesRange = GetString(item, "categoriesRange")
                    });
                }
            }

            if (string.IsNullOrWhiteSpace(sourceRange) && (series == null || series.Count == 0))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "insert_excel_chart",
                    SelfCorrectionNeeded = true,
                    ErrorType = "MISSING_CHART_DATA",
                    Error = "Biểu đồ Excel cần chỉ định 'sourceRange' hoặc ít nhất một chuỗi trong 'series'."
                };
            }

            var widthCm = GetDouble(args, "widthCm") ?? 14.0;
            var heightCm = GetDouble(args, "heightCm") ?? 8.5;
            if (widthCm <= 0 || heightCm <= 0)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "insert_excel_chart",
                    SelfCorrectionNeeded = true,
                    Error = "widthCm và heightCm phải lớn hơn 0."
                };
            }

            var req = new ExcelChartRequest
            {
                ChartType = chartType,
                SheetName = GetString(args, "sheetName"),
                SourceRange = sourceRange,
                TargetCell = GetString(args, "targetCell"),
                Title = GetString(args, "title"),
                CategoryAxisTitle = GetString(args, "categoryAxisTitle"),
                ValueAxisTitle = GetString(args, "valueAxisTitle"),
                ShowLegend = GetBool(args, "showLegend") ?? true,
                ShowDataLabels = GetBool(args, "showDataLabels") ?? false,
                LeftCm = GetDouble(args, "leftCm"),
                TopCm = GetDouble(args, "topCm"),
                WidthCm = widthCm,
                HeightCm = heightCm,
                Series = series
            };

            var result = await options.ExcelAdapter.InsertExcelChartAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "insert_excel_chart";
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteInsertExcelPivotAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.ExcelAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "excel", Action = "insert_excel_pivot", Error = "Excel COM Adapter chưa sẵn sàng." };
            }

            var sourceRange = GetString(args, "sourceRange")?.Trim();
            var tableName = GetString(args, "tableName")?.Trim();
            if (string.IsNullOrWhiteSpace(sourceRange) && string.IsNullOrWhiteSpace(tableName))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "insert_excel_pivot",
                    SelfCorrectionNeeded = true,
                    ErrorType = "MISSING_PIVOT_SOURCE",
                    Error = "PivotTable cần chỉ định 'sourceRange' hoặc tên bảng 'tableName'."
                };
            }

            var rowFields = GetStringList(args, "rowFields");
            var columnFields = GetStringList(args, "columnFields");
            var filterFields = GetStringList(args, "filterFields");
            var dataFields = new List<ExcelPivotDataField>();
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("dataFields", out var dfEl) && dfEl.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in dfEl.EnumerateArray())
                {
                    if (item.ValueKind != JsonValueKind.Object) continue;
                    var fieldName = GetString(item, "fieldName")?.Trim();
                    if (string.IsNullOrWhiteSpace(fieldName)) continue;
                    dataFields.Add(new ExcelPivotDataField
                    {
                        FieldName = fieldName!,
                        Function = (GetString(item, "function") ?? "sum").Trim(),
                        Caption = GetString(item, "caption"),
                        NumberFormat = GetString(item, "numberFormat")
                    });
                }
            }

            if (rowFields.Count == 0 && columnFields.Count == 0 && dataFields.Count == 0)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "insert_excel_pivot",
                    SelfCorrectionNeeded = true,
                    ErrorType = "MISSING_PIVOT_FIELDS",
                    Error = "PivotTable cần ít nhất một trường trong rowFields, columnFields hoặc dataFields."
                };
            }

            var req = new ExcelPivotRequest
            {
                SourceSheetName = GetString(args, "sourceSheetName"),
                SourceRange = sourceRange,
                TableName = tableName,
                DestinationSheetName = GetString(args, "destinationSheetName"),
                DestinationCell = GetString(args, "destinationCell") ?? "A3",
                PivotTableName = GetString(args, "pivotTableName"),
                RowFields = rowFields,
                ColumnFields = columnFields,
                FilterFields = filterFields,
                DataFields = dataFields
            };

            var result = await options.ExcelAdapter.InsertExcelPivotAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "insert_excel_pivot";
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteManageExcelShapesAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.ExcelAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "excel", Action = "manage_excel_shapes", Error = "Excel COM Adapter chưa sẵn sàng." };
            }

            var action = (GetString(args, "action") ?? "list").Trim();
            var allowedActions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "list", "insertShape", "insertImage", "update", "delete"
            };
            if (!allowedActions.Contains(action))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "manage_excel_shapes",
                    SelfCorrectionNeeded = true,
                    Error = $"Action '{action}' không hợp lệ cho manage_excel_shapes. Chỉ hỗ trợ: list, insertShape, insertImage, update, delete."
                };
            }

            var shapeIndex = GetInt(args, "shapeIndex");
            if (shapeIndex.HasValue && shapeIndex.Value < 1)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "manage_excel_shapes",
                    SelfCorrectionNeeded = true,
                    Error = "shapeIndex phải lớn hơn hoặc bằng 1."
                };
            }

            var shapeName = GetString(args, "shapeName");
            List<int>? shapeIndices = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("shapeIndices", out var indicesEl) && indicesEl.ValueKind == JsonValueKind.Array)
            {
                shapeIndices = new List<int>();
                foreach (var item in indicesEl.EnumerateArray())
                {
                    if (item.TryGetInt32(out var idx))
                    {
                        shapeIndices.Add(idx);
                    }
                }
            }

            var imageB64 = GetString(args, "base64Image") ?? GetString(args, "imageBase64") ?? GetString(args, "base64");
            var imagePath = GetString(args, "imagePath")?.Trim();
            if (string.Equals(action, "insertImage", StringComparison.OrdinalIgnoreCase))
            {
                var imgValidation = ValidateImageInputForHost("excel", "manage_excel_shapes", imageB64, imagePath);
                if (imgValidation != null) return imgValidation;
            }

            if (string.Equals(action, "delete", StringComparison.OrdinalIgnoreCase))
            {
                var isDeleteAll = !shapeIndex.HasValue &&
                                  string.IsNullOrWhiteSpace(shapeName) &&
                                  (shapeIndices == null || shapeIndices.Count == 0);
                var isMultiDelete = shapeIndices != null && shapeIndices.Count >= 2;
                if (isDeleteAll || isMultiDelete)
                {
                    var label = isDeleteAll ? "toàn bộ các Shape" : $"{shapeIndices!.Count} Shape";
                    var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                    {
                        ActionType = "manage_excel_shapes_delete",
                        IsDocumentEdit = true,
                        Host = "excel",
                        Title = $"Xác nhận xóa {label} trong Excel",
                        Warning = isDeleteAll
                            ? "Thao tác sẽ xóa toàn bộ các Shape trên trang tính Excel. Bạn có chắc chắn muốn tiếp tục không?"
                            : $"Thao tác sẽ xóa {shapeIndices!.Count} Shape đã chọn khỏi trang tính Excel. Bạn có chắc chắn muốn tiếp tục không?"
                    }).ConfigureAwait(false);
                    if (confirm != null) return confirm;
                }
            }

            List<ExcelShapeUpdateItem>? updates = null;
            if (args.ValueKind == JsonValueKind.Object && args.TryGetProperty("updates", out var updatesEl) && updatesEl.ValueKind == JsonValueKind.Array)
            {
                updates = JsonSerializer.Deserialize<List<ExcelShapeUpdateItem>>(updatesEl.GetRawText(), CaseInsensitiveJsonOptions);
            }

            var req = new ExcelManageShapesRequest
            {
                Action = action,
                SheetName = GetString(args, "sheetName"),
                ShapeType = GetString(args, "shapeType"),
                ShapeIndex = shapeIndex,
                ShapeName = shapeName,
                ShapeIndices = shapeIndices,
                Text = GetString(args, "text"),
                TargetCell = GetString(args, "targetCell"),
                LeftCm = GetDouble(args, "leftCm"),
                TopCm = GetDouble(args, "topCm"),
                WidthCm = GetDouble(args, "widthCm"),
                HeightCm = GetDouble(args, "heightCm"),
                EndLeftCm = GetDouble(args, "endLeftCm"),
                EndTopCm = GetDouble(args, "endTopCm"),
                FillHex = GetString(args, "fillHex"),
                LineHex = GetString(args, "lineHex"),
                FontColorHex = GetString(args, "fontColorHex"),
                FontSize = GetDouble(args, "fontSize"),
                Base64Image = string.IsNullOrWhiteSpace(imageB64) ? null : imageB64,
                ImagePath = string.IsNullOrWhiteSpace(imagePath) ? null : imagePath,
                LockAspectRatio = GetBool(args, "lockAspectRatio") ?? true,
                Updates = updates
            };

            var result = await options.ExcelAdapter.ManageExcelShapesAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "manage_excel_shapes";
            }
            return result;
        }

        private static async Task<HostActionResult> ExecuteExcelReviewAndExportAsync(
            JsonElement args,
            AgentExecutionOptions options,
            CancellationToken ct)
        {
            if (options.ExcelAdapter == null)
            {
                return new HostActionResult { Success = false, Host = "excel", Action = "excel_review_and_export", Error = "Excel COM Adapter chưa sẵn sàng." };
            }

            var action = (GetString(args, "action") ?? "listComments").Trim();
            var allowedActions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "listComments", "addComment", "deleteComment", "pageSetup", "saveWorkbook", "exportPdf"
            };
            if (!allowedActions.Contains(action))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "excel_review_and_export",
                    SelfCorrectionNeeded = true,
                    Error = $"Action '{action}' không hợp lệ cho excel_review_and_export."
                };
            }

            var cellAddress = GetString(args, "cellAddress")?.Trim();
            var text = GetString(args, "text");
            if (string.Equals(action, "addComment", StringComparison.OrdinalIgnoreCase) &&
                (string.IsNullOrWhiteSpace(cellAddress) || string.IsNullOrWhiteSpace(text)))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "excel_review_and_export",
                    SelfCorrectionNeeded = true,
                    Error = "Action 'addComment' yêu cầu cả 'cellAddress' và 'text'."
                };
            }

            if (string.Equals(action, "deleteComment", StringComparison.OrdinalIgnoreCase) &&
                string.IsNullOrWhiteSpace(cellAddress))
            {
                var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                {
                    ActionType = "excel_delete_all_comments",
                    IsDocumentEdit = true,
                    Host = "excel",
                    Title = "Xác nhận xóa toàn bộ ghi chú ô (Comments)",
                    Warning = "cellAddress chưa được chỉ định nên thao tác này sẽ xóa TẤT CẢ comment trên sheet. Bạn có chắc chắn muốn tiếp tục không?"
                }).ConfigureAwait(false);
                if (confirm != null) return confirm;
            }

            var outputPath = GetString(args, "outputPath")?.Trim();
            var overwriteExisting = GetBool(args, "overwriteExisting") ?? false;
            var isExportPdf = string.Equals(action, "exportPdf", StringComparison.OrdinalIgnoreCase);
            var isSaveWorkbook = string.Equals(action, "saveWorkbook", StringComparison.OrdinalIgnoreCase);

            if (isExportPdf && string.IsNullOrWhiteSpace(outputPath))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "excel",
                    Action = "excel_review_and_export",
                    SelfCorrectionNeeded = true,
                    ErrorType = "MISSING_OUTPUT_PATH",
                    Error = "Cần chỉ định rõ đường dẫn file PDF đích (outputPath) để xuất PDF."
                };
            }

            if ((isExportPdf || isSaveWorkbook) && !string.IsNullOrWhiteSpace(outputPath))
            {
                var allowedExts = isExportPdf
                    ? new[] { ".pdf" }
                    : new[] { ".xlsx", ".xlsm", ".csv" };

                var pathCheck = ValidateToolFilePath(outputPath!, allowedExts);
                if (!pathCheck.IsValid)
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = "excel",
                        Action = "excel_review_and_export",
                        SelfCorrectionNeeded = true,
                        ErrorType = "INVALID_OUTPUT_PATH",
                        Error = pathCheck.Error
                    };
                }

                var resolvedOutputPath = pathCheck.FullPath;
                if (!string.IsNullOrWhiteSpace(resolvedOutputPath))
                {
                    outputPath = resolvedOutputPath;
                }

                string? existingTargetPath = !string.IsNullOrWhiteSpace(resolvedOutputPath)
                    ? resolvedOutputPath
                    : null;
                if (string.IsNullOrWhiteSpace(existingTargetPath) && !string.IsNullOrWhiteSpace(outputPath))
                {
                    try
                    {
                        var candidateInCwd = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, outputPath!));
                        if (File.Exists(candidateInCwd))
                        {
                            existingTargetPath = candidateInCwd;
                        }
                    }
                    catch
                    {
                        // Ignore invalid path combination; COM layer resolves relative path against workbook folder
                    }
                }

                if (!string.IsNullOrWhiteSpace(existingTargetPath) && File.Exists(existingTargetPath) && !overwriteExisting)
                {
                    var confirm = await EnsureConfirmedAsync(options, new AgentConfirmationRequest
                    {
                        ActionType = $"excel_overwrite_{action}",
                        Host = "excel",
                        Title = "Xác nhận ghi đè file đã tồn tại",
                        PreviewText = existingTargetPath,
                        Warning = $"File '{existingTargetPath}' đã tồn tại. Bạn có đồng ý ghi đè không?"
                    }).ConfigureAwait(false);
                    if (confirm != null) return confirm;
                }
            }

            var req = new ExcelReviewExportRequest
            {
                Action = action,
                SheetName = GetString(args, "sheetName"),
                CellAddress = cellAddress,
                Text = text,
                PaperSize = GetString(args, "paperSize"),
                Orientation = GetString(args, "orientation"),
                MarginTopCm = GetDouble(args, "marginTopCm"),
                MarginBottomCm = GetDouble(args, "marginBottomCm"),
                MarginLeftCm = GetDouble(args, "marginLeftCm"),
                MarginRightCm = GetDouble(args, "marginRightCm"),
                FitToPagesWide = GetInt(args, "fitToPagesWide"),
                FitToPagesTall = GetInt(args, "fitToPagesTall"),
                PrintTitleRows = GetString(args, "printTitleRows"),
                HeaderText = GetString(args, "headerText"),
                FooterText = GetString(args, "footerText"),
                PrintGridlines = GetBool(args, "printGridlines"),
                OutputPath = outputPath,
                ExportAllSheets = GetBool(args, "exportAllSheets") ?? false
            };

            var result = await options.ExcelAdapter.ExecuteExcelReviewOrExportAsync(req, ct).ConfigureAwait(false);
            if (result.Success && string.IsNullOrEmpty(result.Action))
            {
                result.Action = "excel_review_and_export";
            }
            return result;
        }

        private static string NormalizeHost(string? host) =>
            string.Equals(host?.Trim(), "word", StringComparison.OrdinalIgnoreCase) ? "word" : "excel";

        private static string? GetString(JsonElement obj, string propName)
        {
            if (obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(propName, out var el) && el.ValueKind == JsonValueKind.String)
            {
                return el.GetString();
            }
            return null;
        }

        private static bool? GetBool(JsonElement obj, string propName)
        {
            if (obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(propName, out var el))
            {
                if (el.ValueKind == JsonValueKind.True) return true;
                if (el.ValueKind == JsonValueKind.False) return false;
            }
            return null;
        }

        private static int? GetInt(JsonElement obj, string propName)
        {
            if (obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(propName, out var el) && el.TryGetInt32(out var val))
            {
                return val;
            }
            return null;
        }

        private static double? GetDouble(JsonElement obj, string propName)
        {
            if (obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(propName, out var el) && el.TryGetDouble(out var val))
            {
                return val;
            }
            return null;
        }

        private static List<string> GetStringList(JsonElement obj, string propName)
        {
            var list = new List<string>();
            if (obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(propName, out var el) && el.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in el.EnumerateArray())
                {
                    list.Add(item.ToString());
                }
            }
            return list;
        }

        private static List<List<string>>? Extract2DStringMatrix(JsonElement obj, string propName)
        {
            if (obj.ValueKind != JsonValueKind.Object || !obj.TryGetProperty(propName, out var el) || el.ValueKind != JsonValueKind.Array)
            {
                return null;
            }
            var matrix = new List<List<string>>();
            foreach (var row in el.EnumerateArray())
            {
                var rowList = new List<string>();
                if (row.ValueKind == JsonValueKind.Array)
                {
                    foreach (var cell in row.EnumerateArray())
                    {
                        rowList.Add(cell.ValueKind == JsonValueKind.Null ? string.Empty : cell.ToString());
                    }
                }
                else
                {
                    rowList.Add(row.ToString());
                }
                matrix.Add(rowList);
            }
            return matrix;
        }

        private static List<List<object?>> Extract2DObjectMatrix(JsonElement obj, string propName)
        {
            var matrix = new List<List<object?>>();
            if (obj.ValueKind != JsonValueKind.Object || !obj.TryGetProperty(propName, out var el) || el.ValueKind != JsonValueKind.Array)
            {
                return matrix;
            }
            foreach (var row in el.EnumerateArray())
            {
                var rowList = new List<object?>();
                if (row.ValueKind == JsonValueKind.Array)
                {
                    foreach (var cell in row.EnumerateArray())
                    {
                        rowList.Add(cell.ValueKind == JsonValueKind.Number && cell.TryGetDouble(out var d)
                            ? (object?)d
                            : (cell.ValueKind == JsonValueKind.Null ? null : cell.ToString()));
                    }
                }
                matrix.Add(rowList);
            }
            return matrix;
        }
    }
}
