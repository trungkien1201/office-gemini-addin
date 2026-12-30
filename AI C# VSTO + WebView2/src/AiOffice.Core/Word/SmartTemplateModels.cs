using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;

namespace AiOffice.Core.Word
{
    public sealed class SmartExcelQuery
    {
        public string WorkbookId { get; set; } = "";
        public string? Sheet { get; set; }
        public string? Table { get; set; }
        public string? Address { get; set; }
        public int? HeaderRow { get; set; }
        public bool VisibleOnly { get; set; }
        public int Offset { get; set; }
        public int Take { get; set; } = 24;
        public int[]? Rows { get; set; }
    }

    public sealed class SmartExcelPage
    {
        public int Protocol { get; set; }
        public string Scope { get; set; } = "";
        public string Address { get; set; } = "";
        public bool Date1904 { get; set; }
        public int HeaderRow { get; set; }
        public int Total { get; set; }
        public int NextOffset { get; set; }
        public List<string> Sheets { get; set; } = new List<string>();
        public List<string> Tables { get; set; } = new List<string>();
        public List<SmartColumn> Columns { get; set; } = new List<SmartColumn>();
        public List<SmartRow> Records { get; set; } = new List<SmartRow>();
    }

    public sealed class SmartColumn
    {
        public string Id { get; set; } = "";
        public string Name { get; set; } = "";
        public string Type { get; set; } = "";
    }

    public sealed class SmartRow
    {
        public int Row { get; set; }
        public List<SmartCell> Cells { get; set; } = new List<SmartCell>();
    }

    public sealed class SmartCell
    {
        public string Kind { get; set; } = "blank";
        public string Raw { get; set; } = "";
        public string Format { get; set; } = "";
        public string? Display { get; set; }
    }

    public sealed class SmartField
    {
        public string Id { get; set; } = "";
        public string Name { get; set; } = "";
        public string Kind { get; set; } = "";
        public int Occurrences { get; set; }
        public string? Warning { get; set; }
    }

    public sealed class SmartBinding
    {
        public string Field { get; set; } = "";
        public string? Column { get; set; }
        public string Format { get; set; } = "original";
        public bool Required { get; set; }
        public string Default { get; set; } = "";
        public string Prefix { get; set; } = "";
        public string Suffix { get; set; } = "";
        public int Digits { get; set; } = 2;
    }

    public sealed class SmartPreset
    {
        public string Id { get; set; } = "";
        public string Name { get; set; } = "";
        public string TemplateSchema { get; set; } = "";
        public string ColumnSchema { get; set; } = "";
        public string FilePattern { get; set; } = "{{STT}}";
        public string Mode { get; set; } = "docx";
        public List<SmartBinding> Bindings { get; set; } = new List<SmartBinding>();
    }

    public sealed class SmartTemplateSnapshot
    {
        public string Identity { get; set; } = "";
        public string Revision { get; set; } = "";
        public string Name { get; set; } = "";
        public string? Path { get; set; }
        public byte[] Bytes { get; set; } = Array.Empty<byte>();
    }

    public interface ISmartTemplateWordHost
    {
        Task<string?> PickSmartTemplateAsync(bool folder, CancellationToken ct);
        Task<bool> ConfirmSmartTemplateAsync(string title, string message, CancellationToken ct);
        Task<SmartTemplateSnapshot> CaptureSmartTemplateAsync(string? path, CancellationToken ct);
        Task ExportSmartTemplatePdfAsync(byte[] docx, string outputPath, CancellationToken ct);
    }

    public sealed class SmartRecord
    {
        public int Row { get; set; }
        public string FileName { get; set; } = "";
        public Dictionary<string, string> Values { get; set; } = new Dictionary<string, string>(StringComparer.Ordinal);
        public List<string> Issues { get; set; } = new List<string>();
    }

    public sealed class SmartExportResult
    {
        public int Row { get; set; }
        public string Status { get; set; } = "pending";
        public string? Error { get; set; }
        public string? Docx { get; set; }
        public string? Pdf { get; set; }
    }
}
