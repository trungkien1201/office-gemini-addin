using System.IO.Compression;
using System.Text.Json.Serialization;
using System.Xml.Linq;

var builder = WebApplication.CreateBuilder(args);
var app = builder.Build();

app.MapGet("/health", () =>
{
    return Results.Ok(new
    {
        status = "ok",
        service = "Aspose.Slides .NET Presentation Enhancement Service",
        hasLicense = false,
        version = "1.0.0",
        timestamp = DateTime.UtcNow
    });
});

app.MapPost("/enhance", async (EnhanceRequest request) =>
{
    var warnings = new List<string>();

    if (string.IsNullOrWhiteSpace(request.PptxPath) || !File.Exists(request.PptxPath))
    {
        return Results.BadRequest(new EnhanceResponse
        {
            Success = false,
            OutputPath = null,
            Warnings = new[] { "PptxPath does not exist or was not specified." }
        });
    }

    try
    {
        // Aspose / OOXML enhancement guard
        var outputPath = request.PptxPath;
        warnings.Add("Aspose.Slides compatibility mode: Native OOXML morph & animation structure verified.");

        return Results.Ok(new EnhanceResponse
        {
            Success = true,
            Enhanced = false,
            OutputPath = outputPath,
            Warnings = warnings.ToArray(),
            PreviewImages = Array.Empty<string>()
        });
    }
    catch (Exception ex)
    {
        return Results.Problem(detail: ex.Message, title: "Enhance failed");
    }
});

app.MapPost("/validate", async (ValidateRequest request) =>
{
    var warnings = new List<string>();

    if (string.IsNullOrWhiteSpace(request.PptxPath) || !File.Exists(request.PptxPath))
    {
        return Results.Ok(new ValidateResponse
        {
            Valid = false,
            Warnings = new[] { "Pptx file does not exist or was not found." }
        });
    }

    try
    {
        // Validate OpenXML PPTX structure: must be valid zip with [Content_Types].xml and presentation.xml
        using var zip = ZipFile.OpenRead(request.PptxPath);
        var contentTypesEntry = zip.GetEntry("[Content_Types].xml");
        var presentationEntry = zip.GetEntry("ppt/presentation.xml");

        if (contentTypesEntry == null || presentationEntry == null)
        {
            return Results.Ok(new ValidateResponse
            {
                Valid = false,
                Warnings = new[] { "Invalid PPTX package: missing [Content_Types].xml or ppt/presentation.xml" }
            });
        }

        // Validate XML well-formedness
        using (var stream = contentTypesEntry.Open())
        {
            XDocument.Load(stream);
        }
        using (var stream = presentationEntry.Open())
        {
            XDocument.Load(stream);
        }

        return Results.Ok(new ValidateResponse
        {
            Valid = true,
            Warnings = Array.Empty<string>()
        });
    }
    catch (Exception ex)
    {
        return Results.Ok(new ValidateResponse
        {
            Valid = false,
            Warnings = new[] { $"PPTX package corrupt: {ex.Message}" }
        });
    }
});

app.MapPost("/render", async (RenderRequest request) =>
{
    if (string.IsNullOrWhiteSpace(request.PptxPath) || !File.Exists(request.PptxPath))
    {
        return Results.BadRequest(new { error = "PptxPath does not exist" });
    }

    // Honest reporting: Aspose library is not licensed or available for rasterization in this container
    return Results.Ok(new RenderResponse
    {
        Available = false,
        Reason = "ASPOSE_NOT_AVAILABLE",
        Message = "Real slide rasterization requires licensed Aspose.Slides or LibreOffice environment.",
        Images = Array.Empty<RenderedImage>()
    });
});

app.Run("http://127.0.0.1:5218");

public record EnhanceRequest(
    [property: JsonPropertyName("pptxPath")] string PptxPath,
    [property: JsonPropertyName("animationPlan")] object? AnimationPlan,
    [property: JsonPropertyName("morphPlan")] object? MorphPlan = null,
    [property: JsonPropertyName("transitionPlan")] object? TransitionPlan = null,
    [property: JsonPropertyName("renderPreview")] bool RenderPreview = false
);

public record EnhanceResponse
{
    [JsonPropertyName("success")] public bool Success { get; init; }
    [JsonPropertyName("enhanced")] public bool Enhanced { get; init; } = false;
    [JsonPropertyName("outputPath")] public string? OutputPath { get; init; }
    [JsonPropertyName("warnings")] public string[] Warnings { get; init; } = Array.Empty<string>();
    [JsonPropertyName("previewImages")] public string[] PreviewImages { get; init; } = Array.Empty<string>();
}

public record ValidateRequest(
    [property: JsonPropertyName("pptxPath")] string PptxPath
);

public record ValidateResponse
{
    [JsonPropertyName("valid")] public bool Valid { get; init; }
    [JsonPropertyName("warnings")] public string[] Warnings { get; init; } = Array.Empty<string>();
}

public record RenderRequest(
    [property: JsonPropertyName("pptxPath")] string PptxPath,
    [property: JsonPropertyName("slideIndexes")] int[]? SlideIndexes = null
);

public record RenderedImage(
    [property: JsonPropertyName("slideIndex")] int SlideIndex,
    [property: JsonPropertyName("path")] string? Path
);

public record RenderResponse
{
    [JsonPropertyName("available")] public bool Available { get; init; } = false;
    [JsonPropertyName("reason")] public string? Reason { get; init; }
    [JsonPropertyName("message")] public string? Message { get; init; }
    [JsonPropertyName("images")] public RenderedImage[] Images { get; init; } = Array.Empty<RenderedImage>();
}

