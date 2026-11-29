using System.Text.Json.Serialization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace Artiwright.Engine.Validation;

public sealed record ValidationIssue(string Code, string Severity, string Message, string? Part, string? Path);

public sealed record ValidationReport(bool Valid, int ErrorCount, IReadOnlyList<ValidationIssue> Issues);

/// <summary>Runs the Open XML SDK schema/semantic validator and returns structured, text-safe findings.</summary>
public static class PackageValidator
{
    public const int MaxIssues = 200;

    public static ValidationReport Validate(byte[] file, DocumentKind kind)
    {
        // Links to parts the file does not contain are reported, and the rest is checked without them.
        var repaired = Common.Packages.WithoutDanglingRelationships(file);
        using var stream = new MemoryStream(repaired, writable: false);
        var report = Validate(stream, kind);
        if (ReferenceEquals(repaired, file)) return report;
        var issue = new ValidationIssue("package/dangling-relationship", "warning",
            "The file links to parts it does not contain; Office ignores those links.", null, null);
        return report with { Issues = [issue, .. report.Issues] };
    }

    public static ValidationReport Validate(Stream stream, DocumentKind kind)
    {
        OpenXmlPackage package;
        try
        {
            package = kind switch
            {
                DocumentKind.Presentation => PresentationDocument.Open(stream, false),
                DocumentKind.Spreadsheet => SpreadsheetDocument.Open(stream, false),
                _ => throw new ArgumentOutOfRangeException(nameof(kind)),
            };
        }
        catch (Exception ex) when (ex is not (OutOfMemoryException or ArgumentOutOfRangeException))
        {
            return new ValidationReport(false, 1, [new ValidationIssue("package/unreadable", "error", ex.Message, null, null)]);
        }

        using (package)
        try
        {
            var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
            var issues = validator.Validate(package)
                .Where(e => !KnownFalsePositive(e))
                .Take(MaxIssues)
                .Select(e => new ValidationIssue(
                    Code: $"schema/{e.Id}",
                    Severity: e.ErrorType.ToString().ToLowerInvariant(),
                    Message: e.Description,
                    Part: e.Part?.Uri.ToString(),
                    Path: e.Path?.XPath))
                .ToList();
            return new ValidationReport(issues.Count == 0, issues.Count, issues);
        }
        catch (Exception ex) when (ex is InvalidOperationException or OpenXmlPackageException or System.Xml.XmlException)
        {
            return new ValidationReport(false, 1, [new ValidationIssue("package/unreadable", "error", ex.Message, null, null)]);
        }
    }

    /// <summary>
    /// The SDK's chartex schema wants &lt;cx:axisId&gt;1&lt;/cx:axisId&gt;, PowerPoint writes and reads
    /// &lt;cx:axisId val="1"/&gt; (and the same for binCount and binSize). Files follow PowerPoint, so
    /// the SDK's complaints about exactly those elements are dropped; anything else still counts.
    /// </summary>
    private static bool KnownFalsePositive(DocumentFormat.OpenXml.Validation.ValidationErrorInfo e)
    {
        if (e.Node is not { NamespaceUri: Charts.ChartExWriter.ChartExNamespace } node)
        {
            return false;
        }
        return Charts.ChartExWriter.ValAttributeElements.Contains(node.LocalName)
            && e.Id is "Sch_UndeclaredAttribute" or "Sch_ElementValueDataTypeDetailed";
    }
}

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase, WriteIndented = true)]
[JsonSerializable(typeof(ValidationReport))]
[JsonSerializable(typeof(PackageSummary))]
public partial class EngineJsonContext : JsonSerializerContext;
