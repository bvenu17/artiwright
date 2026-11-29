using System.Runtime.InteropServices.JavaScript;
using System.Text.Json;
using Artiwright.Engine.Pptx.Read;
using Artiwright.Engine.Pptx.Update;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Validation;
using Artiwright.Engine.Xlsx.Read;
using Artiwright.Engine.Xlsx.Update;
using Artiwright.Engine.Xlsx.Write;

namespace Artiwright.Engine.Wasm;

/// <summary>The engine surface visible to JavaScript (see packages/engine/src/index.ts).</summary>
public static partial class EngineExports
{
    [JSExport]
    public static string Version() => EngineInfo.Version;

    [JSExport]
    public static string Validate(byte[] file, string kind)
    {
        var report = PackageValidator.Validate(file, DocumentKindParser.Parse(kind));
        return JsonSerializer.Serialize(report, EngineJsonContext.Default.ValidationReport);
    }

    [JSExport]
    public static byte[] WritePptx(byte[] documentProto) => PptxWriter.Write(documentProto);

    [JSExport]
    public static byte[] WriteXlsx(byte[] documentProto) => XlsxWriter.Write(documentProto);

    /// <summary>Reads a .pptx or .potx into the document model (protobuf Document bytes).</summary>
    [JSExport]
    public static byte[] ReadPptx(byte[] file) => PptxReader.Read(file);

    /// <summary>Reads an .xlsx or .xltx into the workbook model (protobuf Document bytes).</summary>
    [JSExport]
    public static byte[] ReadXlsx(byte[] file) => XlsxReader.Read(file);

    /// <summary>Saves an edited model (read from <paramref name="source"/>) back into that package.</summary>
    [JSExport]
    public static byte[] UpdatePptx(byte[] source, byte[] documentProto) => PptxUpdater.Update(source, documentProto);

    /// <summary>Saves an edited workbook model (read from <paramref name="source"/>) back into that package.</summary>
    [JSExport]
    public static byte[] UpdateXlsx(byte[] source, byte[] documentProto) => XlsxUpdater.Update(source, documentProto);

    /// <summary>Re-opens a written .pptx and reports its structure (the finalizer's re-import).</summary>
    [JSExport]
    public static string Summarize(byte[] file)
    {
        var summary = PackageReader.Summarize(file);
        return JsonSerializer.Serialize(summary, EngineJsonContext.Default.PackageSummary);
    }
}
