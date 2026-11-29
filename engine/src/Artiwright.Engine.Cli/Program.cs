using System.Text.Json;
using Google.Protobuf;
using Artiwright.Engine;
using Artiwright.Engine.Pptx.Write;
using Artiwright.Engine.Samples;
using Artiwright.Engine.Validation;

// Native entry point for debugging and server use. Same library as the WASM build.
switch (args)
{
    case ["version"]:
        Console.WriteLine($"artiwright-engine {EngineInfo.Version} (schema v{EngineInfo.SchemaVersion})");
        return 0;

    case ["validate", var path]:
        var report = PackageValidator.Validate(File.ReadAllBytes(path), DocumentKindParser.FromPath(path));
        Console.WriteLine(JsonSerializer.Serialize(report, EngineJsonContext.Default.ValidationReport));
        return report.Valid ? 0 : 1;

    case ["sample", var output]:
        var bytes = PptxWriter.Write(SampleDeck.Build().ToByteArray());
        File.WriteAllBytes(output, bytes);
        var check = PackageValidator.Validate(bytes, DocumentKind.Presentation);
        Console.WriteLine($"wrote {output} ({bytes.Length:N0} bytes), validator errors: {check.ErrorCount}");
        return check.Valid ? 0 : 1;

    default:
        Console.Error.WriteLine("usage: artiwright-engine version | validate <file.pptx|file.xlsx> | sample <out.pptx>");
        return 2;
}
