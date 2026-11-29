using Google.Protobuf;
using Artiwright.Engine;
using Artiwright.Engine.Validation;
using Artiwright.Model.V1;

namespace Artiwright.Engine.Tests;

public class EngineTests
{
    [Fact]
    public void ReportsVersionAndSchema()
    {
        Assert.False(string.IsNullOrWhiteSpace(EngineInfo.Version));
        Assert.Equal(1u, EngineInfo.SchemaVersion);
    }

    [Theory]
    [InlineData("presentation", DocumentKind.Presentation)]
    [InlineData("xlsx", DocumentKind.Spreadsheet)]
    public void ParsesDocumentKinds(string value, DocumentKind expected) =>
        Assert.Equal(expected, DocumentKindParser.Parse(value));

    [Fact]
    public void ValidatorReportsUnreadablePackage()
    {
        var report = PackageValidator.Validate("not a zip"u8.ToArray(), DocumentKind.Presentation);
        Assert.False(report.Valid);
        Assert.Equal("package/unreadable", report.Issues[0].Code);
    }

    [Fact]
    public void GeneratedModelRoundTrips()
    {
        var doc = new Document
        {
            Id = "doc-1",
            SchemaVersion = EngineInfo.SchemaVersion,
            Presentation = new Presentation { SlideSize = new Size { Width = 12_192_000, Height = 6_858_000 } },
        };
        var parsed = Document.Parser.ParseFrom(doc.ToByteArray());
        Assert.Equal(doc, parsed);
    }
}
