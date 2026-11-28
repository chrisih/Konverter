using System.IO.Compression;
using System.Security.Cryptography;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Konverter.Core.Planning;
using Konverter.Core.Rendering;
using Konverter.Rendering.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace Konverter.Integration.Tests;

public sealed class OpenXmlRenderingTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "konverter-openxml-test-" + Guid.NewGuid().ToString("N"));
    public OpenXmlRenderingTests() => Directory.CreateDirectory(_root);
    public void Dispose() => Directory.Delete(_root, true);
    private static string Template(string name) => Path.Combine(AppContext.BaseDirectory, "ReferenceTemplates", name + "_Master.potx");
    private static SlideDescription Description(SlideKind kind, Guid? asset = null) => new(Guid.NewGuid(), kind,
        "Titel äöü & <Test>", "Erste Zeile\nZweite Zeile", "Untertitel", "Autor", "Copyright", asset);

    [Theory]
    [InlineData("Stream", 1920, 1080)]
    [InlineData("Beamer", 1440, 1080)]
    public void AllOriginalLayoutsProduceValidEditableSlidesWithoutChangingTemplate(string target, int width, int height)
    {
        var template = Template(target);
        var originalHash = SHA256.HashData(File.ReadAllBytes(template));
        var destination = Path.Combine(_root, "result.pptx");
        var slides = Enum.GetValues<SlideKind>().Select(k => Description(k)).ToArray();
        Assert.Equal((width, height), OpenXmlPresentationBuilder.Canvas(template));
        Assert.Equal(10, OpenXmlPresentationBuilder.Build(new(template, Enum.Parse<PresentationTarget>(target), slides,
            new Dictionary<Guid, RenderAsset>()), destination, _ => throw new InvalidOperationException()));
        Assert.Equal(originalHash, SHA256.HashData(File.ReadAllBytes(template)));
        using var doc = PresentationDocument.Open(destination, false);
        Assert.Equal(DocumentFormat.OpenXml.PresentationDocumentType.Presentation, doc.DocumentType);
        Assert.Equal(10, doc.PresentationPart!.SlideParts.Count());
        // Original templates have Office-specific extensions; newly created slides must validate independently.
        var validator = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365);
        foreach (var slide in doc.PresentationPart.SlideParts)
        {
            Assert.Empty(validator.Validate(slide));
            Assert.NotNull(slide.SlideLayoutPart);
            foreach (var shape in slide.Slide!.Descendants<P.Shape>())
            {
                var name = shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value;
                var text = string.Join("\n", shape.TextBody?.Elements<A.Paragraph>().Select(p => p.InnerText) ?? []);
                if (name == "Titel") Assert.Equal("Titel äöü & <Test>", text);
                if (name == "Inhalt") Assert.Equal("Erste Zeile\nZweite Zeile", text);
                if (name == "Autor") Assert.Equal("Autor", text);
            }
        }
        OpenXmlPresentationBuilder.Validate(destination);
        Assert.Contains("Montserrat", FontconfigSession.RequiredFonts([destination]));
    }

    [Fact]
    public void ImagesAndMultiSlidePresentationsAreEmbeddedAndKeepOrder()
    {
        var image = Path.Combine(_root, "source.png");
        var bytes = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=");
        File.WriteAllBytes(image, bytes);
        var imageId = Guid.NewGuid(); var presentationId = Guid.NewGuid();
        var destination = Path.Combine(_root, "result.pptx");
        var assets = new Dictionary<Guid, RenderAsset>
        { [imageId] = new(image, RenderAssetKind.Image), [presentationId] = new("unused.pptx", RenderAssetKind.Presentation) };
        Assert.Equal(4, OpenXmlPresentationBuilder.Build(new(Template("Stream"), PresentationTarget.Stream,
            [Description(SlideKind.Titelfolie), Description(SlideKind.Bild, imageId), Description(SlideKind.Bandlied, presentationId)], assets),
            destination, _ => [image, image]));
        using var doc = PresentationDocument.Open(destination, false);
        var ordered = doc.PresentationPart!.Presentation!.SlideIdList!.Elements<P.SlideId>()
            .Select(id => (SlidePart)doc.PresentationPart.GetPartById(id.RelationshipId!)).ToArray();
        Assert.Equal(new[] { "Titelfolie", "Bild", "Bandlied", "Bandlied" },
            ordered.Select(s => s.SlideLayoutPart!.SlideLayout!.CommonSlideData!.Name!.Value));
        foreach (var slide in ordered.Skip(1))
        {
            var embed = slide.Slide!.Descendants<A.Blip>().Single().Embed!;
            using var stream = slide.GetPartById(embed.Value!).GetStream();
            using var buffer = new MemoryStream(); stream.CopyTo(buffer);
            Assert.Equal(bytes, buffer.ToArray());
            Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365).Validate(slide));
        }
    }

    [Fact]
    public void MissingAssetsEmptyPlansAndExcessSlidesAreRejected()
    {
        var request = new RenderRequest(Template("Stream"), PresentationTarget.Stream, [], new Dictionary<Guid, RenderAsset>());
        Assert.Throws<InvalidDataException>(() => OpenXmlPresentationBuilder.Build(request, Path.Combine(_root, "empty.pptx"), _ => []));
        Assert.Throws<InvalidDataException>(() => OpenXmlPresentationBuilder.Build(request with
            { Slides = [Description(SlideKind.Bild, Guid.NewGuid())] }, Path.Combine(_root, "missing.pptx"), _ => []));
        Assert.Throws<InvalidDataException>(() => OpenXmlPresentationBuilder.Build(request with
            { Slides = Enumerable.Range(0, 1001).Select(_ => Description(SlideKind.Leer)).ToArray() },
            Path.Combine(_root, "large.pptx"), _ => []));
    }

    [Fact]
    public void ExternalResourceIsRejectedBeforeOpeningRenderer()
    {
        var path = Path.Combine(_root, "external.pptx");
        File.Copy(Template("Stream"), path);
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            var rel = zip.CreateEntry("ppt/_rels/external.xml.rels");
            using var writer = new StreamWriter(rel.Open());
            writer.Write("""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="bad" TargetMode="External" Target="https://example.invalid/picture" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/></Relationships>""");
        }
        Assert.Throws<InvalidDataException>(() => OpenXmlPresentationBuilder.Canvas(path));
    }
}
