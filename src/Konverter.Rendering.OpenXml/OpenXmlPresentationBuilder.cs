using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Konverter.Core.Planning;
using Konverter.Core.Rendering;
using Konverter.Infrastructure.Documents;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace Konverter.Rendering.OpenXml;

/// <summary>Builds editable PPTX slides while preserving the original masters, layouts and media.</summary>
public static class OpenXmlPresentationBuilder
{
    public static void Validate(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        OpenXmlTemplateInspector.ValidatePackage(zip);
    }

    public static (int Width, int Height) Canvas(string path)
    {
        Validate(path);
        using var document = PresentationDocument.Open(path, false);
        var size = document.PresentationPart?.Presentation?.SlideSize;
        var width = size?.Cx?.Value ?? 0;
        var height = size?.Cy?.Value ?? 0;
        // 144 dpi, matching the old renderer's two pixels per PowerPoint point.
        if (width <= 0 || height <= 0 || width > 127000000 || height > 127000000)
            throw new InvalidDataException("Ungültige Folienmaße.");
        var pixels = ((int)Math.Round(width / 6350d), (int)Math.Round(height / 6350d));
        if ((long)pixels.Item1 * pixels.Item2 > 32_000_000)
            throw new InvalidDataException("Die Folienfläche überschreitet das Renderinglimit.");
        return pixels;
    }

    public static int Build(RenderRequest request, string destination, Func<RenderAsset, IReadOnlyList<string>> presentationImages)
    {
        _ = Canvas(request.TemplatePath);
        File.Copy(request.TemplatePath, destination, overwrite: false);
        // Changing type through the SDK relocates the presentation part. Keep the established OPC paths.
        using (var zip = ZipFile.Open(destination, ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry("[Content_Types].xml")!;
            XDocument types;
            using (var input = entry.Open()) types = XDocument.Load(input);
            foreach (var type in types.Descendants().Attributes("ContentType")
                .Where(a => a.Value == "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"))
                type.Value = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
            using var output = entry.Open();
            output.SetLength(0);
            types.Save(output);
        }
        using var document = PresentationDocument.Open(destination, true);
        var part = document.PresentationPart ?? throw new InvalidDataException("Präsentation fehlt.");
        var presentation = part.Presentation ?? throw new InvalidDataException("Präsentation fehlt.");
        foreach (var old in part.SlideParts.ToArray()) part.DeletePart(old);
        presentation.SlideIdList?.Remove();
        presentation.CustomShowList?.Remove();
        // Section metadata can refer to slides removed from the template.
        presentation.RemoveAllChildren<P.PresentationExtensionList>();
        var ids = new P.SlideIdList();
        presentation.AddChild(ids, true);
        var layouts = part.SlideMasterParts.SelectMany(m => m.SlideLayoutParts).ToArray();
        var count = 0;
        foreach (var description in request.Slides)
        {
            var matches = layouts.Where(l => string.Equals(l.SlideLayout?.CommonSlideData?.Name?.Value,
                description.Layout.ToString(), StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length != 1) throw new InvalidDataException($"Das Layout {description.Layout} fehlt oder ist nicht eindeutig.");
            IReadOnlyList<string?> images = [null];
            if (description.AssetVersionId is { } id)
            {
                if (!request.Assets.TryGetValue(id, out var asset)) throw new InvalidDataException("Eine versionierte Medienquelle fehlt.");
                images = asset.Kind == RenderAssetKind.Image ? [asset.Path] : presentationImages(asset);
                if (images.Count == 0) throw new InvalidDataException("Die Medienpräsentation enthält keine Folien.");
            }
            foreach (var image in images)
            {
                if (++count > 1000) throw new InvalidDataException("Mehr als 1000 Ausgabefolien werden nicht unterstützt.");
                var slide = part.AddNewPart<SlidePart>();
                var layout = matches[0];
                // Placeholder XML can reference embedded images, hyperlinks, etc. Preserve relationship IDs.
                foreach (var relation in layout.Parts.Where(p => p.OpenXmlPart is not SlideMasterPart))
                    slide.AddPart(relation.OpenXmlPart, relation.RelationshipId);
                slide.AddPart(layout);
                var tree = new P.ShapeTree(new P.NonVisualGroupShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 1, Name = "" },
                    new P.NonVisualGroupShapeDrawingProperties(), new P.ApplicationNonVisualDrawingProperties()),
                    new P.GroupShapeProperties());
                var layoutTree = layout.SlideLayout?.CommonSlideData?.ShapeTree
                    ?? throw new InvalidDataException("Layoutinhalt fehlt.");
                foreach (var shape in layoutTree.ChildElements
                    .Where(s => s.Descendants<P.PlaceholderShape>().Any()))
                    tree.Append(shape.CloneNode(true));
                slide.Slide = new P.Slide(new P.CommonSlideData(tree),
                    new P.ColorMapOverride(new A.MasterColorMapping()));
                var foundImage = false;
                foreach (var shape in tree.ChildElements.ToArray())
                {
                    var name = shape.Descendants<P.NonVisualDrawingProperties>().FirstOrDefault()?.Name?.Value;
                    var text = name switch
                    {
                        "Titel" => description.Title, "Inhalt" => description.Content, "Untertitel" => description.Subtitle,
                        "Autor" => description.Author, "Copyright" => description.Copyright, _ => null
                    };
                    if (text is not null && shape is P.Shape textShape) SetText(textShape, text);
                    if (name == "Bild" && image is not null)
                    {
                        SetImage(slide, shape, image);
                        foundImage = true;
                    }
                }
                if (image is not null && !foundImage) throw new InvalidDataException($"Im Layout {description.Layout} fehlt der Bildplatzhalter.");
                slide.Slide.Save();
                ids.Append(new P.SlideId { Id = (uint)(255 + count), RelationshipId = part.GetIdOfPart(slide) });
            }
        }
        if (count == 0) throw new InvalidDataException("Der Ablauf enthält keine Folien.");
        presentation.Save();
        return count;
    }

    private static void SetText(P.Shape shape, string text)
    {
        var body = shape.TextBody ?? shape.AppendChild(new P.TextBody(new A.BodyProperties(), new A.ListStyle()));
        var style = body.Elements<A.Paragraph>().FirstOrDefault();
        var paragraphProperties = style?.ParagraphProperties?.CloneNode(true);
        var runProperties = style?.Elements<A.Run>().FirstOrDefault()?.RunProperties?.CloneNode(true);
        body.RemoveAllChildren<A.Paragraph>();
        var properties = body.BodyProperties ?? body.PrependChild(new A.BodyProperties());
        properties.Wrap = A.TextWrappingValues.Square;
        properties.RemoveAllChildren<A.NoAutoFit>();
        properties.RemoveAllChildren<A.ShapeAutoFit>();
        properties.RemoveAllChildren<A.NormalAutoFit>();
        properties.AddChild(new A.NormalAutoFit(), true);
        foreach (var line in text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Split('\n'))
        {
            var paragraph = new A.Paragraph();
            if (paragraphProperties is not null) paragraph.Append(paragraphProperties.CloneNode(true));
            var run = new A.Run();
            if (runProperties is not null) run.Append(runProperties.CloneNode(true));
            run.Append(new A.Text(line));
            paragraph.Append(run);
            body.Append(paragraph);
        }
    }

    private static void SetImage(SlidePart slide, OpenXmlElement shape, string path)
    {
        using var stream = File.OpenRead(path);
        Span<byte> header = stackalloc byte[8];
        stream.ReadExactly(header);
        var type = header.SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }) ? ImagePartType.Png
            : header[0] == 255 && header[1] == 216 ? ImagePartType.Jpeg
            : throw new InvalidDataException("Nur PNG- und JPEG-Bilder werden unterstützt.");
        stream.Position = 0;
        var image = slide.AddImagePart(type);
        image.FeedData(stream);
        var blip = new A.Blip { Embed = slide.GetIdOfPart(image) };
        if (shape is P.Picture picture)
            picture.BlipFill = new P.BlipFill(blip, new A.Stretch(new A.FillRectangle()));
        else if (shape is P.Shape auto)
        {
            var properties = auto.ShapeProperties ?? auto.AppendChild(new P.ShapeProperties());
            foreach (var fill in properties.ChildElements.Where(e => e is A.NoFill or A.SolidFill or A.GradientFill
                or A.BlipFill or A.PatternFill or A.GroupFill).ToArray()) fill.Remove();
            properties.AddChild(new A.BlipFill(blip, new A.Stretch(new A.FillRectangle())), true);
            // Sample text in a picture placeholder must not cover the image.
            if (auto.TextBody is not null) SetText(auto, "");
        }
        else throw new InvalidDataException("Nicht unterstützter Bildplatzhalter.");
    }
}
