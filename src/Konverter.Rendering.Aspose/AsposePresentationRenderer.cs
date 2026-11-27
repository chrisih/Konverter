using System.Diagnostics;
using Aspose.Slides;
using Aspose.Slides.Export;
using Konverter.Core.Rendering;

namespace Konverter.Rendering.Aspose;

/// <summary>Office-free adapter used only in the isolated worker; production acceptance remains M01.</summary>
public sealed class AsposePresentationRenderer : IPresentationRenderer
{
    private const int MaxSlides = 1000;

    public static IReadOnlyList<string> FindMissingFonts(IEnumerable<string> presentationPaths)
    {
        var missing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in presentationPaths.Distinct(StringComparer.Ordinal))
        {
            using var presentation = Open(path);
            // POTX layouts may have no actual slides yet. Materialize placeholders in this disposable
            // inspection copy, otherwise GetSubstitutions misses fonts used only by future plan slides.
            foreach (var layout in presentation.LayoutSlides.ToArray()) presentation.Slides.AddEmptySlide(layout);
            missing.UnionWith(presentation.FontsManager.GetSubstitutions().Select(f => f.OriginalFontName));
            foreach (var font in presentation.FontsManager.GetFonts())
                if (presentation.FontsManager.GetFontBytes(font, FontStyleType.Regular) is null)
                    missing.Add(font.FontName);
        }
        return missing.Order(StringComparer.OrdinalIgnoreCase).ToArray();
    }

    public RenderResult Render(RenderRequest request, string outputDirectory)
    {
        var watch = Stopwatch.StartNew();
        Directory.CreateDirectory(outputDirectory);
        if (Directory.EnumerateFileSystemEntries(outputDirectory).Any())
            throw new ArgumentException("Das Ausgabeverzeichnis muss leer sein.", nameof(outputDirectory));
        var warnings = new List<string>();
        var licensed = new License().IsLicensed();
        var resultPath = Path.Combine(outputDirectory, "presentation.pptx");
        using (var presentation = Open(request.TemplatePath))
        {
            while (presentation.Slides.Count > 0) presentation.Slides.RemoveAt(0);
            var width = presentation.SlideSize.Size.Width;
            var height = presentation.SlideSize.Size.Height;
            if (!licensed) warnings.Add("Evaluierung: Wasserzeichen und Einschränkungen beim Lesen von Texten; keine Freigabe zur produktiven Verwendung.");
            foreach (var description in request.Slides)
            {
                var matches = presentation.LayoutSlides.Where(l => string.Equals(l.Name, description.Layout.ToString(), StringComparison.OrdinalIgnoreCase)).ToArray();
                if (matches.Length != 1) throw new InvalidDataException($"Das Layout {description.Layout} fehlt oder ist nicht eindeutig.");
                if (description.AssetVersionId is { } assetId)
                {
                    if (!request.Assets.TryGetValue(assetId, out var asset)) throw new InvalidDataException("Eine versionierte Medienquelle fehlt.");
                    if (asset.Kind == RenderAssetKind.Image)
                        CreateSlide(presentation, matches[0], description, File.ReadAllBytes(asset.Path));
                    else
                    {
                        using var source = Open(asset.Path);
                        foreach (var sourceSlide in source.Slides)
                        {
                            // Match the previous pipeline's target canvas resolution and image-slot stretching.
                            using var image = sourceSlide.GetImage(new System.Drawing.Size((int)(width * 2), (int)(height * 2)));
                            using var buffer = new MemoryStream();
                            image.Save(buffer, ImageFormat.Png);
                            CreateSlide(presentation, matches[0], description, buffer.ToArray());
                        }
                        warnings.AddRange(source.FontsManager.GetSubstitutions().Select(f => $"Quellschrift ersetzt: {f.OriginalFontName} → {f.SubstitutedFontName}"));
                    }
                }
                else CreateSlide(presentation, matches[0], description, null);
            }
            if (presentation.Slides.Count == 0) throw new InvalidDataException("Der Ablauf enthält keine Folien.");
            presentation.Save(resultPath, SaveFormat.Pptx);
        }
        // Release the editable document before allocating preview resources for the saved result.
        using var reopened = Open(resultPath);
        var previews = new List<string>();
        for (var index = 0; index < reopened.Slides.Count; index++)
        {
            var path = Path.Combine(outputDirectory, $"slide-{index + 1:D4}.png");
            using var image = reopened.Slides[index].GetImage(2f, 2f);
            image.Save(path, ImageFormat.Png);
            previews.Add(path);
        }
        warnings.AddRange(reopened.FontsManager.GetSubstitutions().Select(f => $"Schrift ersetzt: {f.OriginalFontName} → {f.SubstitutedFontName}"));
        return new(typeof(Presentation).Assembly.GetName().Version!.ToString(), licensed,
            reopened.Slides.Count, resultPath, previews, warnings.Distinct().ToArray(), watch.Elapsed.TotalSeconds, Process.GetCurrentProcess().PeakWorkingSet64);
    }

    private static Presentation Open(string path)
    {
        var presentation = new Presentation(path, new LoadOptions { ResourceLoadingCallback = new RejectExternalResources() });
        if (presentation.VbaProject is not null)
        {
            presentation.Dispose();
            throw new InvalidDataException("Präsentationen mit Makros werden nicht unterstützt.");
        }
        presentation.FontsManager.FontSubstRuleList.Add(new FontSubstRule(
            new FontData("Arial"), new FontData("Arimo"), FontSubstCondition.WhenInaccessible));
        presentation.FontsManager.FontSubstRuleList.Add(new FontSubstRule(
            new FontData("KG Broken Vessels Sketch"), new FontData("Montserrat"), FontSubstCondition.WhenInaccessible));
        return presentation;
    }

    private static void CreateSlide(Presentation presentation, ILayoutSlide layout, Konverter.Core.Planning.SlideDescription description, byte[]? image)
    {
        if (presentation.Slides.Count >= MaxSlides) throw new InvalidDataException("Mehr als 1000 Ausgabefolien werden nicht unterstützt.");
        var slide = presentation.Slides.AddEmptySlide(layout);
        var foundImage = false;
        foreach (var shape in slide.Shapes)
        {
            var name = shape.GetBasePlaceholder()?.Name ?? shape.Name;
            var text = name switch
            {
                "Titel" => description.Title, "Inhalt" => description.Content, "Untertitel" => description.Subtitle,
                "Autor" => description.Author, "Copyright" => description.Copyright, _ => null
            };
            if (text is not null && shape is IAutoShape auto && auto.TextFrame is not null)
            {
                auto.TextFrame.Text = text;
                auto.TextFrame.TextFrameFormat.WrapText = NullableBool.True;
                auto.TextFrame.TextFrameFormat.AutofitType = TextAutofitType.Normal;
            }
            if (name != "Bild" || image is null) continue;
            var embedded = presentation.Images.AddImage(image);
            if (shape is IPictureFrame frame) frame.PictureFormat.Picture.Image = embedded;
            else
            {
                shape.FillFormat.FillType = FillType.Picture;
                shape.FillFormat.PictureFillFormat.PictureFillMode = PictureFillMode.Stretch;
                shape.FillFormat.PictureFillFormat.Picture.Image = embedded;
            }
            foundImage = true;
        }
        if (image is not null && !foundImage) throw new InvalidDataException($"Im Layout {layout.Name} fehlt der Bildplatzhalter.");
    }

    private sealed class RejectExternalResources : IResourceLoadingCallback
    {
        public ResourceLoadingAction ResourceLoading(IResourceLoadingArgs args) =>
            throw new InvalidDataException("Externe Dokumentressourcen sind nicht erlaubt.");
    }
}
