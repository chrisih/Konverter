using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;

namespace Konverter.Core.Tests;

public sealed class ReferenceTemplateTests
{
    [Fact]
    public void ManifestMatchesOriginalTemplatesAndAllTenLayoutNames()
    {
        var fixtureRoot = Path.Combine(AppContext.BaseDirectory, "Fixtures");
        using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(fixtureRoot, "reference-templates.json")));
        foreach (var template in manifest.RootElement.GetProperty("Templates").EnumerateArray())
        {
            var path = Path.Combine(fixtureRoot, Path.GetFileName(template.GetProperty("File").GetString()!));
            Assert.Equal(template.GetProperty("SHA256").GetString(), Convert.ToHexStringLower(SHA256.HashData(File.ReadAllBytes(path))));
            using var zip = ZipFile.OpenRead(path);
            using var presentationStream = zip.GetEntry("ppt/presentation.xml")!.Open();
            var presentation = XDocument.Load(presentationStream);
            var size = presentation.Descendants().Single(e => e.Name.LocalName == "sldSz");
            Assert.Equal(template.GetProperty("WidthPt").GetDouble(), (double)size.Attribute("cx")! / 12700);
            Assert.Equal(template.GetProperty("HeightPt").GetDouble(), (double)size.Attribute("cy")! / 12700);
            var names = new List<string>();
            foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("ppt/slideLayouts/slideLayout", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal)))
            {
                using var layoutStream = entry.Open();
                var layout = XDocument.Load(layoutStream);
                names.Add((string)layout.Descendants().Single(e => e.Name.LocalName == "cSld").Attribute("name")!);
            }
            Assert.Equal(Enum.GetNames<Planning.SlideKind>().Order(), names.Order());
            Assert.Equal(names.Order(), template.GetProperty("Layouts").EnumerateArray().Select(l => l.GetProperty("Name").GetString()).Order());
        }
    }
}
