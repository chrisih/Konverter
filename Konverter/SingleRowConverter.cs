using Microsoft.Office.Core;
using Microsoft.Office.Interop.PowerPoint;
using Range = Microsoft.Office.Interop.Excel.Range;
using Shape = Microsoft.Office.Interop.PowerPoint.Shape;
using System.Windows;
using System.IO;
using DevExpress.Mvvm.Native;

namespace Konverter;

public class SingleRowConverter
{
  private const int MaxPsalmVersesPerSlide = 4;
  private readonly CustomLayout _layout;
  private string? _content;
  private string? _title;
  private string? _footer;
  private readonly string? _author;
  private readonly string? _copyright;
  private bool _isGemeindeliedVerse;
  private Presentation _presentation;
  private Action<Action> _iterator;

  public SingleRowConverter(Range typeCell, Range titleCell, Range contentCell, Range footerCell, Range authorCell, Range copyrightCell, List<CustomLayout> layouts)
    : this(typeCell?.Value2, titleCell?.Value2, contentCell?.Value2, footerCell?.Value2, authorCell?.Value2, copyrightCell?.Value2, layouts)
  {
  }

  public SingleRowConverter(object? typeValue, object? titleValue, object? contentValue, object? footerValue, object? authorValue, object? copyrightValue, List<CustomLayout> layouts)
  {
    var layoutName = typeValue?.ToString();
    _layout = layouts.FirstOrDefault(l =>
      string.Equals(l.Name, layoutName, StringComparison.OrdinalIgnoreCase))
      ?? layouts.FirstOrDefault();
    _title = titleValue?.ToString() ?? string.Empty;
    _content = contentValue?.ToString() ?? _title;
    _footer = footerValue?.ToString() ?? string.Empty;
    _author = authorValue?.ToString() ?? string.Empty;
    _copyright = copyrightValue?.ToString() ?? string.Empty;
  }

  public void Convert(Presentation p, Action<Action> iterator)
  {
    if (_layout == null)
      return;

    _presentation = p;
    _iterator = iterator;

    switch (_layout.Name)
    {
      case Constants.Bandlied:
        ImportBandliedPowerPoint();
        break;
      case Constants.Bildpredigt:
        ImportPowerPoint();
        break;
      case Constants.Gemeindelied:
        CreateGemeindeliedSlides();
        break;
      case Constants.Gebet:
        if (GemeindeliedParser.TryParsePsalmNumber(_footer, out var egNumber) && egNumber > 700)
          CreatePsalmSlide(egNumber);
        else
          CreateSingleSlide();
        break;
      case Constants.Bild:
        if (string.IsNullOrWhiteSpace(_content))
          return;
        var extension = Path.GetExtension(_content);
        if (string.Equals(extension, ".ppt", StringComparison.OrdinalIgnoreCase)
          || string.Equals(extension, ".pptx", StringComparison.OrdinalIgnoreCase))
          ImportPowerPoint();
        else
          CreateSingleSlide();
        break;
      default:
        CreateSingleSlide();
        break;
    }
  }

  private Slide CreateTargetSlide()
  {
    var idx = _presentation.Slides.Count + 1;
    var targetSlide = _presentation.Slides.AddSlide(idx, _layout); // PpSlideLayout.ppLayoutBlank
    return targetSlide;
  }

  private void ImportPowerPoint(bool extractBandMetadata = false)
  {
    // no file --> show dummy slide
    if (string.IsNullOrWhiteSpace(_content) || !File.Exists(_content))
    {
      var targetSlide = CreateTargetSlide();
      var shapes = new List<Shape>(targetSlide.Shapes.OfType<Shape>());
      foreach (Shape shape in shapes)
        SetBasicShapeValues(shape);
      return;
    }

    _iterator(() => { });
    Presentation? toImport = null;

    try
    {
      toImport = _presentation.Application.Presentations.Open(
        _content,
        MsoTriState.msoCTrue,
        MsoTriState.msoCTrue,
        MsoTriState.msoFalse);

      var author = _author;
      var copyright = _copyright;
      if (extractBandMetadata && IsWidescreenSlide())
      {
        if (toImport.Slides.Count == 0)
          throw new InvalidDataException($"Die Bandlied-PowerPoint '{_content}' enthält keine Titelfolie.");

        var metadata = ReadBandliedMetadata(toImport.Slides[1]);
        author = metadata.Author ?? author;
        copyright = metadata.Copyright ?? copyright;
        if (string.IsNullOrWhiteSpace(author) || string.IsNullOrWhiteSpace(copyright))
          throw new InvalidDataException($"Autor oder Copyright konnte in der Titelfolie von '{_content}' nicht ermittelt werden. Bitte die fehlenden Angaben im Excel-Ablauf eintragen.");
      }

      foreach (Slide sourceSlide in toImport.Slides)
      {
        var targetSlide = CreateTargetSlide();
        _imageName = Path.Combine(Path.GetTempPath(), $"konverter-{Guid.NewGuid():N}.png");

        try
        {
          sourceSlide.Export(
            _imageName,
            "PNG",
            (int)targetSlide.Master.Width * 2,
            (int)targetSlide.Master.Height * 2);

          var shapes = new List<Shape>(targetSlide.Shapes.OfType<Shape>());
          foreach (Shape shape in shapes)
            SetBasicShapeValues(shape, author, copyright);
        }
        finally
        {
          if (File.Exists(_imageName))
            File.Delete(_imageName);
          _imageName = null;
        }
      }
    }
    finally
    {
      toImport?.Close();
    }
  }

  private void ImportBandliedPowerPoint()
  {
    if (!string.IsNullOrWhiteSpace(_content) && File.Exists(_content))
    {
      ImportPowerPoint(extractBandMetadata: true);
      return;
    }

    var title = !string.IsNullOrWhiteSpace(_title) ? _title : _content;
    if (string.IsNullOrWhiteSpace(title))
    {
      ImportPowerPoint();
      return;
    }

    var originalContent = _content;
    try
    {
      _content = DropboxBandliedService.DownloadByTitle(title);
      ImportPowerPoint(extractBandMetadata: true);
    }
    finally
    {
      _content = originalContent;
    }
  }

  private static (string? Author, string? Copyright) ReadBandliedMetadata(Slide titleSlide)
  {
    var texts = new List<string>();

    void ReadShape(Shape shape)
    {
      if (shape.Type == MsoShapeType.msoGroup)
      {
        foreach (Shape child in shape.GroupItems)
          ReadShape(child);
      }
      else if (shape.HasTextFrame == MsoTriState.msoTrue
        && shape.TextFrame.HasText == MsoTriState.msoTrue)
      {
        var text = shape.TextFrame.TextRange.Text.Trim();
        if (text.Length > 0)
          texts.Add(text.Replace('\v', '\n').Replace('\r', '\n'));
      }
    }

    foreach (Shape shape in titleSlide.Shapes)
      ReadShape(shape);

    var authors = texts.Where(text => System.Text.RegularExpressions.Regex.IsMatch(
      text, @"(?im)^\s*(?:text|melodie|musik)(?:\s+und\s+(?:text|melodie|musik))?\s*:")).ToList();
    var copyrights = texts.Where(text => System.Text.RegularExpressions.Regex.IsMatch(
      text, @"(?i)©|\(c\)|\bcopyright\b")).ToList();

    return (authors.Count == 0 ? null : string.Join(Environment.NewLine, authors),
      copyrights.Count == 0 ? null : string.Join(Environment.NewLine, copyrights));
  }

  private string? _imageName;

  private string? GetShapeName(Shape generatedShape)
  {
    foreach (Shape shape in _layout!.Shapes)
      if (string.Equals(shape.Name.Trim(), generatedShape.Name.Trim(), StringComparison.OrdinalIgnoreCase))
        return shape.Name;

    const double positionTolerance = 5;
    foreach (Shape shape in _layout.Shapes)
      if (shape.Type == generatedShape.Type
        && Math.Abs(shape.Top - generatedShape.Top) < positionTolerance
        && Math.Abs(shape.Left - generatedShape.Left) < positionTolerance
        && Math.Abs(shape.Width - generatedShape.Width) < positionTolerance
        && Math.Abs(shape.Height - generatedShape.Height) < positionTolerance)
        return shape.Name;
    return null;
  }

  private void SetBasicShapeValues(Shape shape, string? author = null, string? copyright = null)
  {
    var shapeName = GetShapeName(shape)?.Trim();
    if (shapeName == null)
      return;

    if (string.Equals(shapeName, Constants.Titel, StringComparison.OrdinalIgnoreCase))
    {
      SetTextToFitShape(shape, _title);
    }
    else if (string.Equals(shapeName, Constants.Bild, StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(_imageName))
    {
      shape.Fill.UserPicture(_imageName);
    }
    else if (string.Equals(shapeName, Constants.Untertitel, StringComparison.OrdinalIgnoreCase))
    {
      SetTextToFitShape(shape, _footer);
    }
    else if (string.Equals(shapeName, Constants.Inhalt, StringComparison.OrdinalIgnoreCase))
    {
      var content = _content;
      if (_isGemeindeliedVerse && HasWideContentArea(shape))
        content = RemoveAlternatingLineBreaks(content);

      SetTextToFitShape(shape, content);
    }
    else if (string.Equals(shapeName, Constants.Autor, StringComparison.OrdinalIgnoreCase))
    {
      SetTextToFitShape(shape, author ?? _author);
    }
    else if (string.Equals(shapeName, Constants.Copyright, StringComparison.OrdinalIgnoreCase))
    {
      SetTextToFitShape(shape, copyright ?? _copyright);
    }
  }

  private static void SetTextToFitShape(Shape shape, string? text)
  {
    var textFrame = shape.TextFrame2;
    textFrame.WordWrap = MsoTriState.msoTrue;
    textFrame.TextRange.Text = text;
    textFrame.AutoSize = MsoAutoSize.msoAutoSizeTextToFitShape;
  }

  private void CreateGemeindeliedSlides()
  {
    (Gemeindelied Song, IReadOnlyList<int> VerseNumbers) selection;
    try
    {
      selection = GemeindeliedParser.ReadSongSelection(_footer);
    }
    catch (FormatException)
    {
      CreateSingleSlide();
      return;
    }
    catch (FileNotFoundException)
    {
      CreateSingleSlide();
      return;
    }
    catch (InvalidDataException)
    {
      CreateSingleSlide();
      return;
    }

    var (song, verseNumbers) = selection;
    if (verseNumbers.Any(verseNumber => !song.Verses.ContainsKey(verseNumber)))
    {
      CreateSingleSlide();
      return;
    }

    var originalTitle = _title;
    var originalFooter = _footer;
    var originalContent = _content;
    var originalGemeindeliedVerse = _isGemeindeliedVerse;
    var originalTitleText = string.IsNullOrWhiteSpace(song.Title)
      ? originalTitle ?? string.Empty
      : song.Title;

    try
    {
      _iterator(() => { });
      _title = originalTitleText;
      _content = IsWidescreenSlide() ? string.Empty : originalTitleText;
      CreatePopulatedSlide();
      _iterator(() => { });

      foreach (var verseNumber in verseNumbers)
      {
        if (!song.Verses.TryGetValue(verseNumber, out var verseText))
          throw new FileFormatException($"Vers {verseNumber} wurde nicht für EG {song.Number} gefunden.");

        _iterator(() => { });
        _title = originalTitleText;
        _content = $"{verseNumber}) {verseText}";
        _isGemeindeliedVerse = true;
        CreatePopulatedSlide();
        _isGemeindeliedVerse = false;
        _iterator(() => { });
      }
    }
    finally
    {
      _title = originalTitle;
      _footer = originalFooter;
      _content = originalContent;
      _isGemeindeliedVerse = originalGemeindeliedVerse;
    }
  }

  private void CreatePsalmSlide(int egNumber)
  {
    var psalm = GemeindeliedParser.ReadPsalm(egNumber);
    var originalTitle = _title;
    var originalContent = _content;

    try
    {
      _title = psalm.Reference;
      _iterator(() => { });
      _content = IsWidescreenSlide() ? string.Empty : psalm.Reference;
      CreatePopulatedSlide();
      _iterator(() => { });

      for (var start = 0; start < psalm.Verses.Count; start += MaxPsalmVersesPerSlide)
      {
        _iterator(() => { });
        _content = string.Join(
          Environment.NewLine + Environment.NewLine,
          psalm.Verses.Skip(start).Take(MaxPsalmVersesPerSlide));
        CreatePopulatedSlide();
        _iterator(() => { });
      }
    }
    finally
    {
      _title = originalTitle;
      _content = originalContent;
    }
  }

  private bool HasWideContentArea(Shape contentShape)
  {
    var slideWidth = _presentation.PageSetup.SlideWidth;
    return IsWidescreenSlide()
      && contentShape.Width >= slideWidth * 0.6;
  }

  private bool IsWidescreenSlide()
  {
    return _presentation.PageSetup.SlideWidth >= _presentation.PageSetup.SlideHeight * 1.5;
  }

  private static string? RemoveAlternatingLineBreaks(string? text)
  {
    if (string.IsNullOrEmpty(text))
      return text;

    var lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
    var result = new System.Text.StringBuilder(text.Length);
    for (var i = 0; i < lines.Length; i++)
    {
      result.Append(lines[i]);
      if (i < lines.Length - 1)
        result.Append(i % 2 == 0 ? " " : Environment.NewLine);
    }

    return result.ToString();
  }

  private void CreatePopulatedSlide()
  {
    var targetSlide = CreateTargetSlide();
    var shapes = new List<Shape>(targetSlide.Shapes.Placeholders.OfType<Shape>());
    foreach (Shape shape in shapes)
      SetBasicShapeValues(shape);
  }

  private void CreateSingleSlide()
  {
    _iterator(() => { });

    var targetSlide = CreateTargetSlide();
    var shapes = new List<Shape>(targetSlide.Shapes.Placeholders.OfType<Shape>());

    foreach (Shape shape in shapes)
    {
      SetBasicShapeValues(shape);
    }

    _iterator(() => { });
  }
}