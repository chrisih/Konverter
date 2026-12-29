using System.IO;
using System.IO.Compression;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;

namespace Konverter;

internal sealed record ImportedScheduleRow(
  string? Type,
  string Content,
  string Title,
  string Footer,
  string Author,
  string Copyright);

internal sealed record ImportedSchedule(IReadOnlyList<ImportedScheduleRow> Rows, DateTime? ServiceDate);

internal static class WordScheduleImporter
{
  private static readonly XNamespace WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  private static readonly Regex SongSelection = new(
    @"\bEG\s*(?<number>\d+)(?:\s*,\s*(?<verses>[\d\s,+\-–.]+))?",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);
  private static readonly Regex MusicTeamTitle = new(
    @"\bMusikteam\b[^:]*:\s*(?<title>.+)$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);
  private static readonly Regex ParenthesizedTitle = new(
    @"\((?<title>[^()]*)\)",
    RegexOptions.Compiled);
  private static readonly Regex ServiceSubtitle = new(
    @"^\d+\.\s+[\p{L}-]+$",
    RegexOptions.Compiled);
  private static readonly Regex IgnoredItem = new(
    @"^(?:\d+[.)]\s*)?(?:Sakristeigebet|Glockengeläut|Votum|Verabschiedung\s+der\s+Kinder|Orgelnachspiel)\b",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  internal static ImportedSchedule ReadDocx(string fileName)
  {
    if (!File.Exists(fileName))
      throw new FileNotFoundException("Die Word-Ablaufdatei wurde nicht gefunden.", fileName);

    using var archive = ZipFile.OpenRead(fileName);
    var documentEntry = archive.GetEntry("word/document.xml")
      ?? throw new InvalidDataException("Die Word-Datei enthält kein Hauptdokument.");
    using var documentStream = documentEntry.Open();
    var document = XDocument.Load(documentStream);
    var paragraphs = document
      .Descendants(WordNamespace + "p")
      .Select(ReadParagraph)
      .Where(text => !string.IsNullOrWhiteSpace(text))
      .ToList();

    if (paragraphs.Count == 0)
      throw new InvalidDataException("In der Word-Datei wurden keine Ablaufzeilen gefunden.");

    var hasServiceTitle = paragraphs[0].StartsWith("Gottesdienst am ", StringComparison.OrdinalIgnoreCase);
    DateTime? serviceDate = null;
    if (hasServiceTitle)
    {
      serviceDate = ParseServiceDate(paragraphs[0]);
      paragraphs.RemoveAt(0);
      if (paragraphs.Count > 0 && ServiceSubtitle.IsMatch(paragraphs[0]))
        paragraphs.RemoveAt(0);
    }

    var rows = paragraphs
      .Where(line => !IgnoredItem.IsMatch(line))
      .Select(ParseLine)
      .ToList();
    if (rows.Count == 0)
      throw new InvalidDataException("In der Word-Datei wurden keine Ablaufpunkte gefunden.");

    return new ImportedSchedule(rows, serviceDate);
  }

  private static DateTime ParseServiceDate(string serviceTitle)
  {
    var dateMatch = Regex.Match(
      serviceTitle,
      @"\b\d{1,2}\.\s*(?:[\p{L}]+\s+)?\d{4}\b|\b\d{1,2}\.\d{1,2}\.\d{2,4}\b|\b\d{4}-\d{2}-\d{2}\b");
    if (!dateMatch.Success
      || !DateTime.TryParse(dateMatch.Value, CultureInfo.GetCultureInfo("de-DE"), DateTimeStyles.None, out var serviceDate))
      throw new InvalidDataException($"Das Gottesdienst-Datum in der Überschrift '{serviceTitle}' wurde nicht erkannt.");

    return serviceDate.Date;
  }

  internal static void WriteWorkbook(string templateFile, string outputFile, ImportedSchedule schedule)
  {
    var rows = schedule.Rows;
    if (!File.Exists(templateFile))
      throw new FileNotFoundException("Die Excel-Ablaufvorlage wurde nicht gefunden.", templateFile);
    if (string.Equals(Path.GetFullPath(templateFile), Path.GetFullPath(outputFile), StringComparison.OrdinalIgnoreCase))
      throw new InvalidOperationException("Die Excel-Ablaufvorlage darf nicht als Importziel überschrieben werden.");
    const int maxRows = 196;
    if (rows.Count > (maxRows - 3) / 2)
      throw new InvalidDataException("Die Word-Datei enthält zu viele Ablaufpunkte für den Excel-Ablauf mit Titel-, Leer- und Schlussfolien. Maximal 96 Ablaufpunkte sind möglich.");

    Excel.Application? excel = null;
    Excel.Workbooks? workbooks = null;
    Excel.Workbook? workbook = null;
    Excel.Sheets? worksheets = null;
    Excel.Worksheet? processSheet = null;
    Excel.Range? targetRange = null;

    try
    {
      excel = new Excel.Application { Visible = false, DisplayAlerts = false };
      workbooks = excel.Workbooks;
      workbook = workbooks.Open(templateFile, 0, false);
      worksheets = workbook.Worksheets;
      processSheet = worksheets[2] as Excel.Worksheet
        ?? throw new InvalidOperationException("Die Excel-Ablaufvorlage muss ein zweites Arbeitsblatt enthalten.");
      var serviceDateCell = processSheet.Range["A1"];
      try
      {
        serviceDateCell.Value2 = schedule.ServiceDate?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
      }
      finally
      {
        System.Runtime.InteropServices.Marshal.ReleaseComObject(serviceDateCell);
      }

      targetRange = processSheet.Range["B4:G199"];
      targetRange.ClearContents();

      var values = new object?[maxRows, 6];
      values[0, 0] = Constants.Titelfolie;
      values[1, 0] = Constants.Leer;
      for (var index = 0; index < rows.Count; index++)
      {
        var row = rows[index];
        var targetIndex = 2 + index * 2;
        values[targetIndex, 0] = row.Type;
        values[targetIndex, 1] = row.Content;
        values[targetIndex, 2] = row.Title;
        values[targetIndex, 3] = row.Footer;
        values[targetIndex, 4] = row.Author;
        values[targetIndex, 5] = row.Copyright;
        values[targetIndex + 1, 0] = Constants.Leer;
      }
      values[2 + rows.Count * 2, 0] = Constants.Schlussfolie;

      targetRange.Value2 = values;
      workbook.SaveAs(outputFile, Excel.XlFileFormat.xlOpenXMLWorkbook);
    }
    finally
    {
      try
      {
        if (targetRange != null)
          System.Runtime.InteropServices.Marshal.ReleaseComObject(targetRange);
      }
      finally
      {
        try
        {
          if (processSheet != null)
            System.Runtime.InteropServices.Marshal.ReleaseComObject(processSheet);
        }
        finally
        {
          try
          {
            if (worksheets != null)
              System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheets);
          }
          finally
          {
            try
            {
              workbook?.Close(false);
            }
            finally
            {
              try
              {
                if (workbook != null)
                  System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
              }
              finally
              {
                try
                {
                  if (workbooks != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(workbooks);
                }
                finally
                {
                  try
                  {
                    excel?.Quit();
                  }
                  finally
                  {
                    if (excel != null)
                      System.Runtime.InteropServices.Marshal.ReleaseComObject(excel);
                  }
                }
              }
            }
          }
        }
      }
    }
  }

  private static string ReadParagraph(XElement paragraph)
  {
    var text = new System.Text.StringBuilder();
    foreach (var element in paragraph.Descendants())
    {
      if (element.Name == WordNamespace + "t")
        text.Append(element.Value);
      else if (element.Name == WordNamespace + "tab")
        text.Append('\t');
      else if (element.Name == WordNamespace + "br")
        text.Append(' ');
    }

    return Regex.Replace(text.ToString(), @"\s+", " ").Trim();
  }

  private static ImportedScheduleRow ParseLine(string line)
  {
    var musicTeam = MusicTeamTitle.Match(line);
    if (musicTeam.Success)
    {
      var title = musicTeam.Groups["title"].Value.Trim();
      return new ImportedScheduleRow(Constants.Bandlied, title, title, string.Empty, string.Empty, string.Empty);
    }

    var selection = SongSelection.Match(line);
    if (selection.Success)
    {
      var number = int.Parse(selection.Groups["number"].Value);
      var verseText = selection.Groups["verses"].Value.Trim().TrimEnd('.', ',', ';');
      var footer = $"EG {number}";
      if (verseText.Length > 0)
      {
        verseText = Regex.Replace(verseText, @"\.(?=\d)", "+");
        try
        {
          GemeindeliedParser.ParseSelection($"EG {number}, {verseText}");
        }
        catch (FormatException)
        {
          return NeedsReview(line);
        }

        footer = $"EG {number}, {verseText}";
      }

      var titleMatch = ParenthesizedTitle.Match(line);
      var title = titleMatch.Success
        ? titleMatch.Groups["title"].Value.Trim()
        : line[..selection.Index].Trim().TrimEnd('-', ':', ' ');
      if (string.IsNullOrWhiteSpace(title))
        title = line.Trim();

      var type = number > 700 ? Constants.Gebet : Constants.Gemeindelied;
      return new ImportedScheduleRow(type, title, title, footer, string.Empty, string.Empty);
    }

    return NeedsReview(line);
  }

  private static ImportedScheduleRow NeedsReview(string line)
  {
    return new ImportedScheduleRow(null, string.Empty, $"PRÜFEN: {line}", string.Empty, string.Empty, string.Empty);
  }
}
