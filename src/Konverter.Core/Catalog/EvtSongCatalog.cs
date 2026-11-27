using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Konverter.Core.Catalog;

public sealed record Gemeindelied(string Number, string Title, IReadOnlyDictionary<int, string> Verses);
public sealed record Psalm(string Reference, IReadOnlyList<string> Verses);

public sealed class EvtSongCatalog : ISongCatalog
{
  private readonly string? _sourcePath;

  public EvtSongCatalog(string? sourcePath = null)
  {
    _sourcePath = sourcePath;
  }

  private const string EvtZipResourceName = "Konverter.Resources.Eg_All02.evt.zip";
  private const string EvtZipEntryName = "Eg_All02.evt";
  private readonly string EmbeddedEvtSourceName = "resource:" + EvtZipResourceName;
  private readonly object CacheLock = new();
  private readonly Dictionary<string, Gemeindelied> SongCache = new(StringComparer.OrdinalIgnoreCase);
  private readonly Dictionary<int, Psalm> PsalmCache = new();
  private IReadOnlyList<SongSummary>? _searchIndex;
  public IReadOnlyList<SongSummary> Search(string? query)
  {
    if (string.IsNullOrWhiteSpace(query) || query.Length > 100) return [];
    lock (CacheLock)
    {
      if (_searchIndex is null)
      {
        var source = LoadEvtSource() ?? throw new FileNotFoundException("Der Liedkatalog fehlt.");
        EnsureDecodedEvt(source);
        var decoded = _decodedEvt!;
        var headerEnd = Array.IndexOf(decoded, (byte)0);
        if (headerEnd < 0) throw new InvalidDataException("Ungültiger Katalogkopf.");
        var legacy = !Ansi.GetString(decoded, 0, headerEnd).Contains("Version=2", StringComparison.Ordinal);
        var index = new List<SongSummary>();
        var start = headerEnd + 1;
        while (start < decoded.Length - 1)
        {
          var end = Array.IndexOf(decoded, (byte)0, start);
          if (end < 0) throw new InvalidDataException("Ungültiger Katalogdatensatz.");
          var raw = Ansi.GetString(decoded, start, end - start);
          var id = Regex.Match(raw, @"^\x0f!(Eg\d+(?:\.\d+)?)(?=[\x00-\x1f])", RegexOptions.IgnoreCase);
          if (id.Success)
          {
            try
            {
              var song = ReadSongFromEvtRecord(raw, legacy, source.Name, id.Groups[1].Value);
              if (song.Verses.Count > 0) index.Add(new(song.Number, song.Title, song.Verses.Keys.Order().ToArray()));
            }
            catch (InvalidDataException) { /* Unsupported text records are not offered as selectable songs. */ }
          }
          start = end + 1;
        }
        _searchIndex = index;
      }
      var search = query.Trim();
      if (search.StartsWith("EG ", StringComparison.OrdinalIgnoreCase)) search = search[3..].Trim();
      return _searchIndex.Where(s => s.Number.Contains(search, StringComparison.OrdinalIgnoreCase)
        || s.Title.Contains(search, StringComparison.OrdinalIgnoreCase)).Take(20).ToArray();
    }
  }
  private readonly Encoding Ansi = CreateAnsiEncoding();
  private byte[]? _decodedEvt;
  private string? _decodedEvtSource;
  private EvtSource? _embeddedEvtSource;

  private readonly Regex SongHeading = new(
    @"^EG\s*(?<number>\d+)(?:\.(?<suffix>\d+))?\s+(?<title>.+?)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private readonly Regex VerseHeading = new(
    @"^\s*(?<number>\d+)\s*[.)]\s*(?<text>.*)$",
    RegexOptions.Compiled);

  private readonly Regex FootnoteHeading = new(
    @"^\s*[a-z]\)\s+\S",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex NumberSelection = new(
    @"^\s*EG\s*(?<song>\d+)\s*(?:[,;:.]\s*)?(?<verses>.*)$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private readonly Regex PsalmSelection = new(
    @"^\s*EG\s*(?<number>\d+)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private readonly Regex ExactSongSelection = new(
    @"^\s*EG\s*(?<number>\d+\.\d+)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private readonly Regex PsalmRecordHeading = new(
    @"^\s*W\s*(?<number>\d+)\s+(?<reference>Psalm\s+\d+(?:\s+[IVX]+)?)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex VerseRange = new(
    @"^\s*(?<first>\d+)\s*(?:[-–]\s*(?<last>\d+)\s*)?$",
    RegexOptions.Compiled);

  public static (int SongNumber, IReadOnlyList<int> VerseNumbers) ParseSelection(string? value)
  {
    if (string.IsNullOrWhiteSpace(value))
      throw new FormatException("Die EG-Versauswahl ist leer.");
    if (value.Length > 256)
      throw new FormatException("Die EG-Versauswahl ist zu lang.");

    var selection = NumberSelection.Match(value.Trim());
    if (!selection.Success)
      throw new FormatException($"Ungültiges Format für Gemeindelied: '{value}'. Erwartet wird 'EG 152, 1,3-5+9'.");

    if (!int.TryParse(selection.Groups["song"].Value, out var songNumber) || songNumber <= 0)
      throw new FormatException("Die EG-Nummer ist ungültig.");
    var verseText = selection.Groups["verses"].Value.Trim();
    if (string.IsNullOrWhiteSpace(verseText))
      throw new FormatException($"Für EG {songNumber} wurden keine Verse angegeben.");

    var verseNumbers = new SortedSet<int>();
    foreach (var token in Regex.Split(verseText, @"[,+]")
      .Select(v => v.Trim())
      .Where(v => v.Length > 0))
    {
      var range = VerseRange.Match(token);
      if (!range.Success)
        throw new FormatException($"Ungültige Versangabe '{token}' in '{value}'.");

      if (!int.TryParse(range.Groups["first"].Value, out var first))
        throw new FormatException("Die Strophennummer ist ungültig.");
      var last = first;
      if (range.Groups["last"].Success && !int.TryParse(range.Groups["last"].Value, out last))
        throw new FormatException("Die Strophennummer ist ungültig.");
      if (first < 1 || last > 1000)
        throw new FormatException("Strophennummern müssen zwischen 1 und 1000 liegen.");

      if (last < first)
        throw new FormatException($"Die Versangabe '{token}' hat einen ungültigen Bereich.");

      for (var verse = first; verse <= last; verse++)
        verseNumbers.Add(verse);
    }

    if (verseNumbers.Count == 0)
      throw new FormatException("Bitte mindestens eine Strophe auswählen.");
    return (songNumber, verseNumbers.ToList());
  }

  public void Initialize()
  {
    lock (CacheLock)
    {
      if (_embeddedEvtSource != null)
        return;

      if (_sourcePath != null) return;
      using var resource = typeof(EvtSongCatalog).Assembly.GetManifestResourceStream(EvtZipResourceName);
      if (resource == null)
        return;

      using var archive = new ZipArchive(resource, ZipArchiveMode.Read);
      var entry = archive.GetEntry(EvtZipEntryName)
        ?? throw new InvalidDataException($"Der EVT-Eintrag '{EvtZipEntryName}' fehlt in der ZIP-Ressource.");
      using var entryStream = entry.Open();
      using var buffer = new MemoryStream();
      entryStream.CopyTo(buffer);

      _embeddedEvtSource = new EvtSource(EmbeddedEvtSourceName, buffer.ToArray(), true);
      EnsureDecodedEvt(_embeddedEvtSource);
    }
  }

  public Gemeindelied ReadSong(int songNumber)
  {
    var recordId = $"Eg{songNumber}";
    lock (CacheLock)
    {
      if (SongCache.TryGetValue(recordId, out var cachedSong))
        return cachedSong;

      var source = LoadEvtSource();
      if (source == null)
        throw new FileNotFoundException("Die EVT-Datei fuer Gemeindelieder wurde nicht gefunden.");

      EnsureDecodedEvt(source);
      var song = ReadSongFromEvtRecord(_decodedEvt!, source.Name, recordId);
      SongCache[recordId] = song;
      return song;
    }
  }

  public (Gemeindelied Song, IReadOnlyList<int> VerseNumbers) ReadSongSelection(string? value)
  {
    if (value?.Length > 256)
      throw new FormatException("Die EG-Versauswahl ist zu lang.");
    var exactSelection = ExactSongSelection.Match(value?.Trim() ?? string.Empty);
    if (exactSelection.Success)
    {
      var recordId = "Eg" + exactSelection.Groups["number"].Value;
      lock (CacheLock)
      {
        if (SongCache.TryGetValue(recordId, out var cachedSong))
          return (cachedSong, cachedSong.Verses.Keys.OrderBy(number => number).ToList());

        var source = LoadEvtSource();
        if (source != null)
        {
          EnsureDecodedEvt(source);
          var record = TryFindEvtRecord(_decodedEvt!, source.Name, recordId);
          if (record.HasValue)
          {
            var song = ReadSongFromEvtRecord(record.Value.Raw, record.Value.Legacy, source.Name, recordId);
            SongCache[recordId] = song;
            return (song, song.Verses.Keys.OrderBy(number => number).ToList());
          }
        }
      }
    }

    var (songNumber, verseNumbers) = ParseSelection(value);
    return (ReadSong(songNumber), verseNumbers);
  }

  public bool TryParsePsalmNumber(string? value, out int number)
  {
    var match = PsalmSelection.Match(value ?? string.Empty);
    number = 0;
    return match.Success && int.TryParse(match.Groups["number"].Value, out number);
  }

  public Psalm ReadPsalm(int egNumber)
  {
    if (egNumber <= 700)
      throw new ArgumentOutOfRangeException(nameof(egNumber), "Psalmnummern muessen groesser als EG 700 sein.");

    lock (CacheLock)
    {
      if (PsalmCache.TryGetValue(egNumber, out var cachedPsalm))
        return cachedPsalm;

      var source = LoadEvtSource();
      if (source == null)
        throw new FileNotFoundException(
          "Die EVT-Datei fuer die Psalm-Einrueckungen wurde nicht gefunden.");

      EnsureDecodedEvt(source);
      var (raw, legacy) = FindEvtRecord(_decodedEvt!, source.Name, $"W{egNumber}");
      var paragraphs = ReadEvtParagraphs(raw, legacy);
      var heading = paragraphs
        .Where(paragraph => paragraph.Style == 0x12)
        .Select(paragraph => PsalmRecordHeading.Match(paragraph.Text.Trim()))
        .FirstOrDefault(match => match.Success
          && int.Parse(match.Groups["number"].Value) == egNumber);

      if (heading == null || !heading.Success)
        throw new InvalidDataException($"W {egNumber} ist kein unterstuetzter Psalm-Datensatz in '{source.Name}'.");

      var verses = FormatPsalmVerses(paragraphs
        .Where(paragraph => paragraph.Style == 0x01)
        .Select(paragraph => paragraph.Text));
      var psalm = new Psalm(heading.Groups["reference"].Value, verses);
      PsalmCache[egNumber] = psalm;
      return psalm;
    }
  }

  private EvtSource? LoadEvtSource()
  {
    if (_embeddedEvtSource == null)
      Initialize();

    if (_embeddedEvtSource != null)
      return _embeddedEvtSource;

    var path = ResolveEvtFile();
    return path == null ? null : new EvtSource(path, File.ReadAllBytes(path), false);
  }

  private void EnsureDecodedEvt(EvtSource source)
  {
    if (source.IsDecoded)
    {
      if (_decodedEvt == null
        || !string.Equals(source.Name, _decodedEvtSource, StringComparison.OrdinalIgnoreCase))
      {
        _decodedEvt = source.Bytes;
        _decodedEvtSource = source.Name;
      }

      return;
    }

    if (_decodedEvt == null
      || !string.Equals(source.Name, _decodedEvtSource, StringComparison.OrdinalIgnoreCase))
    {
      _decodedEvt = DecodeEvt(source.Bytes);
      _decodedEvtSource = source.Name;
    }
  }

  private Gemeindelied ReadSongFromEvtRecord(byte[] decoded, string path, string recordId)
  {
    var (raw, legacy) = FindEvtRecord(decoded, path, recordId);
    return ReadSongFromEvtRecord(raw, legacy, path, recordId);
  }

  private Gemeindelied ReadSongFromEvtRecord(
    string raw,
    bool legacy,
    string path,
    string recordId)
  {
    var paragraphs = ReadEvtParagraphs(raw, legacy);
    var lines = paragraphs
      .Where(paragraph => paragraph.Style != 0x04)
      .Select(paragraph => paragraph.Text.TrimEnd())
      .ToArray();
    var headingIndex = Array.FindIndex(lines, line =>
    {
      var heading = SongHeading.Match(line.Trim());
      if (!heading.Success)
        return false;

      var headingId = heading.Groups["number"].Value;
      if (heading.Groups["suffix"].Success)
        headingId += "." + heading.Groups["suffix"].Value;
      return string.Equals(headingId, recordId.Substring(2), StringComparison.OrdinalIgnoreCase);
    });

    if (headingIndex < 0)
      throw new InvalidDataException($"Der EVT-Datensatz '{recordId}' hat keinen passenden Titel.");

    var heading = SongHeading.Match(lines[headingIndex].Trim());
    var title = heading.Groups["title"].Value;
    var songNumber = int.Parse(heading.Groups["number"].Value);
    var hasSubNumber = heading.Groups["suffix"].Success;
    var song = ReadSongFromLines(lines, headingIndex, title, songNumber, !hasSubNumber);
    if (!hasSubNumber)
      return song;

    if (song.Verses.Count > 0)
      return new Gemeindelied(recordId.Substring(2), title, song.Verses);

    var verseText = string.Join(
      Environment.NewLine,
      paragraphs.Where(paragraph => paragraph.Style == 0x01)
        .Select(paragraph => paragraph.Text.Trim())
        .Where(text => !string.IsNullOrWhiteSpace(text)));
    if (string.IsNullOrWhiteSpace(verseText))
      throw new InvalidDataException($"Der EVT-Datensatz '{recordId}' enthaelt keinen Liedtext.");

    return new Gemeindelied(
      recordId.Substring(2),
      title,
      new Dictionary<int, string> { [1] = verseText });
  }

  private (string Raw, bool Legacy) FindEvtRecord(byte[] decoded, string path, string recordId)
  {
    var record = TryFindEvtRecord(decoded, path, recordId);
    if (record.HasValue)
      return record.Value;
    throw new FileNotFoundException($"Datensatz '{recordId}' wurde in '{path}' nicht gefunden.", path);
  }

  private (string Raw, bool Legacy)? TryFindEvtRecord(byte[] decoded, string path, string recordId)
  {
    if (decoded.Length < 12
      || Ansi.GetString(decoded, 0, 10) != "[EVT_Data]"
      || decoded[decoded.Length - 1] != 0x1a)
      throw new InvalidDataException($"Nicht unterstuetztes EVT-Format: '{path}'.");

    var headerEnd = Array.IndexOf(decoded, (byte)0);
    if (headerEnd < 0)
      throw new InvalidDataException($"Der EVT-Dateikopf in '{path}' ist unvollstaendig.");

    var header = Ansi.GetString(decoded, 0, headerEnd);
    var legacy = header.IndexOf("Version=2", StringComparison.Ordinal) < 0;
    var start = headerEnd + 1;
    while (start < decoded.Length - 1)
    {
      var end = Array.IndexOf(decoded, (byte)0, start);
      if (end < 0 || end >= decoded.Length - 1)
        throw new InvalidDataException($"Ungueltiger EVT-Datensatz in '{path}'.");

      var raw = Ansi.GetString(decoded, start, end - start);
      var id = Regex.Match(raw, @"^\x0f!([^\x00-\x1f]+)");
      if (id.Success && string.Equals(id.Groups[1].Value, recordId, StringComparison.OrdinalIgnoreCase))
      {
        return (raw, legacy);
      }

      start = end + 1;
    }

    return null;
  }

  private List<EvtParagraph> ReadEvtParagraphs(string raw, bool legacy)
  {
    var paragraphs = new List<EvtParagraph>();
    var text = new StringBuilder();
    byte style = 0;
    var hidden = false;

    void FinishParagraph()
    {
      var value = text.ToString();
      if (style != 0 || value.Length > 0)
        paragraphs.Add(new EvtParagraph(style, value));

      text.Clear();
      style = 0;
    }

    for (var i = 0; i < raw.Length; i++)
    {
      var character = raw[i];
      if (character == '\x1f')
      {
        if (++i >= raw.Length)
          throw new InvalidDataException("Unvollstaendiger EVT-Formatbefehl.");

        var command = raw[i];
        if (command == '\u00de' || command == '\u00ac' || command == '\u00a7')
        {
          FinishParagraph();
          hidden = false;
          if ((command == '\u00de' || command == '\u00ac')
            && i + 1 < raw.Length && raw[i + 1] == '\x1d')
            i++;
        }
        else if (command == '~')
          text.Append("    ");
        else if (command != '1' && command != 'b' && command != 'i' && command != 'u')
          throw new InvalidDataException($"Unbekannter EVT-Formatbefehl: {(int)command:X2}");

        continue;
      }

      if (character == '\x0f')
      {
        hidden = true;
        continue;
      }

      if (character == '\x1d' || (legacy && character == '\x12'))
      {
        FinishParagraph();
        hidden = false;
        continue;
      }

      if (character < ' ')
      {
        if (!hidden && style == 0)
          style = (byte)character;
        hidden = false;
        continue;
      }

      if (!hidden)
        text.Append(character);
    }

    FinishParagraph();
    return paragraphs;
  }

  private IReadOnlyList<string> FormatPsalmVerses(IEnumerable<string> sourceLines)
  {
    var lines = sourceLines
      .Where(line => !string.IsNullOrWhiteSpace(line))
      .Select(line => new
      {
        Text = line.Trim(),
        Indented = line.StartsWith("    ", StringComparison.Ordinal)
      })
      .ToList();

    if (lines.Count == 0)
      throw new InvalidDataException("Der Psalm-Datensatz enthaelt keine Verse.");

    var verses = new List<string>();
    var currentVerse = new List<string>();
    var currentVerseHasIndent = false;
    var hasIndentation = lines.Any(line => line.Indented);

    void FinishVerse()
    {
      if (currentVerse.Count == 0)
        return;

      verses.Add(String.Join(Environment.NewLine, currentVerse));
      currentVerse.Clear();
      currentVerseHasIndent = false;
    }

    foreach (var line in lines)
    {
      if (!hasIndentation || (!line.Indented && currentVerseHasIndent))
        FinishVerse();

      currentVerse.Add(line.Text);
      if (line.Indented)
        currentVerseHasIndent = true;
    }

    FinishVerse();
    return verses;
  }

  private sealed record EvtParagraph(byte Style, string Text);
  private sealed record EvtSource(string Name, byte[] Bytes, bool IsDecoded);

  private Gemeindelied ReadSongFromLines(
    string[] lines,
    int headingIndex,
    string title,
    int songNumber,
    bool requireVerses = true)
  {
    var verses = new Dictionary<int, string>();
    var verseNumber = 0;
    var verseLines = new List<string>();

    void FinishVerse()
    {
      if (verseNumber <= 0)
        return;

      var text = string.Join(Environment.NewLine, verseLines)
        .Trim();
      if (!string.IsNullOrWhiteSpace(text))
        verses[verseNumber] = text;

      verseLines.Clear();
    }

    for (var i = headingIndex + 1; i < lines.Length; i++)
    {
      var line = lines[i].TrimEnd();
      var heading = SongHeading.Match(line.Trim());
      if (heading.Success)
        break;

      var verse = VerseHeading.Match(line);
      if (verse.Success)
      {
        FinishVerse();
        verseNumber = int.Parse(verse.Groups["number"].Value);
        var text = verse.Groups["text"].Value.Trim();
        if (!string.IsNullOrEmpty(text))
          verseLines.Add(text);
        continue;
      }

      if (verseNumber == 0)
        continue;

      if (IsVerseMetadata(line))
      {
        FinishVerse();
        verseNumber = 0;
        continue;
      }

      if (line.Length > 0)
        verseLines.Add(line);
    }

    FinishVerse();

    if (verses.Count == 0 && requireVerses)
      throw new InvalidDataException($"Für EG {songNumber} wurden keine nummerierten Verse gefunden.");

    return new Gemeindelied(songNumber.ToString(), title, verses);
  }

  private byte[] DecodeEvt(byte[] source)
  {
    var result = new byte[source.Length];
    uint state = 0;
    for (var i = 0; i < source.Length; i++)
    {
      state = unchecked(state * 0x15A4E351u + 1u);
      var plain = (byte)(source[i] ^ ((state >> 16) & 255));
      result[i] = plain;
      if (plain == 0)
        state = (uint)(i + 1);
    }

    return result;
  }

  private string PlainText(string raw, bool legacy)
  {
    var text = new StringBuilder();
    var hidden = false;
    for (var i = 0; i < raw.Length; i++)
    {
      var character = raw[i];
      if (character == '\x1f')
      {
        if (++i >= raw.Length)
          throw new InvalidDataException("Unvollstaendiger EVT-Formatbefehl.");

        var command = raw[i];
        if (command == '\u00de' || command == '\u00ac')
        {
          text.Append('\n');
          hidden = false;
          if (i + 1 < raw.Length && raw[i + 1] == '\x1d')
            i++;
        }
        else if (command == '\u00a7')
          text.Append('\n');
        else if (command == '~')
          text.Append("    ");
        else if (command != '1' && command != 'b' && command != 'i' && command != 'u')
          throw new InvalidDataException($"Unbekannter EVT-Formatbefehl: {(int)command:X2}");

        continue;
      }

      if (character == '\x0f')
      {
        hidden = true;
        continue;
      }

      if (character == '\x1d' || (legacy && character == '\x12'))
      {
        text.Append('\n');
        hidden = false;
        continue;
      }

      if (character < ' ')
      {
        hidden = false;
        continue;
      }

      if (!hidden)
        text.Append(character);
    }

    var value = Regex.Replace(text.ToString(), @"[ \t]+\n", "\n");
    value = Regex.Replace(value, @"\n{3,}", "\n\n");
    return value.Trim();
  }

  private static Encoding CreateAnsiEncoding()
  {
    Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    return Encoding.GetEncoding(1252);
  }

  private string? ResolveEvtFile() => _sourcePath;

  private bool IsVerseMetadata(string line)
  {
    var trimmed = line.TrimStart();
    return FootnoteHeading.IsMatch(line)
      || trimmed.StartsWith("Text:", StringComparison.OrdinalIgnoreCase)
      || trimmed.StartsWith("Melodie:", StringComparison.OrdinalIgnoreCase)
      || trimmed.StartsWith("Satz:", StringComparison.OrdinalIgnoreCase)
      || trimmed.StartsWith("Wiederholung", StringComparison.OrdinalIgnoreCase)
      || trimmed.StartsWith("Notenbild", StringComparison.OrdinalIgnoreCase)
      || trimmed.StartsWith("Einstimmig", StringComparison.OrdinalIgnoreCase)
      || trimmed.StartsWith("Mehrstimmig", StringComparison.OrdinalIgnoreCase)
      || trimmed.StartsWith("Kanon", StringComparison.OrdinalIgnoreCase)
      || trimmed.StartsWith("Zu diesem Lied", StringComparison.OrdinalIgnoreCase);
  }

}
