using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Konverter;

public sealed record Gemeindelied(string Number, string Title, IReadOnlyDictionary<int, string> Verses);
public sealed record Psalm(string Reference, IReadOnlyList<string> Verses);

public static class GemeindeliedParser
{
  private const string EvtZipResourceName = "Konverter.Resources.Eg_All02.evt.zip";
  private const string EvtZipEntryName = "Eg_All02.evt";
  private static readonly string EmbeddedEvtSourceName = "resource:" + EvtZipResourceName;
  private static readonly object CacheLock = new();
  private static readonly Dictionary<string, Gemeindelied> SongCache = new(StringComparer.OrdinalIgnoreCase);
  private static readonly Dictionary<int, Psalm> PsalmCache = new();
  private static readonly Encoding Ansi = CreateAnsiEncoding();
  private static byte[]? _decodedEvt;
  private static string? _decodedEvtSource;
  private static EvtSource? _embeddedEvtSource;

  private static readonly Regex SongHeading = new(
    @"^EG\s*(?<number>\d+)(?:\.(?<suffix>\d+))?\s+(?<title>.+?)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex WSongHeading = new(
    @"^W\s*(?<number>\d+)\s+(?<title>.+?)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex VerseHeading = new(
    @"^\s*(?<number>\d+)\s*(?:(?<languageBefore>dt|de|deutsch|en|eng|engl|fr|fra|franz|es|spa|span|it|ita|la|lat)\s*[.)]|[.)]\s*(?:(?<languageAfter>dt|de|deutsch|en|eng|engl|fr|fra|franz|es|spa|span|it|ita|la|lat)\s*[.)]?)?)\s*(?<text>.*)$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex RepeatedRefrainInstruction = new(
    @"\b(?:Kehrvers|Refrain)\b.*\bnach\s+jeder\s+Strophe\b.*\bwiederholt\b|\bnach\s+jeder\s+Strophe\b.*\b(?:Kehrvers|Refrain)\b.*\bwiederholt\b",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex FootnoteHeading = new(
    @"^\s*[a-z]\)\s+\S",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex NumberSelection = new(
    @"^\s*EG\s*(?<song>\d+)\s*(?:[,;:.]\s*)?(?<verses>.*)$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex PsalmSelection = new(
    @"^\s*EG\s*(?<number>\d+)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex ExactSongSelection = new(
    @"^\s*EG\s*(?<number>\d+\.\d+)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex PsalmRecordHeading = new(
    @"^\s*W\s*(?<number>\d+)\s+(?<reference>\S(?:.*?\S)?)\s*$",
    RegexOptions.Compiled | RegexOptions.IgnoreCase);

  private static readonly Regex VerseRange = new(
    @"^\s*(?<first>\d+)\s*(?:[-–]\s*(?<last>\d+)\s*)?$",
    RegexOptions.Compiled);

  public static (int SongNumber, IReadOnlyList<int> VerseNumbers) ParseSelection(string? value)
  {
    if (string.IsNullOrWhiteSpace(value))
      throw new FormatException("Die EG-Versauswahl ist leer.");

    var selection = NumberSelection.Match(value.Trim());
    if (!selection.Success)
      throw new FormatException($"Ungültiges Format für Gemeindelied: '{value}'. Erwartet wird 'EG 152, 1,3-5+9'.");

    var songNumber = int.Parse(selection.Groups["song"].Value);
    var verseText = selection.Groups["verses"].Value.Trim();
    if (string.IsNullOrWhiteSpace(verseText))
      return (songNumber, Array.Empty<int>());

    var verseNumbers = new SortedSet<int>();
    foreach (var token in Regex.Split(verseText, @"[,+]")
      .Select(v => v.Trim())
      .Where(v => v.Length > 0))
    {
      var range = VerseRange.Match(token);
      if (!range.Success)
        throw new FormatException($"Ungültige Versangabe '{token}' in '{value}'.");

      var first = int.Parse(range.Groups["first"].Value);
      var last = range.Groups["last"].Success
        ? int.Parse(range.Groups["last"].Value)
        : first;

      if (last < first)
        throw new FormatException($"Die Versangabe '{token}' hat einen ungültigen Bereich.");

      for (var verse = first; verse <= last; verse++)
        verseNumbers.Add(verse);
    }

    return (songNumber, verseNumbers.ToList());
  }

  public static void Initialize()
  {
    lock (CacheLock)
    {
      if (_embeddedEvtSource != null)
        return;

      using var resource = typeof(GemeindeliedParser).Assembly.GetManifestResourceStream(EvtZipResourceName);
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

  public static Gemeindelied ReadSong(int songNumber)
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
      var record = TryFindEvtRecord(_decodedEvt!, source.Name, recordId);
      Gemeindelied song;
      if (record.HasValue)
      {
        song = ReadSongFromEvtRecord(record.Value.Raw, record.Value.Legacy, source.Name, recordId);
      }
      else
      {
        var fallbackRecordId = $"W{songNumber}";
        var fallbackRecord = TryFindEvtRecord(_decodedEvt!, source.Name, fallbackRecordId);
        if (!fallbackRecord.HasValue)
          throw new FileNotFoundException(
            $"Datensatz '{recordId}' und Fallback-Datensatz '{fallbackRecordId}' wurden in '{source.Name}' nicht gefunden.",
            source.Name);

        song = ReadSongFromWRecord(fallbackRecord.Value.Raw, fallbackRecord.Value.Legacy, songNumber);
      }

      SongCache[recordId] = song;
      return song;
    }
  }

  public static (Gemeindelied Song, IReadOnlyList<int> VerseNumbers) ReadSongSelection(string? value)
  {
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
          var exactSong = TryReadSongFromEvtRecord(_decodedEvt!, source.Name, recordId);
          if (exactSong != null)
          {
            SongCache[recordId] = exactSong;
            return (exactSong, exactSong.Verses.Keys.OrderBy(number => number).ToList());
          }
        }
      }
    }

    var (songNumber, verseNumbers) = ParseSelection(value);
    var song = ReadSong(songNumber);
    return (song, verseNumbers.Count == 0
      ? song.Verses.Keys.OrderBy(number => number).ToList()
      : verseNumbers);
  }

  public static bool TryParsePsalmNumber(string? value, out int number)
  {
    var match = PsalmSelection.Match(value ?? string.Empty);
    number = 0;
    return match.Success && int.TryParse(match.Groups["number"].Value, out number);
  }

  public static Psalm ReadPsalm(int egNumber)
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
        throw new FileFormatException($"Der Datensatz W {egNumber} hat keine passende Ueberschrift in '{source.Name}'.");

      var verses = FormatPsalmVerses(paragraphs
        .Where(paragraph => paragraph.Style == 0x01)
        .Select(paragraph => paragraph.Text));
      var psalm = new Psalm(heading.Groups["reference"].Value, verses);
      PsalmCache[egNumber] = psalm;
      return psalm;
    }
  }

  private static EvtSource? LoadEvtSource()
  {
    if (_embeddedEvtSource == null)
      Initialize();

    if (_embeddedEvtSource != null)
      return _embeddedEvtSource;

    var path = ResolveEvtFile();
    return path == null ? null : new EvtSource(path, File.ReadAllBytes(path), false);
  }

  private static void EnsureDecodedEvt(EvtSource source)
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

  private static Gemeindelied ReadSongFromEvtRecord(byte[] decoded, string path, string recordId)
  {
    return TryReadSongFromEvtRecord(decoded, path, recordId)
      ?? throw new FileNotFoundException($"Datensatz '{recordId}' wurde in '{path}' nicht gefunden.", path);
  }

  private static Gemeindelied? TryReadSongFromEvtRecord(byte[] decoded, string path, string recordId)
  {
    var record = TryFindEvtRecord(decoded, path, recordId);
    if (record.HasValue)
      return ReadSongFromEvtRecord(record.Value.Raw, record.Value.Legacy, path, recordId);

    if (!recordId.StartsWith("Eg", StringComparison.OrdinalIgnoreCase))
      return null;

    var songNumberText = recordId.Substring(2).Split('.')[0];
    if (!int.TryParse(songNumberText, out var songNumber))
      return null;

    var fallbackRecord = TryFindEvtRecord(decoded, path, $"W{songNumber}");
    return fallbackRecord.HasValue
      ? ReadSongFromWRecord(fallbackRecord.Value.Raw, fallbackRecord.Value.Legacy, songNumber)
      : null;
  }

  private static Gemeindelied ReadSongFromWRecord(string raw, bool legacy, int songNumber)
  {
    var paragraphs = ReadEvtParagraphs(raw, legacy);
    var headingIndex = paragraphs.FindIndex(paragraph =>
    {
      if (paragraph.Style != 0x0e)
        return false;

      var heading = WSongHeading.Match(paragraph.Text.Trim());
      return heading.Success && int.Parse(heading.Groups["number"].Value) == songNumber;
    });
    if (headingIndex < 0)
      throw new InvalidDataException($"Der EVT-Datensatz 'W{songNumber}' hat keinen passenden Titel.");

    var heading = WSongHeading.Match(paragraphs[headingIndex].Text.Trim());
    var lines = paragraphs
      .Skip(headingIndex + 1)
      .Where(paragraph => paragraph.Style == 0x09
        || paragraph.Style == 0x01
        || paragraph.Style == 0x10)
      .Select(paragraph => paragraph.Text.TrimEnd())
      .ToArray();

    return ReadSongFromLines(lines, -1, heading.Groups["title"].Value, songNumber);
  }

  private static Gemeindelied ReadSongFromEvtRecord(
    string raw,
    bool legacy,
    string path,
    string recordId)
  {
    var paragraphs = ReadEvtParagraphs(raw, legacy);
    var lines = paragraphs
      .Where(paragraph => paragraph.Style == 0x0e
        || paragraph.Style == 0x09
        || paragraph.Style == 0x01
        || paragraph.Style == 0x10)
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
      throw new FileFormatException($"Der EVT-Datensatz '{recordId}' enthaelt keinen Liedtext.");

    return new Gemeindelied(
      recordId.Substring(2),
      title,
      new Dictionary<int, string> { [1] = verseText });
  }

  private static (string Raw, bool Legacy) FindEvtRecord(byte[] decoded, string path, string recordId)
  {
    var record = TryFindEvtRecord(decoded, path, recordId);
    if (record.HasValue)
      return record.Value;
    throw new FileNotFoundException($"Datensatz '{recordId}' wurde in '{path}' nicht gefunden.", path);
  }

  private static (string Raw, bool Legacy)? TryFindEvtRecord(byte[] decoded, string path, string recordId)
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

  private static List<EvtParagraph> ReadEvtParagraphs(string raw, bool legacy)
  {
    var paragraphs = new List<EvtParagraph>();
    var text = new StringBuilder();
    byte style = 0;
    var hidden = false;
    var skipSuperscript = false;

    void FinishParagraph()
    {
      var value = text.ToString();
      if (style != 0 || value.Length > 0)
        paragraphs.Add(new EvtParagraph(style, value));

      text.Clear();
      style = 0;
      skipSuperscript = false;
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
        else if (character == 0x03)
          skipSuperscript = true;
        else if (character == 0x01)
          skipSuperscript = false;
        hidden = false;
        continue;
      }

      if (!hidden && !skipSuperscript)
        text.Append(character);
    }

    FinishParagraph();
    return paragraphs;
  }

  private static IReadOnlyList<string> FormatPsalmVerses(IEnumerable<string> sourceLines)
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
      throw new FileFormatException("Der Datensatz enthaelt keinen Gebetstext.");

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

  private static Gemeindelied ReadSongFromLines(
    string[] lines,
    int headingIndex,
    string title,
    int songNumber,
    bool requireVerses = true)
  {
    var verses = new Dictionary<int, string>();
    var verseNumber = 0;
    var verseLines = new List<string>();
    var unnumberedLines = new List<string>();
    var currentVerseIsGerman = true;
    var hasStartedVerse = false;
    var hasRepeatedRefrain = false;

    void FinishVerse()
    {
      if (verseNumber <= 0)
        return;

      var text = string.Join(Environment.NewLine, verseLines)
        .Trim();
      if (!string.IsNullOrWhiteSpace(text)
        && (currentVerseIsGerman || !verses.ContainsKey(verseNumber)))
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
        var language = verse.Groups["languageBefore"].Success
          ? verse.Groups["languageBefore"].Value
          : verse.Groups["languageAfter"].Value;
        currentVerseIsGerman = string.IsNullOrEmpty(language)
          || language.Equals("dt", StringComparison.OrdinalIgnoreCase)
          || language.Equals("de", StringComparison.OrdinalIgnoreCase)
          || language.Equals("deutsch", StringComparison.OrdinalIgnoreCase);
        hasStartedVerse = true;
        var text = verse.Groups["text"].Value.Trim();
        if (!string.IsNullOrEmpty(text))
          verseLines.Add(text);
        continue;
      }

      if (RepeatedRefrainInstruction.IsMatch(line))
        hasRepeatedRefrain = true;

      if (verseNumber == 0)
      {
        if (!hasStartedVerse && line.Length > 0 && !IsVerseMetadata(line))
          unnumberedLines.Add(line);
        continue;
      }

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

    if (verses.Count == 0 && unnumberedLines.Count > 0)
      verses[1] = string.Join(Environment.NewLine, unnumberedLines).Trim();
    else if (hasRepeatedRefrain && unnumberedLines.Count > 0)
    {
      var refrain = string.Join(Environment.NewLine, unnumberedLines).Trim();
      foreach (var number in verses.Keys.ToList())
        verses[number] = $"{verses[number]}{Environment.NewLine}{refrain}";
    }

    if (verses.Count == 0 && requireVerses)
      throw new FileFormatException($"Für EG {songNumber} wurden keine nummerierten Verse gefunden.");

    return new Gemeindelied(songNumber.ToString(), title, verses);
  }

  private static byte[] DecodeEvt(byte[] source)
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

  private static string PlainText(string raw, bool legacy)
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

  private static string? ResolveEvtFile()
  {
    var candidates = new[]
    {
      Path.Combine(AppContext.BaseDirectory, "eg_all02", "Eg_All02.evt"),
      Path.Combine(@"C:\bibel digital", "eg_all02", "Eg_All02.evt"),
      Path.Combine(Directory.GetCurrentDirectory(), "eg_all02", "Eg_All02.evt")
    };

    return candidates.FirstOrDefault(File.Exists);
  }

  private static bool IsVerseMetadata(string line)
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
      || trimmed.StartsWith("Zu diesem Lied", StringComparison.OrdinalIgnoreCase)
      || RepeatedRefrainInstruction.IsMatch(trimmed);
  }

}
