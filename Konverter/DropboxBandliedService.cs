using Dropbox.Api;
using Dropbox.Api.Files;
using System.IO;
using System.Linq;
using System.Windows;
using Application = System.Windows.Application;

namespace Konverter;

internal static class DropboxBandliedService
{
  private const string DropboxAppKey = "00k3px1id0wizbq";
  private const string RedirectUri = "https://localhost/authorize";
  private const string SharedFolderUrl =
    "https://www.dropbox.com/scl/fo/jfgft0xwmsydjnpuknzlc/AHdE8tNYQzTq_Uw-qILs_MI?rlkey=gx5z84i6ee06gl3l7agw6036e&e=1&dl=0";
  private static readonly object SyncRoot = new();
  private static DropboxClient? _client;
  private static IReadOnlyList<SharedPowerPoint>? _powerPoints;

  public static string DownloadByTitle(string title)
  {
    if (string.IsNullOrWhiteSpace(title))
      throw new ArgumentException("Für das Bandlied wurde kein Titel angegeben.", nameof(title));

    var normalizedTitle = NormalizeTitle(title);
    if (normalizedTitle.Length == 0)
      throw new ArgumentException($"Der Bandlied-Titel '{title}' enthält keine vergleichbaren Zeichen.", nameof(title));

    var powerPoints = ListPowerPoints();
    var matches = powerPoints
      .Where(file => string.Equals(
        NormalizeTitle(GetFileTitle(file.Metadata)),
        normalizedTitle,
        StringComparison.Ordinal))
      .ToList();

    if (matches.Count == 0)
    {
      matches = powerPoints
        .Where(file => NormalizeTitle(GetFileTitle(file.Metadata))
          .Contains(normalizedTitle, StringComparison.Ordinal))
        .ToList();
    }

    if (matches.Count == 0)
    {
      var availableFiles = string.Join(", ", powerPoints
        .Select(file => file.Metadata.Name)
        .Take(10));
      throw new FileNotFoundException(
        $"In der Dropbox-Freigabe wurde keine PowerPoint für '{title}' gefunden. " +
        $"Durchsuchte PowerPoints: {powerPoints.Count}. " +
        (availableFiles.Length > 0 ? $"Beispiele: {availableFiles}" : "Es wurden keine PowerPoints aufgelistet."));
    }

    if (matches.Count > 1)
      throw new InvalidOperationException(
        $"Der Titel '{title}' passt auf mehrere PowerPoints: " +
        $"{string.Join(", ", matches.Select(file => file.RelativePath))}.");

    return Download(matches[0]);
  }

  public static void Dispose()
  {
    lock (SyncRoot)
    {
      _client?.Dispose();
      _client = null;
      _powerPoints = null;
    }
  }

  private static IReadOnlyList<SharedPowerPoint> ListPowerPoints()
  {
    lock (SyncRoot)
    {
      if (_powerPoints != null)
        return _powerPoints;

      var client = GetClient();
      var sharedLink = new SharedLink(SharedFolderUrl);
      var files = new List<SharedPowerPoint>();
      var folders = new Queue<string>();
      var visitedFolders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
      folders.Enqueue(string.Empty);

      while (folders.Count > 0)
      {
        var folderPath = folders.Dequeue();
        if (!visitedFolders.Add(folderPath))
          continue;

        var page = client.Files.ListFolderAsync(
          path: folderPath,
          recursive: false,
          sharedLink: sharedLink).GetAwaiter().GetResult();

        while (true)
        {
          foreach (var entry in page.Entries)
          {
            if (entry.AsFile is FileMetadata file
              && (string.Equals(Path.GetExtension(file.Name), ".ppt", StringComparison.OrdinalIgnoreCase)
                || string.Equals(Path.GetExtension(file.Name), ".pptx", StringComparison.OrdinalIgnoreCase)))
              files.Add(new SharedPowerPoint(file, CombineDropboxPath(folderPath, file.Name)));
            else if (entry.AsFolder is FolderMetadata folder)
            {
              if (string.IsNullOrWhiteSpace(folder.Name))
                throw new InvalidDataException(
                  "Dropbox hat einen Unterordner ohne Namen geliefert.");
              folders.Enqueue(CombineDropboxPath(folderPath, folder.Name));
            }
          }

          if (!page.HasMore)
            break;

          page = client.Files.ListFolderContinueAsync(page.Cursor).GetAwaiter().GetResult();
        }
      }

      _powerPoints = files;
      return _powerPoints;
    }
  }

  private static string Download(SharedPowerPoint sharedPowerPoint)
  {
    var file = sharedPowerPoint.Metadata;
    var safeName = SanitizeFileName(file.Name);
    var extension = Path.GetExtension(safeName);
    var baseName = Path.GetFileNameWithoutExtension(safeName);
    var revision = SanitizeFileName(file.Rev);
    var cacheDirectory = Path.Combine(
      Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
      "Konverter",
      "Bandlieder");
    Directory.CreateDirectory(cacheDirectory);

    var destination = Path.Combine(cacheDirectory, $"{baseName}_{revision}{extension}");
    if (File.Exists(destination) && (ulong)new FileInfo(destination).Length == file.Size)
      return destination;

    var temporaryPath = destination + "." + Guid.NewGuid().ToString("N") + ".download";
    try
    {
      var response = GetClient().Sharing.GetSharedLinkFileAsync(
        SharedFolderUrl,
        sharedPowerPoint.RelativePath,
        null).GetAwaiter().GetResult();
      using var source = response.GetContentAsStreamAsync().GetAwaiter().GetResult();
      using (var target = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
      {
        source.CopyTo(target);
        if ((ulong)target.Length != file.Size)
          throw new InvalidDataException(
            $"Der Download von '{file.Name}' ist unvollständig (erwartet {file.Size} Bytes, erhalten {target.Length}).");
      }

      File.Move(temporaryPath, destination, true);
      return destination;
    }
    finally
    {
      if (File.Exists(temporaryPath))
        File.Delete(temporaryPath);
    }
  }

  private static DropboxClient GetClient()
  {
    lock (SyncRoot)
    {
      if (_client != null)
        return _client;

      var state = Guid.NewGuid().ToString("N");
      var authorizeUri = DropboxOAuth2Helper.GetAuthorizeUri(
        OAuthResponseType.Token,
        DropboxAppKey,
        RedirectUri,
        state,
        scopeList: new[] { "files.metadata.read", "files.content.read", "sharing.read" });
      var dispatcher = Application.Current?.Dispatcher
        ?? throw new InvalidOperationException("Die Dropbox-Anmeldung ist nur innerhalb der Anwendung verfügbar.");
      string? accessToken = null;
      string? loginError = null;

      dispatcher.Invoke(() =>
      {
        var login = new Login(DropboxAppKey, authorizeUri.AbsoluteUri, state);
        var owner = Application.Current.MainWindow;
        if (owner != null && owner.IsVisible)
          login.Owner = owner;

        login.ShowDialog();
        if (login.Result)
          accessToken = login.AccessToken;
        else
          loginError = login.Error;
      });

      if (string.IsNullOrWhiteSpace(accessToken))
        throw new InvalidOperationException(
          string.IsNullOrWhiteSpace(loginError)
            ? "Die Dropbox-Anmeldung wurde abgebrochen oder ist fehlgeschlagen."
            : loginError);

      _client = new DropboxClient(accessToken);
      return _client;
    }
  }

  private static string NormalizeTitle(string value)
  {
    return string.Concat(value.Where(char.IsLetterOrDigit).Select(char.ToUpperInvariant));
  }

  private static string GetFileTitle(FileMetadata file)
  {
    return Path.GetFileNameWithoutExtension(file.Name);
  }

  private static string CombineDropboxPath(string parentPath, string name)
  {
    return string.IsNullOrEmpty(parentPath)
      ? $"/{name}"
      : $"{parentPath.TrimEnd('/')}/{name}";
  }

  private static string SanitizeFileName(string value)
  {
    var invalidCharacters = Path.GetInvalidFileNameChars();
    var safeValue = string.Concat(value.Select(character =>
      invalidCharacters.Contains(character) ? '_' : character));
    return string.IsNullOrWhiteSpace(safeValue) ? "bandlied" : safeValue;
  }

  private sealed record SharedPowerPoint(FileMetadata Metadata, string RelativePath);
}
