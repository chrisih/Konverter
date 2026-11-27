namespace Konverter.Infrastructure.Storage;
public sealed class InsufficientStorageException() : IOException("Nicht genügend freier Speicherplatz im Datenverzeichnis. Bitte den Administrator verständigen.");

public static class DiskSpace
{
    public static void RequireAvailable(string directory, long minimumBytes)
    {
        if (minimumBytes < 0) throw new ArgumentOutOfRangeException(nameof(minimumBytes));
        if (new DriveInfo(Path.GetFullPath(directory)).AvailableFreeSpace < minimumBytes)
            throw new InsufficientStorageException();
    }
}
