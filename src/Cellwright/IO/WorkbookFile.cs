namespace Cellwright;

/// <summary>Publishes a complete document only after the writer and its file have closed.</summary>
internal static class WorkbookFile
{
    internal static async ValueTask WriteAsync(
        string path, Func<Stream, ValueTask> write, CancellationToken cancellationToken)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        cancellationToken.ThrowIfCancellationRequested();

        string destination = Path.GetFullPath(path);
        string temporary = Path.Combine(Path.GetDirectoryName(destination)!, $".cellwright-{Guid.NewGuid():N}.tmp");
        bool replace = File.Exists(destination);
        var options = new FileStreamOptions
        {
            Mode = FileMode.CreateNew,
            Access = FileAccess.Write,
            Share = FileShare.None,
            Options = FileOptions.Asynchronous,
            BufferSize = 64 * 1024,
        };
        if (replace && !OperatingSystem.IsWindows())
            options.UnixCreateMode = File.GetUnixFileMode(destination);

        // CreateNew must succeed before we take responsibility for deleting the temporary path.
        var stream = new FileStream(temporary, options);
        try
        {
            await using (stream.ConfigureAwait(false))
                await write(stream).ConfigureAwait(false);

            cancellationToken.ThrowIfCancellationRequested();
            if (replace)
                File.Replace(temporary, destination, destinationBackupFileName: null);
            else
                File.Move(temporary, destination);
        }
        catch
        {
            // Cleanup must not hide a serialization, cancellation or replacement failure.
            try { File.Delete(temporary); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            throw;
        }
    }
}
