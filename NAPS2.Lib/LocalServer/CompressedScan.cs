namespace NAPS2.LocalServer;

/// <summary>
/// A scanned file before and after compression.
/// </summary>
/// <param name="FileName">The file name, without a directory.</param>
/// <param name="Original">The file as it was scanned.</param>
/// <param name="Result">The compressed file, or the original if it couldn't be made smaller.</param>
public record CompressedScan(string FileName, byte[] Original, byte[] Result)
{
    /// <summary>
    /// Whether this is a PDF. Batch scans can also be saved as images, which are left alone.
    /// </summary>
    public bool IsPdf => Path.GetExtension(FileName).Equals(".pdf", StringComparison.OrdinalIgnoreCase);

    public long SavedBytes => Original.LongLength - Result.LongLength;
}
