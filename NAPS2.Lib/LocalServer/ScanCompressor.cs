using Cbos.FileProcessing;
using Microsoft.Extensions.Logging;
using NAPS2.Scan;

namespace NAPS2.LocalServer;

/// <summary>
/// Compresses scanned PDFs as far as possible before they are returned by the local API.
/// </summary>
public class ScanCompressor
{
    private readonly IFileProcessor _fileProcessor;
    private readonly ScanningContext _scanningContext;

    public ScanCompressor(IFileProcessor fileProcessor, ScanningContext scanningContext)
    {
        _fileProcessor = fileProcessor;
        _scanningContext = scanningContext;
    }

    public async Task<List<CompressedScan>> Compress(IEnumerable<(string FileName, byte[] Content)> files)
    {
        var results = new List<CompressedScan>();
        foreach (var (fileName, content) in files)
        {
            var scan = new CompressedScan(fileName, content, content);
            results.Add(scan.IsPdf ? scan with { Result = await CompressPdf(fileName, content) } : scan);
        }
        return results;
    }

    private async Task<byte[]> CompressPdf(string fileName, byte[] content)
    {
        try
        {
            var result = await _fileProcessor.CompressAsync(new FileContent(fileName, content), CompressionLevel.High);
            return result.File.Content;
        }
        catch (FileProcessingException ex)
        {
            // Never lose a scan because it can't be compressed, e.g. a batch saved with a password
            _scanningContext.Logger.LogError(ex, "Could not compress the scan ({Error})", ex.Error);
            return content;
        }
    }
}
