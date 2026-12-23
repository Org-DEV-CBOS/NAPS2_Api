using System.Text;
using Cbos.FileProcessing;
using NAPS2.LocalServer;
using NAPS2.Pdf;
using NAPS2.Sdk.Tests;
using Xunit;

namespace NAPS2.Lib.Tests.LocalServer;

public class ScanCompressorTests : ContextualTests
{
    private readonly ScanCompressor _compressor;

    public ScanCompressorTests()
    {
        _compressor = new ScanCompressor(new FileProcessor(), ScanningContext);
    }

    [Fact]
    public async Task CompressesPdf()
    {
        var pdf = await CreatePdf();

        var scan = Assert.Single(await _compressor.Compress([("scan.pdf", pdf)]));

        Assert.Equal("scan.pdf", scan.FileName);
        Assert.Same(pdf, scan.Original);
        Assert.True(scan.SavedBytes > 0);
        Assert.Equal("%PDF-", Encoding.ASCII.GetString(scan.Result, 0, 5));
        using var before = Render(scan.Original);
        using var after = Render(scan.Result);
        Assert.Equal((before.Width, before.Height), (after.Width, after.Height));
    }

    [Fact]
    public async Task KeepsScansThatCannotBeCompressed()
    {
        var damaged = Encoding.ASCII.GetBytes("%PDF-1.4 damaged");
        var image = new byte[] { 0xFF, 0xD8, 0xFF, 0 };

        var scans = await _compressor.Compress([("damaged.pdf", damaged), ("page.jpg", image)]);

        Assert.Equal(["damaged.pdf", "page.jpg"], scans.Select(x => x.FileName));
        Assert.Same(damaged, scans[0].Result);
        Assert.Same(image, scans[1].Result);
        Assert.Equal([true, false], scans.Select(x => x.IsPdf));
    }

    private async Task<byte[]> CreatePdf()
    {
        using var stream = new MemoryStream();
        using var image = CreateScannedImage();
        Assert.True(await new PdfExporter(ScanningContext).Export(stream, [image]));
        return stream.ToArray();
    }

    private IMemoryImage Render(byte[] pdf) =>
        new PdfiumPdfRenderer { NoExtraction = true }.RenderPage(ImageContext, pdf, pdf.Length, PdfRenderSize.FromDpi(72), 0);
}
