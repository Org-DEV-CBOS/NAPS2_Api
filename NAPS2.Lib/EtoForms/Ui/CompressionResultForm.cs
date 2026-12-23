using System.Globalization;
using Eto.Drawing;
using Eto.Forms;
using Microsoft.Extensions.Logging;
using NAPS2.EtoForms.Layout;
using NAPS2.LocalServer;
using NAPS2.Pdf;
using NAPS2.Scan;

namespace NAPS2.EtoForms.Ui;

/// <summary>
/// Shows scanned PDFs before and after compression, side by side.
/// </summary>
public class CompressionResultForm : EtoFormBase
{
    private const int PREVIEW_DPI = 110;

    private readonly ScanningContext _scanningContext;
    private readonly Label _total = C.NoWrap(" ");
    private readonly DropDown _files = C.DropDown();
    private readonly Label _originalSize = C.NoWrap(" ");
    private readonly Label _compressedSize = C.NoWrap(" ");
    private readonly Drawable _originalPreview = new();
    private readonly Drawable _compressedPreview = new();
    private readonly string _tempFolder = Path.Combine(Paths.Temp, Path.GetRandomFileName());

    private Bitmap? _originalImage;
    private Bitmap? _compressedImage;
    private bool _isClosed;

    public CompressionResultForm(Naps2Config config, ScanningContext scanningContext) : base(config)
    {
        _scanningContext = scanningContext;
        _originalPreview.Paint += (_, e) => PaintPreview(_originalPreview, _originalImage, e);
        _compressedPreview.Paint += (_, e) => PaintPreview(_compressedPreview, _compressedImage, e);
    }

    public IReadOnlyList<CompressedScan> Scans { get; set; } = [];

    private CompressedScan SelectedScan => Scans[Math.Max(0, _files.SelectedIndex)];

    protected override void BuildLayout()
    {
        Title = UiStrings.CompressionFormTitle;
        Icon = Icons.favicon.ToEtoIcon();

        _total.Font = new Font(_total.Font.Family, _total.Font.Size * 3 / 2, FontStyle.Bold);
        _total.Text = GetSavedText(Scans.Sum(x => x.Original.LongLength), Scans.Sum(x => x.SavedBytes));

        foreach (var scan in Scans)
        {
            _files.Items.Add($"{scan.FileName} - {GetSavedText(scan.Original.LongLength, scan.SavedBytes)}");
        }
        _files.SelectedIndex = 0;
        _files.SelectedIndexChanged += (_, _) => ShowSelectedScan();

        LayoutController.Content = L.Column(
            _total,
            Scans.Count > 1 ? _files : C.None(),
            L.Row(
                L.Column(
                    _originalSize,
                    _originalPreview.NaturalSize(380, 440).Scale(),
                    C.Button(UiStrings.CompressionOpenOriginal, () => Open(SelectedScan.Original, "original"))
                ).Scale(),
                L.Column(
                    _compressedSize,
                    _compressedPreview.NaturalSize(380, 440).Scale(),
                    C.Button(UiStrings.CompressionOpenCompressed, () => Open(SelectedScan.Result, "compressed"))
                ).Scale()
            ).Scale(),
            L.Row(
                C.Filler(),
                C.Button(MiscResources.Close, Close)
            )
        );
        ShowSelectedScan();
    }

    /// <summary>
    /// Describes a saving, e.g. "Saved 1.2 MB (64%)".
    /// </summary>
    public static string GetSavedText(long originalBytes, long savedBytes)
    {
        if (savedBytes <= 0) return UiStrings.CompressionNothingSaved;
        // Rounding down never claims that everything was saved
        var percent = Math.Floor(100.0 * savedBytes / originalBytes);
        return string.Format(UiStrings.CompressionSavedFormat, FormatSize(savedBytes), percent);
    }

    public static string FormatSize(long bytes)
    {
        const double kb = 1024;
        const double mb = kb * 1024;
        return bytes < mb
            ? string.Format(CultureInfo.CurrentCulture, "{0:0.#} KB", bytes / kb)
            : string.Format(CultureInfo.CurrentCulture, "{0:0.##} MB", bytes / mb);
    }

    private void ShowSelectedScan()
    {
        var scan = SelectedScan;
        _originalSize.Text = string.Format(UiStrings.CompressionOriginalFormat, FormatSize(scan.Original.LongLength));
        _compressedSize.Text = string.Format(UiStrings.CompressionCompressedFormat, FormatSize(scan.Result.LongLength));
        SetPreviews(null, null);

        // Rendering takes a moment, so it must not block the app
        Task.Run(() =>
        {
            var original = RenderFirstPage(scan.Original);
            var compressed = RenderFirstPage(scan.Result);
            Invoker.Current.InvokeDispatch(() =>
            {
                using (original)
                using (compressed)
                {
                    if (_isClosed || SelectedScan != scan) return;
                    SetPreviews(original?.ToEtoImage(), compressed?.ToEtoImage());
                }
            });
        });
    }

    private IMemoryImage? RenderFirstPage(byte[] pdf)
    {
        try
        {
            return new PdfiumPdfRenderer { NoExtraction = true }.RenderPage(
                _scanningContext.ImageContext, pdf, pdf.Length, PdfRenderSize.FromDpi(PREVIEW_DPI), 0);
        }
        catch (Exception ex)
        {
            // The sizes and buttons still work without a preview, e.g. for a PDF with a password
            _scanningContext.Logger.LogError(ex, "Could not render a preview of the scan");
            return null;
        }
    }

    private void SetPreviews(Bitmap? original, Bitmap? compressed)
    {
        _originalImage?.Dispose();
        _compressedImage?.Dispose();
        _originalImage = original;
        _compressedImage = compressed;
        _originalPreview.Invalidate();
        _compressedPreview.Invalidate();
    }

    private static void PaintPreview(Drawable drawable, Bitmap? image, PaintEventArgs e)
    {
        if (image == null) return;
        var scale = Math.Min((float) drawable.Width / image.Width, (float) drawable.Height / image.Height);
        var (width, height) = (image.Width * scale, image.Height * scale);
        var (left, top) = ((drawable.Width - width) / 2, (drawable.Height - height) / 2);
        e.Graphics.DrawImage(image, left, top, width, height);
        e.Graphics.DrawRectangle(Colors.Gray, left, top, width - 1, height - 1);
    }

    private void Open(byte[] content, string version)
    {
        try
        {
            // Temp files are deleted when the app closes
            var folder = Path.Combine(_tempFolder, version);
            Directory.CreateDirectory(folder);
            var path = Path.Combine(folder, SelectedScan.FileName);
            if (!File.Exists(path))
            {
                File.WriteAllBytes(path, content);
            }
            ProcessHelper.OpenFile(path);
        }
        catch (Exception ex)
        {
            _scanningContext.Logger.LogError(ex, "Could not open the scan");
            MessageBox.Show(this, ex.Message, MessageBoxType.Error);
        }
    }

    protected override void OnClosed(EventArgs e)
    {
        base.OnClosed(e);
        _isClosed = true;
        SetPreviews(null, null);
    }
}
