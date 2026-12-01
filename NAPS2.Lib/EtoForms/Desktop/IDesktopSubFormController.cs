namespace NAPS2.EtoForms.Desktop;

public interface IDesktopSubFormController
{
    IDesktopSubFormController WithSelection(Func<ListSelection<UiImage>> selectionFunc);
    void ShowCropForm();
    void ShowBrightnessContrastForm();
    void ShowHueSaturationForm();
    void ShowBlackWhiteForm();
    void ShowSharpenForm();
    void ShowSplitForm();
    void ShowCombineForm();
    void ShowRotateForm();
    void ShowProfilesForm();
    void ShowOcrForm();
    void ShowBatchScanForm();
    /// <summary>Set by <see cref="ShowBatchScanForm"/> after the dialog closes.</summary>
    bool LastBatchCompleted { get; }
    /// <summary>Set by <see cref="ShowBatchScanForm"/> after the dialog closes.</summary>
    bool LastBatchFailed { get; }
    void ShowScannerSharingForm();
    void ShowViewerForm();
    void ShowPdfSettingsForm();
    void ShowImageSettingsForm();
    void ShowEmailSettingsForm();
    void ShowAboutForm();
    void ShowSettingsForm();
}