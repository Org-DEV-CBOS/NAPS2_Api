using NAPS2.Scan;

namespace NAPS2.EtoForms.Desktop;

public interface IDesktopScanController
{
    /// <returns>False when the user cancels the scan or a dialog that gates it.</returns>
    Task<bool> ScanWithDevice(string deviceID);
    /// <returns>False when the user cancels the scan or a dialog that gates it.</returns>
    Task<bool> ScanDefault();
    /// <returns>False when the user cancels the scan or a dialog that gates it.</returns>
    Task<bool> ScanWithNewProfile();
    /// <returns>False when the user cancels the scan or a dialog that gates it.</returns>
    Task<bool> ScanWithProfile(ScanProfile profile);
}