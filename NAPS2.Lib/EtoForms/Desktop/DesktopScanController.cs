using NAPS2.EtoForms.Ui;
using NAPS2.Images;
using NAPS2.Logging;
using NAPS2.Scan;
#if !MAC
using NAPS2.Wia;
#endif

namespace NAPS2.EtoForms.Desktop;

public class DesktopScanController : IDesktopScanController
{
    private readonly Naps2Config _config;
    private readonly IProfileManager _profileManager;
    private readonly IFormFactory _formFactory;
    private readonly IScanPerformer _scanPerformer;
    private readonly DesktopImagesController _desktopImagesController;
    private readonly IDesktopSubFormController _desktopSubFormController;
    private readonly DesktopFormProvider _desktopFormProvider;
    private readonly ThumbnailController _thumbnailController;

    public DesktopScanController(Naps2Config config, IProfileManager profileManager, IFormFactory formFactory,
        IScanPerformer scanPerformer, DesktopImagesController desktopImagesController,
        IDesktopSubFormController desktopSubFormController, DesktopFormProvider desktopFormProvider,
        ThumbnailController thumbnailController)
    {
        _config = config;
        _profileManager = profileManager;
        _formFactory = formFactory;
        _scanPerformer = scanPerformer;
        _desktopImagesController = desktopImagesController;
        _desktopSubFormController = desktopSubFormController;
        _desktopFormProvider = desktopFormProvider;
        _thumbnailController = thumbnailController;
    }

    private ScanParams DefaultScanParams() =>
        new()
        {
            NoAutoSave = _config.Get(c => c.DisableAutoSave),
            OcrParams = _config.OcrAfterScanningParams(),
            ThumbnailSize = _thumbnailController.RenderSize
        };

    public async Task<bool> ScanWithDevice(string deviceID)
    {
        _desktopFormProvider.DesktopForm.BringToFront();
        ScanProfile? profile;
        if (_profileManager.DefaultProfile?.Device?.ID == deviceID)
        {
            // Try to use the default profile if it has the right device
            profile = _profileManager.DefaultProfile;
        }
        else
        {
            // Otherwise just pick any old profile with the right device
            // Not sure if this is the best way to do it, but it's hard to prioritize profiles
            profile = _profileManager.Profiles.FirstOrDefault(x => x.Device != null && x.Device.ID == deviceID);
        }
        if (profile == null)
        {
            if (_config.Get(c => c.NoUserProfiles) && _profileManager.Profiles.Any(x => x.IsLocked))
            {
                return false;
            }

            // No profile for the device we're scanning with, so prompt to create one
            var editSettingsForm = _formFactory.Create<EditProfileForm>();
            editSettingsForm.NewProfile = true;
            editSettingsForm.ScanProfile = _config.DefaultProfileSettings();
#if !MAC
#if NET6_0_OR_GREATER
            if (OperatingSystem.IsWindows())
            {
#endif
                try
                {
                    // Populate the device field automatically (because we can do that!)
                    using var deviceManager = new WiaDeviceManager();
                    using var device = deviceManager.FindDevice(deviceID);
                    editSettingsForm.SetDevice(new ScanDevice(Driver.Wia, deviceID, device.Name()));
                }
                catch (WiaException)
                {
                }
#if NET6_0_OR_GREATER
            }
#endif
#endif
            editSettingsForm.ShowModal();
            if (!editSettingsForm.Result)
            {
                return false;
            }
            profile = editSettingsForm.ScanProfile;
            _profileManager.Mutate(new ListMutation<ScanProfile>.Append(profile),
                ListSelection.Empty<ScanProfile>());
            MaybeSetDefaultProfile(profile);
        }

        // We got a profile, yay, so we can actually do the scan now
        return await DoScan(profile);
    }

    public async Task<bool> ScanDefault()
    {
        var action = _config.Get(c => c.ScanButtonDefaultAction);

        if (action == ScanButtonDefaultAction.AlwaysPrompt)
        {
            _desktopFormProvider.DesktopForm.ShowToolbarMenu(DesktopToolbarMenuType.Scan);
            return false;
        }
        if (_profileManager.DefaultProfile != null)
        {
            return await DoScan(_profileManager.DefaultProfile);
        }
        if (_profileManager.Profiles.Count == 0)
        {
            return await ScanWithNewProfile();
        }

        _desktopSubFormController.ShowProfilesForm();
        return true;
    }

    public async Task<bool> ScanWithNewProfile()
    {
        var editSettingsForm = _formFactory.Create<EditProfileForm>();
        editSettingsForm.NewProfile = true;
        editSettingsForm.ScanProfile = _config.DefaultProfileSettings();
        editSettingsForm.ShowModal();
        if (!editSettingsForm.Result)
        {
            return false;
        }
        _profileManager.Mutate(new ListMutation<ScanProfile>.Append(editSettingsForm.ScanProfile),
            ListSelection.Empty<ScanProfile>());
        MaybeSetDefaultProfile(editSettingsForm.ScanProfile);

        return await DoScan(editSettingsForm.ScanProfile);
    }

    public async Task<bool> ScanWithProfile(ScanProfile profile)
    {
        MaybeSetDefaultProfile(profile);
        return await DoScan(profile);
    }

    private void MaybeSetDefaultProfile(ScanProfile profile)
    {
        if (_config.Get(c => c.ScanChangesDefaultProfile) || _profileManager.DefaultProfile == null)
        {
            _profileManager.DefaultProfile = profile;
        }
    }

    private async Task<bool> DoScan(ScanProfile profile)
    {
        var scanParams = DefaultScanParams();
        // Completes as soon as the user cancels, so callers are not stuck waiting on the driver.
        var userCanceled = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        scanParams.UserCanceled = userCanceled;

        var images =
            _scanPerformer.PerformScan(profile, scanParams, _desktopFormProvider.DesktopForm.NativeHandle);
        var consume = ReceiveImages(images);
        await Task.WhenAny(consume, userCanceled.Task);
        if (userCanceled.Task.IsCompleted)
        {
            if (!consume.IsCompleted)
            {
                _ = consume.ContinueWith(t =>
                {
                    if (t.Exception != null)
                    {
                        Log.ErrorException("Scan ended after cancel", t.Exception);
                    }
                }, TaskContinuationOptions.OnlyOnFaulted);
            }
            return false;
        }

        await consume;
        return true;
    }

    private async Task ReceiveImages(IAsyncEnumerable<ProcessedImage> images)
    {
        var imageCallback = _desktopImagesController.ReceiveScannedImage();
        await foreach (var image in images)
        {
            imageCallback(image);
        }
        _desktopFormProvider.DesktopForm.BringToFront();
    }
}