using Autofac;
using Cbos.FileProcessing;
using NAPS2.EtoForms;
using NAPS2.EtoForms.Desktop;
using NAPS2.EtoForms.Notifications;
using NAPS2.ImportExport;
using NAPS2.Ocr;
using NAPS2.Pdf;
using NAPS2.Scan;
using NAPS2.Scan.Batch;
using NAPS2.Update;
using NAPS2.LocalServer;

namespace NAPS2.Modules;

/// <summary>
/// GUI-specific module used by GuiEntryPoint.
/// </summary>
public class GuiModule : Module
{
    protected override void Load(ContainerBuilder builder)
    {
        builder.RegisterType<BatchScanPerformer>().As<IBatchScanPerformer>();
        builder.RegisterType<MessageBoxErrorOutput>().As<ErrorOutput>();
        builder.RegisterType<EtoOverwritePrompt>().As<IOverwritePrompt>();
        builder.RegisterType<EtoOperationProgress>().As<OperationProgress>().SingleInstance();
        builder.RegisterType<EtoDialogHelper>().As<DialogHelper>();
        builder.RegisterType<EtoDevicePrompt>().As<IDevicePrompt>();
        builder.RegisterType<EtoPdfPasswordProvider>().As<IPdfPasswordProvider>();
        builder.RegisterType<NotificationManager>().AsSelf().SingleInstance();
        builder.RegisterType<Notify>().As<INotify>();
        builder.RegisterType<Notify>().As<ISaveNotify>();
        builder.RegisterType<DesktopController>().AsSelf().SingleInstance();
        builder.RegisterType<UpdateChecker>().As<IUpdateChecker>();
        builder.RegisterType<ExportController>().As<IExportController>();
        builder.RegisterType<DesktopScanController>().As<IDesktopScanController>().SingleInstance();
        builder.RegisterType<DesktopSubFormController>().As<IDesktopSubFormController>().SingleInstance();
        builder.RegisterType<DesktopFormProvider>().AsSelf().SingleInstance();
        builder.RegisterType<ImageListActions>().AsSelf().SingleInstance();
        builder.RegisterInstance(EtoPlatform.Current.DarkModeProvider);
        builder.RegisterInstance(EtoPlatform.Current.ColorScheme);

        // Big scans are the ones that need compressing the most, so allow more than the default size.
        builder.RegisterInstance(new FileProcessor(new FileProcessorOptions { MaxFileBytes = 1024L * 1024 * 1024 }))
            .As<IFileProcessor>();
        builder.RegisterType<ScanCompressor>().AsSelf();

        // Start local scan HTTP server (loopback only)
        builder.RegisterType<LocalScanServer>().AsSelf().SingleInstance();

        builder.RegisterBuildCallback(ctx =>
        {
            var scanningContext = ctx.Resolve<ScanningContext>();
            scanningContext.FileStorageManager = ctx.Resolve<FileStorageManager>();
            scanningContext.OcrEngine = ctx.Resolve<IOcrEngine>();
        });
    }
}