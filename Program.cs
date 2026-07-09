using BasfPdfProcessor.Models;
using BasfPdfProcessor.Models.BasfPdfProcessor.Models;
using BasfPdfProcessor.Services;
using Common.Configuration;
using Common.Logger;
using Common.Notifications;
using Microsoft.Exchange.WebServices.Data;
using System.Diagnostics;
using System.Reflection;

// =============================================================================
// BASF DO Processor — .NET 8
// Reads emails, downloads PDF attachments, processes via Python tool.
//
// Common libraries used:
//   Common.Logger         → ILogger, Logger, SystemDiagnostics
//   Common.Configuration  → AppConfigLoader, AppConfigValidator
//   Common.Notifications  → NotifierFactory (Telegram + Slack)
// =============================================================================
namespace BasfPdfProcessor
{
    class Program
    {
        // ── Static fields ─────────────────────────────────────────────────────────────
        private static Logger? _logger = null;

        // Class-level fields
        private static AzureAdSettings _azureAd;
        private static EmailSettings _email;
        private static FileSettings _fileSettings;
        private static PythonSettings _pythonSettings;
        private static string _ediconnectionString;
        private static LogConfiguration _logConfig;
        private static NotificationSettings _notifySettings;
        private static AppSettings _appSettings; 

        private static NotifierFactory? _notifier = null;
        private static AppRunLogService? _runLog = null;

        private static string? _pdfDownloadPath;
        private static string? _processedPath;

        private static int _exitDelaySeconds = 0;
        private static int _debugPauseSeconds = 0;

        private static int _processedCount = 0;
        private static int _failedCount = 0;

        static async System.Threading.Tasks.Task Main(string[] args)
        {

            // ── Watchdog — force exit after 15 mins ───────────────────────────────────────
            _ = System.Threading.Tasks.Task.Run(async () =>
        {
            await System.Threading.Tasks.Task.Delay(TimeSpan.FromMinutes(15));
            _logger!.DisplayError("[WATCHDOG] Timeout reached (15 min) — forcing exit.");
            Environment.Exit(1);
        });

            Console.Title = "BASF DO Processor";

            // TEST Mode
            //string outputFile1 = Path.Combine(AppContext.BaseDirectory, "output.csv");
            //string _processedPath1 = Path.Combine(@"D:\\PTC-EDI\\BasfPdf\\Processed\\");
            //string savedPath = await System.Threading.Tasks.Task.Run(() =>
            //      CsvExportService.ExportToCsv(_processedPath1, outputFile1));

            // ── 1. Load configuration ─────────────────────────────────────────────────────
            try
            {
                LoadConfiguration();
                await _runLog.RecordStartAsync();
            }
            catch (ConfigurationException cfgEx)
            {

                _logger!.DisplayError($"[CONFIG ERROR] {cfgEx.Message}");

                Environment.Exit(2);
            }
            catch (Exception ex)
            {
                _logger!.DisplayError($"[STARTUP ERROR] {ex.Message}");
                Environment.Exit(2);
            }

            if (_debugPauseSeconds > 0)
            {
                _logger.DisplayWarning(
                    $"[DEBUG] Pausing {_debugPauseSeconds}s for inspection — ");
                await System.Threading.Tasks.Task.Delay(TimeSpan.FromSeconds(_debugPauseSeconds));
                _logger.DisplayInfo("[DEBUG] Resuming...");
            }


            // ── 2. Main processing ────────────────────────────────────────────────────────
            try
            {
               // _logger!.WriteInfo("[START]");

               
                if (!Directory.Exists(_fileSettings!.PdfDownloadPath))
                {
                    Directory.CreateDirectory(_fileSettings.PdfDownloadPath);
                    _logger.DisplayInfo($"Created download directory: {_fileSettings.PdfDownloadPath}");
                }

                // Archive and cleanup — once-per-day guards prevent repeat runs
                _logger.ArchiveYesterdayLogs();
                _logger.CleanupOldLogs();

                CleanBasfProcessorOldFolders();

                // ── 3. Process email attachments ──────────────────────────────────────────
                await ProcessEmailAttachmentsAsync();

                // ── 4. Summary ────────────────────────────────────────────────────────────
                if (_processedCount == 0 && _failedCount == 0)
                {
                    string msg = "No BASF PDF attachments found";
                    _logger.DisplayInfo(msg);
                    _logger.WriteInfo(msg);
                  //  await _notifier!.SendIfAllowedAsync(msg);
                }
                else
                {
                    string summary = $"Completed — {_processedCount} PDF(s) processed, {_failedCount} failed";

                    if (_failedCount == 0)
                    {
                        _logger.DisplaySuccess(summary);
                        _logger.WriteSuccess(summary);
                      
                        await _notifier.SendAsync(summary, isAlert: false);
                    }
                    else
                    {
                        _logger.DisplayWarning(summary);
                        _logger.WriteWarning(summary);


                       // await _notifier!.SendIfAllowedAsync(summary, isAlert: false);
                        await _notifier.SendAsync(summary, isAlert: false);
                    }
                }

                await _runLog.RecordEndAsync($"Completed", "Process Completed");


                //_logger.WriteInfo("[END]");
                _logger.DisplayInfo($"Exiting in {_exitDelaySeconds} seconds...");
                await System.Threading.Tasks.Task.Delay(TimeSpan.FromSeconds(_exitDelaySeconds));
                Environment.Exit(0);


            }
            catch (Exception ex)
            {
                string errMsg = $"Fatal error: {ex.Message}";

                if (_logger != null)
                {
                    _logger.DisplayError(errMsg);
                    _logger.WriteException(ex, "Main");
                }
                else
                {
                    _logger.WriteError($"[FATAL] {errMsg}");
                }

                if (_notifier != null)
                    await _notifier.SendAsync($"BASF DO Processor fatal error: {ex.Message}", isAlert: true);

                

                await _runLog.RecordFailedAsync(ex.Message);
                _logger.DisplayError($"Fatal application error: {ex.Message}");
                await System.Threading.Tasks.Task.Delay(TimeSpan.FromSeconds(3));
                Environment.Exit(1);




            }

            // ── 5. Exit ───────────────────────────────────────────────────────────────────
            _logger!.DisplayInfo("Waiting 10 seconds before exit...");
            await System.Threading.Tasks.Task.Delay(TimeSpan.FromSeconds(10));
            Environment.Exit(0);

             void LoadConfiguration()
            {
                var loader = new AppConfigLoader("appsettings.json");

                _azureAd = loader.Load<AzureAdSettings>("AzureAd");
                _email = loader.Load<EmailSettings>("Email");
                _fileSettings = loader.Load<FileSettings>("FileSettings");
                _pythonSettings = loader.Load<PythonSettings>("PythonSettings");
                _ediconnectionString = loader.GetConnectionString("EDILOG");
                _logConfig = loader.Load<LogConfiguration>("Logger");
                _notifySettings = loader.Load<NotificationSettings>("Notifications");
                _appSettings = loader.Load<AppSettings>("AppSettings"); 


                EmailService.Initialise(_email);

                _exitDelaySeconds = _appSettings.ExitDelaySeconds;
                _debugPauseSeconds = _appSettings.DebugPauseSeconds;

                _logConfig.EnableEmoji = false;
                _logger = new Logger(_logConfig);
                _notifier = NotifierFactory.Build(_notifySettings, _logger);

                _pdfDownloadPath = _fileSettings.PdfDownloadPath;
                _processedPath = _fileSettings.ProcessedPath;

                // Validate all required fields — shows ALL errors at once
                AppConfigValidator<AzureAdSettings>.For(_azureAd)
                    .RequireNonEmpty(s => s.appId, "AzureAd.appId")
                    .RequireNonEmpty(s => s.tenantId, "AzureAd.tenantId")
                    .Validate();

                AppConfigValidator<EmailSettings>.For(_email)
                    .RequireNonEmpty(s => s.emailServiceUserName, "Email.emailServiceUserName")
                    .RequireNonEmpty(s => s.emailServicePassword, "Email.emailServicePassword")
                    .RequireNonEmpty(s => s.Recipients, "Email.Recipients")
                    .RequireNonEmpty(s => s.SmtpServer, "Email.SmtpServer")
                    .Validate();

                AppConfigValidator<FileSettings>.For(_fileSettings)
                    .RequireNonEmpty(s => s.PdfDownloadPath, "FileSettings.PdfDownloadPath")
                    .RequireNonEmpty(s => s.ProcessedPath, "FileSettings.ProcessedPath")
                    .Validate();

                AppConfigValidator<PythonSettings>.For(_pythonSettings)
                    .RequireNonEmpty(s => s.ExePath, "PythonSettings.ExePath")
                    .RequireNonEmpty(s => s.WorkingDirectory, "PythonSettings.WorkingDirectory")
                    .Validate();


                string appName = Assembly.GetExecutingAssembly().GetName().Name;

                _runLog = new AppRunLogService(_ediconnectionString, appName, _logger);


                // Startup diagnostics — replaces all the old DisplayLoadedConfiguration()
                // and scattered DisplayWarning() calls
                SystemDiagnostics.For(_logger)
                    .ShowBanner("BASF DO Processor", "1.0", "PTC Logistics")
                    .ShowRuntime()
                    .ShowSection("SQL Connection String")
                    .ShowField("EDILOG", AppConfigLoader.MaskConnectionString(_ediconnectionString))
                    .ShowSection("Email Settings")
                    .ShowField("Sender", _email.emailSender)
                    .ShowField("Recipients", _email.Recipients)
                    .ShowField("Subject", _email.subjectFilter)
                    .ShowFlag("Delete Email", _email.EmailDelete.Enabled)
                    .ShowField("Delete Mode", _email.EmailDelete.Mode)
                    .ShowSection("File Settings")
                    .ShowField("PDF Download", _fileSettings.PdfDownloadPath)
                    .ShowField("Processed", _fileSettings.ProcessedPath)
                    .ShowSection("Python Settings")
                    .ShowField("Exe Path", _pythonSettings.ExePath)
                    .ShowField("Working Dir", _pythonSettings.WorkingDirectory)
                     .ShowSection("Notifications")
                    //.ShowField("Channels", _notifier.GetChannelSummary())
                    //.ShowField("Send Window", $"{notifySettings.HourStart:D2}:00 – {notifySettings.HourEnd:D2}:00")
                    //.ShowFlag("Weekends", notifySettings.SendOnWeekends)
                    .ShowSection("Logger Settings")
                    .ShowField("Log Directory", _logger.LogDirectory)
                    .ShowField("Log File", Path.GetFileName(_logger.CurrentLogFilePath))
                    .ShowFlag("Archive Zip", _logConfig.ArchiveToZip)
                    .ShowField("Retention", $"{_logConfig.RetentionDays} days")
                    .ShowReady("BASF DO Processor ready");
            }

            // =============================================================================
            // ProcessEmailAttachmentsAsync — replace with your existing implementation
            // _fileSettings, _email, _pythonSettings, _azureAd are all accessible here
            // =============================================================================
            static async System.Threading.Tasks.Task ProcessEmailAttachmentsAsync()
            {
                try
                {
                    _logger.DisplayInfo("Checking for emails with BASF PDF attachments...");

                    var processor = new EmailAttachmentProcessor(_azureAd, _email, logger: _logger);


                    var emailStubs = await processor.DiscoverEmailsAsync();

                    if (emailStubs.Count == 0)
                    {
                        _logger.WriteLog("No matching emails found.");
                        return;
                    }

                    _logger.DisplayInfo($"Found {emailStubs.Count} email(s) to process");

                    int emailIndex = 0;

                    foreach (var emailStub in emailStubs)
                    {
                        emailIndex++;
                        _logger.DisplayInfo("====================================");
                        _logger.DisplayInfo($"Processing email {emailIndex} of {emailStubs.Count}");
                        _logger.DisplayInfo($"  From    : {emailStub.FromEmail}");
                        _logger.DisplayInfo($"  Subject : {emailStub.Subject}");
                        _logger.DisplayInfo("====================================");


                        string subject = emailStub.Subject; 

                        var parts = subject.Split('_');

                        if (parts.Length >= 2)
                        {
                            string releaseType = parts[1]; 
                            _logger.DisplayInfo($"ReleaseType: {releaseType}");
                        }
                        else
                        {
                            _logger.DisplayError("Subject format not valid for extracting release type.");
                        }


                        // Download PDFs
                        _logger.DisplayInfo("Downloading PDF attachments for this email...");
                        var email = await processor.DownloadAttachmentsNowAsync(emailStub, _pdfDownloadPath);

                        if (email.Attachments.Count == 0)
                        {
                            _logger.WriteWarning($"  No PDFs downloaded for email '{email.Subject}' — skipping.");
                            continue;
                        }

                        _logger.DisplayInfo($"  PDFs    : {email.Attachments.Count}");

                        int pdfIndex = 0;

                        // Run Python 
                        foreach (var att in email.Attachments)
                        {
                            pdfIndex++;
                            _logger.DisplayInfo($"PDF {pdfIndex} of {email.Attachments.Count}: {att.FileName}");

                            if (!File.Exists(att.FilePath))
                            {
                                _logger.WriteWarning($"  File not found on disk, skipping: {att.FilePath}");
                                _failedCount++;
                                continue;
                            }

                            bool success = await RunPythonProcessorAsync(att.FilePath);

                            if (success)
                            {
                                _logger.WriteSuccess($"  PDF {pdfIndex} processed successfully: {att.FileName}");
                                _processedCount++;
                            }
                            else
                            {
                                _logger.WriteWarning($"  PDF {pdfIndex} failed: {att.FileName}");
                                _failedCount++;
                            }
                        }

                        // Export Excel → send email → archive
                        _logger.DisplaySuccess($"All PDFs processed for email {emailIndex} — running post-processing...");

                        var runner = new PythonRunner(_pythonSettings, _fileSettings, _logger);

                        await runner.RunPostProcessingAsync(email.Subject);

                        _logger.DisplaySuccess($"Email {emailIndex} fully completed - " +
                                            $"{email.Attachments.Count} PDF(s) processed, post-processing done.");

                        try
                        {
                            if (_email.EmailDelete.Enabled)
                            {
                                if (_email.EmailDelete.Mode == "HardDelete")
                                {
                                    // Permanently delete the item
                                    emailStub.ExchangeItem.Delete(DeleteMode.HardDelete);
                                }
                                else
                                {
                                    // Soft delete (move to Deleted Items)
                                    emailStub.ExchangeItem.Delete(DeleteMode.MoveToDeletedItems);
                                }
                            }
                            _logger.DisplaySuccess($"Email {emailIndex} moved to Deleted Items.");
                        }
                        catch (Exception ex)
                        {
                            _logger.WriteWarning($"Failed to move email {emailIndex} to Deleted Items: {ex.Message}");
                        }
                    }
                }
                catch (Exception ex)
                {
                    _logger.WriteError($"Email processing error: {ex.Message}");
                    _failedCount++;
                }
            }
            static async Task<bool> RunPythonProcessorAsync(string pdfFilePath)
            {
                try
                {
                    _logger.WriteLog($"  Launching Python for: {Path.GetFileName(pdfFilePath)}");

                    
                    var runner = new PythonRunner(_pythonSettings, _fileSettings, _logger);
                    int exitCode = await runner.RunAsync(pdfFilePath);

                    if (exitCode == 0)
                    {
                        _logger.WriteSuccess("  Python completed successfully (exit code 0)");
                        return true;
                    }
                    else
                    {
                        _logger.WriteWarning($"  Python exited with code {exitCode}");
                        return false;
                    }
                }
                catch (Exception ex)
                {
                    _logger.WriteError($"  Python runner error: {ex.Message}");
                    return false;
                }
            }


        }

        public static void CleanBasfProcessorOldFolders()
        {

            string[] targetDirs = { _pdfDownloadPath, _processedPath };

            foreach (var dir in targetDirs)
            {
                if (!Directory.Exists(dir))
                {
                    _logger.DisplayWarning($"[WARNING] Directory not found: {dir}");
                    continue;
                }

                var subDirs = Directory.GetDirectories(dir)
                    .Select(d => new DirectoryInfo(d))
                    .Where(di => DateTime.TryParseExact(
                        di.Name, "yyyyMMdd", null,
                        System.Globalization.DateTimeStyles.None, out _))
                    .OrderByDescending(di => di.Name) // newest first
                    .ToList();

                // Keep the 2 most recent folders, delete the rest
                var toDelete = subDirs.Skip(2);

                foreach (var di in toDelete)
                {
                    try
                    {
                        di.Delete(true);
                        _logger.DisplaySuccess($"[SUCCESS] Deleted old folder: {di.FullName}");
                    }
                    catch (Exception ex)
                    {
                        _logger.DisplayError($"[ERROR] Failed to delete {di.FullName}: {ex.Message}");
                    }
                }
            }
        }
    }
   
}