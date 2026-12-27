using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Windows.Forms;

namespace Mtkm.Launcher
{
    /// <summary>
    /// MTKM.exe - the executable front door of Momentum Technical Knowledge
    /// Manager.
    ///
    /// The application itself is a Microsoft Access database: forms, VBA and
    /// data all live inside the .accdb. Windows cannot run an .accdb by itself
    /// the way it runs an .exe, so this launcher does what the project's
    /// Open-Database.ps1 script does - find MSACCESS.EXE, find the database,
    /// hand one to the other - with no PowerShell, no script execution policy
    /// and no terminal involved.
    ///
    /// It adds two things the script cannot do for a user who just
    /// double-clicks: it explains what is missing in a dialog instead of a
    /// console error, and it offers, once, to make the database folder a
    /// trusted location so that the VBA actually runs instead of the dashboard
    /// opening at zero.
    ///
    /// Exit codes are in LauncherConstants; 0 is success, and when Access ran,
    /// its own exit code is passed through.
    /// </summary>
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] arguments)
        {
            LauncherOptions options = LauncherOptions.Parse(arguments);
            if (options.ShowHelp)
            {
                return ShowHelp();
            }

            string executablePath = Application.ExecutablePath;
            string executableDirectory = Path.GetDirectoryName(executablePath);
            LauncherReport report = NewReport(options, executablePath, executableDirectory);

            if (options.ParseError != null)
            {
                report.Add("result", "invalid-arguments");
                return Fail(options, report, LauncherConstants.ExitInvalidArguments,
                    "The launcher was started with a command line it cannot use.",
                    options.ParseError + Environment.NewLine + Environment.NewLine + LauncherOptions.UsageText);
            }

            // --- the database ------------------------------------------------
            string databaseProblem;
            string databasePath = DatabaseLocator.Resolve(options.DatabasePath, executableDirectory, out databaseProblem);
            if (databasePath == null)
            {
                report.Add("database", "not found");
                report.Add("databaseFound", "false");
                report.Add("result", "database-not-found");
                return Fail(options, report, LauncherConstants.ExitDatabaseNotFound,
                    "The MTKM database was not found, so there is nothing to open.", databaseProblem);
            }

            FileInfo databaseFile = new FileInfo(databasePath);
            string databaseFolder = databaseFile.DirectoryName;
            report.Add("database", databasePath);
            report.Add("databaseFound", "true");
            report.Add("databaseBytes", databaseFile.Length.ToString(CultureInfo.InvariantCulture));
            report.Add("databaseFolder", databaseFolder);

            // --- Microsoft Access --------------------------------------------
            AccessInstallation access = AccessLocator.Locate();
            if (access.ExecutablePath == null)
            {
                report.Add("accessExecutable", "not found");
                report.Add("accessFound", "false");
                report.Add("result", "access-not-found");
                return Fail(options, report, LauncherConstants.ExitAccessNotInstalled,
                    "Microsoft Access is not installed on this machine.", AccessLocator.MissingInstallationMessage);
            }

            report.Add("accessExecutable", access.ExecutablePath);
            report.Add("accessFound", "true");
            report.Add("accessDetectedBy", access.DetectedBy ?? "unknown");
            report.Add("accessMode", access.IsRuntimeOnly ? "Runtime" : "FullAccess");
            report.Add("officeVersion", access.OfficeVersion ?? "unknown");

            // --- would Access run the VBA? ------------------------------------
            TrustCheckResult trust = null;
            if (!string.IsNullOrEmpty(access.OfficeVersion))
            {
                trust = TrustedLocationManager.Check(databaseFolder, access.OfficeVersion);
                report.Add("trusted", trust.IsTrusted ? "true" : "false");
                report.Add("trustedBy", trust.Source ?? string.Empty);
            }
            else
            {
                report.Add("trusted", "unknown");
            }

            // --- unattended trust: --trust adds the folder and stops ----------
            // The scripted form of answering Yes to the question below, for
            // deployments that cannot click a dialog. It changes exactly the
            // same registry value the prompt does and nothing else.
            if (options.AddTrust)
            {
                if (trust == null)
                {
                    report.Add("trustedAction", "failed");
                    report.Add("trustedError", "The Office version could not be determined, so the trusted-locations key cannot be written.");
                    report.Add("result", "trust-failed");
                    return Fail(options, report, LauncherConstants.ExitTrustFailed,
                        "The folder could not be added to the Access Trusted Locations.",
                        "The Office version could not be determined.");
                }

                if (trust.IsTrusted)
                {
                    report.Add("trustedAction", "already-trusted");
                    report.Add("result", "ok");
                    Emit(options, report);
                    return LauncherConstants.ExitSuccess;
                }

                try
                {
                    string key = TrustedLocationManager.AddForCurrentUser(databaseFolder, access.OfficeVersion);
                    report.Add("trusted", "true");
                    report.Add("trustedBy", key);
                    report.Add("trustedAction", "added");
                    report.Add("result", "ok");
                    Emit(options, report);
                    return LauncherConstants.ExitSuccess;
                }
                catch (Exception exception)
                {
                    report.Add("trustedAction", "failed");
                    report.Add("trustedError", exception.Message);
                    report.Add("result", "trust-failed");
                    return Fail(options, report, LauncherConstants.ExitTrustFailed,
                        "The folder could not be added to the Access Trusted Locations.",
                        exception.Message);
                }
            }

            // --- what would be run --------------------------------------------
            bool useRuntime = access.IsRuntimeOnly || options.ForceRuntime;
            string accessArguments = BuildArguments(databasePath, useRuntime);
            report.Add("runtimeSwitch", useRuntime ? "true" : "false");
            report.Add("commandLine", Quote(access.ExecutablePath) + " " + accessArguments);

            if (options.CheckOnly)
            {
                report.Add("result", "ok");
                Emit(options, report);
                return LauncherConstants.ExitSuccess;
            }

            // --- offer to trust the folder, once ------------------------------
            bool folderTrusted = trust != null && trust.IsTrusted;
            if (!options.SkipTrustCheck && trust != null && !trust.IsTrusted)
            {
                folderTrusted = OfferTrustedLocation(report, databaseFolder, access.OfficeVersion);
            }

            // A database that arrived by mail or download carries the
            // "from the internet" mark, which Office honours even inside a
            // trusted folder. Clearing it only makes sense once the folder is
            // trusted, which is the condition above.
            bool marked = TrustedLocationManager.HasZoneIdentifier(databasePath);
            if (marked && folderTrusted)
            {
                bool removed = TrustedLocationManager.TryRemoveZoneIdentifier(databasePath);
                report.Add("zoneIdentifier", removed ? "removed" : "present");
            }
            else
            {
                report.Add("zoneIdentifier", marked ? "present" : "absent");
            }

            // --- run the application ------------------------------------------
            int exitCode = StartAccess(access, accessArguments, executableDirectory, options, report);
            report.Add("accessExitCode", exitCode.ToString(CultureInfo.InvariantCulture));
            WriteReport(options, report);
            return exitCode;
        }

        private static int StartAccess(
            AccessInstallation access,
            string accessArguments,
            string workingDirectory,
            LauncherOptions options,
            LauncherReport report)
        {
            ProcessStartInfo startInfo = new ProcessStartInfo();
            startInfo.FileName = access.ExecutablePath;
            startInfo.Arguments = accessArguments;
            startInfo.UseShellExecute = false;
            startInfo.WorkingDirectory = workingDirectory;

            Process process = null;
            try
            {
                process = Process.Start(startInfo);
            }
            catch (Win32Exception exception)
            {
                report.Add("result", "launch-failed");
                return Fail(options, report, LauncherConstants.ExitLaunchFailed,
                    "Microsoft Access could not be started.",
                    exception.Message + Environment.NewLine + Environment.NewLine
                    + "Command: " + Quote(access.ExecutablePath) + " " + accessArguments);
            }
            catch (InvalidOperationException exception)
            {
                report.Add("result", "launch-failed");
                return Fail(options, report, LauncherConstants.ExitLaunchFailed,
                    "Microsoft Access could not be started.",
                    exception.Message);
            }

            if (process == null)
            {
                report.Add("result", "launch-failed");
                return Fail(options, report, LauncherConstants.ExitLaunchFailed,
                    "Microsoft Access could not be started.",
                    "Process.Start returned no process for " + Quote(access.ExecutablePath) + ".");
            }

            using (process)
            {
                report.Add("result", "launched");
                WriteReport(options, report);

                // The launcher stays for as long as the application does. It is
                // a window-less process, so nothing is visible for it, and it
                // hands Access's own exit code back to whoever started MTKM.exe.
                process.WaitForExit();
                return process.ExitCode;
            }
        }

        private static bool OfferTrustedLocation(LauncherReport report, string databaseFolder, string officeVersion)
        {
            string message =
                "MTKM runs the code stored inside its database (VBA). Windows blocks that code while the database is in a folder that is "
                + "not a Trusted Location for Microsoft Access, and the application then opens with empty values."
                + Environment.NewLine + Environment.NewLine
                + "Add this folder to the Trusted Locations of the current Windows user?"
                + Environment.NewLine + Environment.NewLine
                + "    " + databaseFolder
                + Environment.NewLine + Environment.NewLine
                + "Yes  -  add the folder now. The entry is stored in your own user profile (HKCU) and can be removed at any time in "
                + "Access: File > Options > Trust Center > Trust Center Settings > Trusted Locations"
                + Environment.NewLine
                + "No   -  change nothing; click \"Enable Content\" in Access instead";

            if (!UserDialogs.AskTrustedLocation(message))
            {
                report.Add("trustedAction", "declined");
                return false;
            }

            try
            {
                string key = TrustedLocationManager.AddForCurrentUser(databaseFolder, officeVersion);
                report.Add("trustedAction", "added");
                report.Add("trustedBy", key);
                return true;
            }
            catch (Exception exception)
            {
                report.Add("trustedAction", "failed");
                report.Add("trustedError", exception.Message);
                UserDialogs.ShowError(
                    "The folder could not be added to the Access Trusted Locations:"
                    + Environment.NewLine + Environment.NewLine
                    + exception.Message
                    + Environment.NewLine + Environment.NewLine
                    + "MTKM will still start. If Access shows a security bar, click \"Enable Content\".");
                return false;
            }
        }

        private static string BuildArguments(string databasePath, bool useRuntime)
        {
            if (useRuntime)
            {
                return "/runtime " + Quote(databasePath);
            }
            return Quote(databasePath);
        }

        private static string Quote(string value)
        {
            return "\"" + value + "\"";
        }

        private static LauncherReport NewReport(LauncherOptions options, string executablePath, string executableDirectory)
        {
            LauncherReport report = new LauncherReport();
            report.Add("application", LauncherConstants.ApplicationTitle);
            report.Add("launcherVersion", Application.ProductVersion);
            report.Add("launcherPath", executablePath);
            report.Add("launcherFolder", executableDirectory);
            report.Add("mode", options.CheckOnly ? "check" : "launch");
            return report;
        }

        /// <summary>
        /// Records the outcome and, outside --check mode, tells the user what
        /// happened. --check gets no dialog: whoever asked for a machine-readable
        /// verdict does not want a window blocking the answer.
        /// </summary>
        private static int Fail(LauncherOptions options, LauncherReport report, int exitCode, string headline, string detail)
        {
            Emit(options, report);
            if (!IsUnattended(options))
            {
                UserDialogs.ShowError(headline + Environment.NewLine + Environment.NewLine + detail);
            }
            return exitCode;
        }

        private static void Emit(LauncherOptions options, LauncherReport report)
        {
            if (IsUnattended(options))
            {
                Console.WriteLine(report.Render());
            }
            WriteReport(options, report);
        }

        /// <summary>
        /// --check and --trust are verbs a script calls: they report through
        /// the report file and stdout, and never open a dialog that would block
        /// the caller.
        /// </summary>
        private static bool IsUnattended(LauncherOptions options)
        {
            return options.CheckOnly || options.AddTrust;
        }

        private static void WriteReport(LauncherOptions options, LauncherReport report)
        {
            if (string.IsNullOrEmpty(options.ReportPath))
            {
                return;
            }
            try
            {
                report.WriteTo(options.ReportPath);
            }
            catch (IOException exception)
            {
                Console.Error.WriteLine(LauncherConstants.ApplicationShortName + ": the report could not be written: " + exception.Message);
            }
            catch (UnauthorizedAccessException exception)
            {
                Console.Error.WriteLine(LauncherConstants.ApplicationShortName + ": the report could not be written: " + exception.Message);
            }
            catch (ArgumentException exception)
            {
                Console.Error.WriteLine(LauncherConstants.ApplicationShortName + ": the report could not be written: " + exception.Message);
            }
        }

        private static int ShowHelp()
        {
            Console.WriteLine(LauncherOptions.UsageText);
            if (!Console.IsOutputRedirected)
            {
                // Started from Explorer there is no console to have printed to.
                UserDialogs.ShowInformation(LauncherOptions.UsageText);
            }
            return LauncherConstants.ExitSuccess;
        }
    }
}
