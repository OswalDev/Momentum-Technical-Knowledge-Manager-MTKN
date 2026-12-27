using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using Microsoft.Win32;

namespace Mtkm.Launcher
{
    /// <summary>
    /// What the launcher needs to know about the installed Access.
    /// </summary>
    internal sealed class AccessInstallation
    {
        public string ExecutablePath { get; set; }
        public bool IsRuntimeOnly { get; set; }
        public string OfficeVersion { get; set; }
        public string DetectedBy { get; set; }
    }

    /// <summary>
    /// Finds MSACCESS.EXE the way the project's own scripts do: registry first,
    /// well-known folders second.
    ///
    /// scripts\lib\Mtkm.Common.ps1 (Find-MtkmAccessExecutable) performs the same
    /// search from PowerShell for the build. The launcher cannot call PowerShell
    /// - it has to be self-contained - so the logic is repeated here rather than
    /// shared, and the registry path it reads is the same one that script does.
    /// </summary>
    internal static class AccessLocator
    {
        public const string MissingInstallationMessage =
            "MTKM is a Microsoft Access application: it runs on desktop Access or on the free Access Runtime."
            + "\r\n\r\n"
            + "Install Microsoft Access 2016 or later (or the Microsoft Access Runtime) and start MTKM again."
            + "\r\n\r\n"
            + "Nothing else is required: the application, its data and its code are all inside the .accdb file.";

        public static AccessInstallation Locate()
        {
            AccessInstallation installation = new AccessInstallation();

            string path = FindInAppPaths();
            if (path != null)
            {
                installation.DetectedBy = "registry App Paths";
            }
            if (path == null)
            {
                path = FindInInstallRoot();
                if (path != null)
                {
                    installation.DetectedBy = "registry Office InstallRoot";
                }
            }
            if (path == null)
            {
                path = FindInClickToRun();
                if (path != null)
                {
                    installation.DetectedBy = "registry Click-to-run configuration";
                }
            }
            if (path == null)
            {
                path = FindInDefaultFolders();
                if (path != null)
                {
                    installation.DetectedBy = "default installation folder";
                }
            }

            installation.ExecutablePath = path;
            if (path != null)
            {
                installation.OfficeVersion = ResolveOfficeVersion(path);
                installation.IsRuntimeOnly = DetectRuntimeOnly();
            }
            return installation;
        }

        /// <summary>
        /// Reduces "16.0.20625.20254" to "16.0". Returns null when the text does
        /// not begin with two numeric components.
        /// </summary>
        public static string MajorMinor(string version)
        {
            if (string.IsNullOrEmpty(version))
            {
                return null;
            }
            string[] parts = version.Trim().Split('.');
            if (parts.Length < 2)
            {
                return null;
            }
            int major;
            int minor;
            if (!int.TryParse(parts[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out major))
            {
                return null;
            }
            if (!int.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out minor))
            {
                return null;
            }
            return major.ToString(CultureInfo.InvariantCulture) + "." + minor.ToString(CultureInfo.InvariantCulture);
        }

        private static string FindInAppPaths()
        {
            RegistryHive[] hiveValues = new RegistryHive[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser };
            RegistryView[] views = new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 };

            for (int index = 0; index < hiveValues.Length; index++)
            {
                foreach (RegistryView view in views)
                {
                    string registered = RegistryProbe.ReadString(
                        hiveValues[index], view,
                        @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msaccess.exe",
                        null);
                    if (IsExecutable(registered))
                    {
                        return CleanPath(registered);
                    }
                }
            }
            return null;
        }

        private static string FindInInstallRoot()
        {
            RegistryHive[] hives = new RegistryHive[] { RegistryHive.LocalMachine };
            RegistryView[] views = new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 };

            foreach (RegistryHive hive in hives)
            {
                foreach (RegistryView view in views)
                {
                    string[] versions = RegistryProbe.SubKeyNames(hive, view, @"SOFTWARE\Microsoft\Office");
                    foreach (string version in versions)
                    {
                        if (MajorMinor(version) == null)
                        {
                            continue;
                        }
                        string installRoot = RegistryProbe.ReadString(
                            hive, view,
                            @"SOFTWARE\Microsoft\Office\" + version + @"\Access\InstallRoot",
                            "Path");
                        if (string.IsNullOrEmpty(installRoot))
                        {
                            continue;
                        }
                        string candidate = Path.Combine(installRoot.Trim().Trim('"'), "MSACCESS.EXE");
                        if (IsExecutable(candidate))
                        {
                            return CleanPath(candidate);
                        }
                    }
                }
            }
            return null;
        }

        private static string FindInClickToRun()
        {
            RegistryView[] views = new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 };
            string[] layouts = new string[] { @"root\Office16\MSACCESS.EXE", @"Office16\MSACCESS.EXE" };

            foreach (RegistryView view in views)
            {
                string installationPath = RegistryProbe.ReadString(
                    RegistryHive.LocalMachine, view,
                    @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                    "InstallationPath");
                if (string.IsNullOrEmpty(installationPath))
                {
                    continue;
                }
                foreach (string layout in layouts)
                {
                    string candidate = Path.Combine(installationPath.Trim().Trim('"'), layout);
                    if (IsExecutable(candidate))
                    {
                        return CleanPath(candidate);
                    }
                }
            }
            return null;
        }

        private static string FindInDefaultFolders()
        {
            foreach (string candidate in DefaultCandidatePaths())
            {
                if (IsExecutable(candidate))
                {
                    return CleanPath(candidate);
                }
            }
            return null;
        }

        private static IEnumerable<string> DefaultCandidatePaths()
        {
            List<string> roots = new List<string>();
            string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            string programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            if (!string.IsNullOrEmpty(programFiles))
            {
                roots.Add(programFiles);
            }
            if (!string.IsNullOrEmpty(programFilesX86))
            {
                roots.Add(programFilesX86);
            }

            string[] layouts = new string[]
            {
                @"Microsoft Office\root\Office16\MSACCESS.EXE",
                @"Microsoft Office\root\Office15\MSACCESS.EXE",
                @"Microsoft Office\Office16\MSACCESS.EXE",
                @"Microsoft Office\Office15\MSACCESS.EXE",
                @"Microsoft Office\Office14\MSACCESS.EXE"
            };

            foreach (string root in roots)
            {
                foreach (string layout in layouts)
                {
                    yield return Path.Combine(root, layout);
                }
            }
        }

        /// <summary>
        /// True when the installed product is the Runtime rather than desktop
        /// Access. Desktop Access registers the Access.Application COM ProgID;
        /// the Runtime does not - the same distinction that separates the
        /// FullAccess and DataOnly build profiles in scripts\Test-Environment.ps1.
        ///
        /// When nothing can be read the answer is "not the Runtime": launching a
        /// full installation with /runtime merely hides the design surface,
        /// whereas the opposite guess would leave a Runtime user with a switch
        /// the Runtime ignores.
        /// </summary>
        private static bool DetectRuntimeOnly()
        {
            using (RegistryKey progId = RegistryProbe.OpenKey(RegistryHive.ClassesRoot, RegistryView.Default, "Access.Application"))
            {
                if (progId != null)
                {
                    return false;
                }
            }

            string productIds = RegistryProbe.ReadString(
                RegistryHive.LocalMachine, RegistryView.Registry64,
                @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                "ProductReleaseIds");
            if (!string.IsNullOrEmpty(productIds))
            {
                bool runtimeListed = productIds.IndexOf("AccessRuntimeRetail", StringComparison.OrdinalIgnoreCase) >= 0;
                bool desktopListed = productIds.IndexOf("AccessRetail", StringComparison.OrdinalIgnoreCase) >= 0;
                if (runtimeListed && !desktopListed)
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// The Office version that owns the trusted-locations registry key, as
        /// "16.0". Click-to-run reports it directly; the fallbacks are the
        /// per-user Office keys, the InstallRoot key name and finally the file
        /// version of MSACCESS.EXE itself.
        /// </summary>
        private static string ResolveOfficeVersion(string executablePath)
        {
            string reported = RegistryProbe.ReadString(
                RegistryHive.LocalMachine, RegistryView.Registry64,
                @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                "VersionToReport");
            string version = MajorMinor(reported);
            if (version != null)
            {
                return version;
            }

            version = HighestExistingOfficeVersion();
            if (version != null)
            {
                return version;
            }

            try
            {
                FileVersionInfo info = FileVersionInfo.GetVersionInfo(executablePath);
                version = MajorMinor(info.FileVersion);
                if (version != null)
                {
                    return version;
                }
            }
            catch (FileNotFoundException)
            {
            }
            catch (IOException)
            {
            }

            return null;
        }

        private static string HighestExistingOfficeVersion()
        {
            List<string> names = new List<string>();
            AddRange(names, RegistryProbe.SubKeyNames(RegistryHive.LocalMachine, RegistryView.Registry64, @"SOFTWARE\Microsoft\Office"));
            AddRange(names, RegistryProbe.SubKeyNames(RegistryHive.LocalMachine, RegistryView.Registry32, @"SOFTWARE\Microsoft\Office"));
            AddRange(names, RegistryProbe.SubKeyNames(RegistryHive.CurrentUser, RegistryView.Default, @"Software\Microsoft\Office"));

            string best = null;
            int bestMajor = -1;
            int bestMinor = -1;
            foreach (string name in names)
            {
                string normalised = MajorMinor(name);
                if (normalised == null)
                {
                    continue;
                }
                string[] parts = normalised.Split('.');
                int major = int.Parse(parts[0], CultureInfo.InvariantCulture);
                int minor = int.Parse(parts[1], CultureInfo.InvariantCulture);
                if (major > bestMajor || (major == bestMajor && minor > bestMinor))
                {
                    bestMajor = major;
                    bestMinor = minor;
                    best = normalised;
                }
            }
            return best;
        }

        private static void AddRange(List<string> target, string[] names)
        {
            foreach (string name in names)
            {
                target.Add(name);
            }
        }

        private static bool IsExecutable(string candidate)
        {
            if (string.IsNullOrEmpty(candidate))
            {
                return false;
            }
            string cleaned = CleanPath(candidate);
            return cleaned != null && File.Exists(cleaned);
        }

        private static string CleanPath(string candidate)
        {
            if (string.IsNullOrEmpty(candidate))
            {
                return null;
            }
            string cleaned = candidate.Trim().Trim('"');
            try
            {
                return Path.GetFullPath(cleaned);
            }
            catch (ArgumentException)
            {
                return null;
            }
            catch (NotSupportedException)
            {
                return null;
            }
            catch (PathTooLongException)
            {
                return null;
            }
        }
    }
}
