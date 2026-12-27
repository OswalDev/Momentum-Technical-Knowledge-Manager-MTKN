using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Win32;

namespace Mtkm.Launcher
{
    /// <summary>
    /// The answer to "would Access run VBA for this database folder?".
    /// </summary>
    internal sealed class TrustCheckResult
    {
        public bool IsTrusted { get; set; }

        /// <summary>
        /// Registry location that makes the folder trusted, when one does.
        /// </summary>
        public string Source { get; set; }
    }

    /// <summary>
    /// Access runs the VBA stored in a database only when the database sits in
    /// a Trusted Location; anywhere else it opens with the security bar and the
    /// dashboard at zero. This class answers that question ahead of time, and
    /// can add the folder when - and only when - the user has said yes.
    ///
    /// Nothing here is silent. config\build.config.psd1 says the *build* never
    /// modifies Office security, and it does not; this is the user's own
    /// launcher, writing to the user's own HKCU, after an explicit answer to an
    /// explicit question, and the dialog says where the entry lives and how to
    /// remove it. The launcher also never touches a location the user has not
    /// just approved, and --no-trust turns the prompt off entirely.
    /// </summary>
    internal static class TrustedLocationManager
    {
        private const string LocationsSubKey = @"Software\Microsoft\Office\{0}\Access\Security\Trusted Locations";
        private const string PolicyLocationsSubKey = @"Software\Policies\Microsoft\Office\{0}\Access\Security\Trusted Locations";
        private const string EntryPrefix = "MTKM-";
        private const string ZoneIdentifierStream = ":Zone.Identifier";

        /// <summary>
        /// True when the folder, or a folder containing it, is already a
        /// trusted location. Checks the per-user list first (the one the UI
        /// writes), then the machine list an administrator may have populated,
        /// then both policy lists.
        /// </summary>
        public static TrustCheckResult Check(string folder, string officeVersion)
        {
            TrustCheckResult result = new TrustCheckResult();
            if (string.IsNullOrEmpty(folder) || string.IsNullOrEmpty(officeVersion))
            {
                return result;
            }

            string normalised = NormaliseFolder(folder);
            string userPath = string.Format(CultureInfo.InvariantCulture, LocationsSubKey, officeVersion);
            string policyPath = string.Format(CultureInfo.InvariantCulture, PolicyLocationsSubKey, officeVersion);

            string source = FindTrustingEntry(RegistryHive.CurrentUser, RegistryView.Default, userPath, normalised);
            if (source == null)
            {
                source = FindTrustingEntry(RegistryHive.LocalMachine, RegistryView.Registry64, userPath, normalised);
            }
            if (source == null)
            {
                source = FindTrustingEntry(RegistryHive.LocalMachine, RegistryView.Registry32, userPath, normalised);
            }
            if (source == null)
            {
                source = FindTrustingEntry(RegistryHive.LocalMachine, RegistryView.Registry64, policyPath, normalised);
            }
            if (source == null)
            {
                source = FindTrustingEntry(RegistryHive.CurrentUser, RegistryView.Default, policyPath, normalised);
            }

            result.Source = source;
            result.IsTrusted = (source != null);
            return result;
        }

        /// <summary>
        /// Adds the folder to the current user's trusted locations and returns
        /// the registry key it wrote. The key name carries a fingerprint of the
        /// path, so trusting a second folder does not overwrite the first, and
        /// AllowSubfolders stays 0: only the folder holding the database.
        /// </summary>
        public static string AddForCurrentUser(string folder, string officeVersion)
        {
            if (string.IsNullOrEmpty(folder))
            {
                throw new ArgumentException("No folder was given to trust.", "folder");
            }
            if (string.IsNullOrEmpty(officeVersion))
            {
                throw new InvalidOperationException("The Office version could not be determined, so the trusted-locations key cannot be written.");
            }

            string normalised = NormaliseFolder(folder);
            string locationsPath = string.Format(CultureInfo.InvariantCulture, LocationsSubKey, officeVersion);
            string entryName = EntryPrefix + Fingerprint(normalised);

            using (RegistryKey locations = Registry.CurrentUser.CreateSubKey(locationsPath))
            {
                if (locations == null)
                {
                    throw new InvalidOperationException("The key HKCU\\" + locationsPath + " could not be opened for writing.");
                }
                using (RegistryKey entry = locations.CreateSubKey(entryName))
                {
                    if (entry == null)
                    {
                        throw new InvalidOperationException("The key HKCU\\" + locationsPath + "\\" + entryName + " could not be created.");
                    }
                    // Access expects the path to end in a backslash.
                    entry.SetValue("Path", normalised + "\\", RegistryValueKind.String);
                    entry.SetValue("AllowSubfolders", 0, RegistryValueKind.DWord);
                    entry.SetValue(
                        "Description",
                        "Added by the " + LauncherConstants.ApplicationShortName + " launcher for " + LauncherConstants.ApplicationShortName,
                        RegistryValueKind.String);
                }
            }

            return "HKCU\\" + locationsPath + "\\" + entryName;
        }

        /// <summary>
        /// True when the file carries the "downloaded from the internet" mark
        /// (the Zone.Identifier alternate data stream). Office treats such a
        /// file as untrusted regardless of the folder.
        /// </summary>
        public static bool HasZoneIdentifier(string filePath)
        {
            if (string.IsNullOrEmpty(filePath))
            {
                return false;
            }
            try
            {
                using (new FileStream(filePath + ZoneIdentifierStream, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    return true;
                }
            }
            catch (IOException)
            {
                return false;
            }
            catch (UnauthorizedAccessException)
            {
                return false;
            }
            catch (ArgumentException)
            {
                return false;
            }
            catch (NotSupportedException)
            {
                return false;
            }
        }

        /// <summary>
        /// Removes the Zone.Identifier stream. Only called for a database in a
        /// folder the user has trusted, which is what makes it acceptable to do.
        /// </summary>
        public static bool TryRemoveZoneIdentifier(string filePath)
        {
            if (string.IsNullOrEmpty(filePath))
            {
                return false;
            }
            try
            {
                File.Delete(filePath + ZoneIdentifierStream);
                return true;
            }
            catch (IOException)
            {
                return false;
            }
            catch (UnauthorizedAccessException)
            {
                return false;
            }
            catch (ArgumentException)
            {
                return false;
            }
            catch (NotSupportedException)
            {
                return false;
            }
        }

        private static string FindTrustingEntry(RegistryHive hive, RegistryView view, string locationsPath, string folder)
        {
            string[] names = RegistryProbe.SubKeyNames(hive, view, locationsPath);
            foreach (string name in names)
            {
                string entryPath = locationsPath + "\\" + name;
                string trustedPath = RegistryProbe.ReadString(hive, view, entryPath, "Path");
                if (string.IsNullOrEmpty(trustedPath))
                {
                    continue;
                }

                string candidate = NormaliseFolder(trustedPath);
                bool allowSubfolders = RegistryProbe.ReadDword(hive, view, entryPath, "AllowSubfolders", 0) != 0;

                bool sameFolder = string.Equals(candidate, folder, StringComparison.OrdinalIgnoreCase);
                bool insideTrusted = allowSubfolders
                    && folder.Length > candidate.Length
                    && folder.StartsWith(candidate + "\\", StringComparison.OrdinalIgnoreCase);

                if (sameFolder || insideTrusted)
                {
                    return hive.ToString() + "\\" + entryPath;
                }
            }
            return null;
        }

        /// <summary>
        /// Full path, quotes and trailing separators removed, so that
        /// "C:\Apps\MTKM\", "C:\Apps\MTKM" and a quoted copy all compare equal.
        /// </summary>
        private static string NormaliseFolder(string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return string.Empty;
            }
            string cleaned = path.Trim().Trim('"');
            string full;
            try
            {
                full = Path.GetFullPath(cleaned);
            }
            catch (ArgumentException)
            {
                full = cleaned;
            }
            catch (NotSupportedException)
            {
                full = cleaned;
            }
            catch (PathTooLongException)
            {
                full = cleaned;
            }
            return full.TrimEnd('\\');
        }

        private static string Fingerprint(string folder)
        {
            using (System.Security.Cryptography.SHA256 sha = System.Security.Cryptography.SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.Unicode.GetBytes(folder.ToLowerInvariant()));
                StringBuilder builder = new StringBuilder(8);
                for (int index = 0; index < 4; index++)
                {
                    builder.Append(hash[index].ToString("x2", CultureInfo.InvariantCulture));
                }
                return builder.ToString();
            }
        }
    }
}
