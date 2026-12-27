using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Mtkm.Launcher
{
    /// <summary>
    /// Decides which Access database MTKM.exe opens.
    ///
    /// Resolution order, and the reason for it:
    ///
    ///   1. An explicit path. Dropping a file on the executable, or passing
    ///      --database, must win over everything else.
    ///   2. MomentumTechnicalKnowledgeManager.accdb next to MTKM.exe. This is
    ///      the release layout: dist\MTKM-v1.0.0\ holds the exe and the database
    ///      side by side, so copying the folder anywhere keeps working.
    ///   3. The newest Access database next to MTKM.exe, for a renamed file.
    ///   4. The same two search forms under a data\ subfolder.
    /// </summary>
    internal static class DatabaseLocator
    {
        private static readonly string[] SupportedExtensions = new string[]
        {
            ".accdb", ".accde", ".accdr", ".mdb"
        };

        public static string Resolve(string explicitPath, string executableDirectory, out string problem)
        {
            problem = null;

            if (!string.IsNullOrEmpty(explicitPath))
            {
                string full = SafeFullPath(explicitPath);
                if (full == null || !File.Exists(full))
                {
                    problem = "The database named on the command line does not exist:"
                            + Environment.NewLine + "  " + explicitPath;
                    return null;
                }
                return full;
            }

            StringBuilder lookedIn = new StringBuilder();
            lookedIn.AppendLine("No MTKM database was found. These locations were checked:");

            string beside = Path.Combine(executableDirectory, LauncherConstants.DatabaseFileName);
            lookedIn.AppendLine("  " + beside);
            if (File.Exists(beside))
            {
                return SafeFullPath(beside);
            }

            string besideAny = NewestDatabase(executableDirectory);
            lookedIn.AppendLine("  " + Path.Combine(executableDirectory, "*.accdb"));
            if (besideAny != null)
            {
                return besideAny;
            }

            string dataFolder = Path.Combine(executableDirectory, "data");
            string inData = Path.Combine(dataFolder, LauncherConstants.DatabaseFileName);
            lookedIn.AppendLine("  " + inData);
            if (File.Exists(inData))
            {
                return SafeFullPath(inData);
            }

            string dataAny = NewestDatabase(dataFolder);
            lookedIn.AppendLine("  " + Path.Combine(dataFolder, "*.accdb"));
            if (dataAny != null)
            {
                return dataAny;
            }

            lookedIn.AppendLine();
            lookedIn.AppendLine("Keep MTKM.exe in the same folder as " + LauncherConstants.DatabaseFileName + ",");
            lookedIn.AppendLine("or pass the database explicitly:");
            lookedIn.AppendLine("  MTKM.exe \"C:\\path\\to\\" + LauncherConstants.DatabaseFileName + "\"");

            problem = lookedIn.ToString();
            return null;
        }

        /// <summary>
        /// Returns the most recently modified supported database in a folder,
        /// or null. A missing folder is not an error: it is simply one of the
        /// places that did not have the file.
        /// </summary>
        private static string NewestDatabase(string folder)
        {
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder))
            {
                return null;
            }

            List<FileInfo> candidates = new List<FileInfo>();
            try
            {
                foreach (string file in Directory.GetFiles(folder))
                {
                    string extension = Path.GetExtension(file);
                    foreach (string supported in SupportedExtensions)
                    {
                        if (string.Equals(extension, supported, StringComparison.OrdinalIgnoreCase))
                        {
                            candidates.Add(new FileInfo(file));
                            break;
                        }
                    }
                }
            }
            catch (IOException)
            {
                return null;
            }
            catch (UnauthorizedAccessException)
            {
                return null;
            }

            if (candidates.Count == 0)
            {
                return null;
            }

            FileInfo newest = candidates[0];
            foreach (FileInfo candidate in candidates)
            {
                if (candidate.LastWriteTimeUtc > newest.LastWriteTimeUtc)
                {
                    newest = candidate;
                }
            }
            return newest.FullName;
        }

        private static string SafeFullPath(string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return null;
            }
            string cleaned = path.Trim().Trim('"');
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
