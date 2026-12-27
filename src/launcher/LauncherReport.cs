using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Mtkm.Launcher
{
    /// <summary>
    /// The launcher's own account of what it found and what it did, as
    /// key=value lines.
    ///
    /// It exists for the --check switch: a build or a support conversation can
    /// run MTKM.exe --check --report file.txt and read the answer without a
    /// screenshot. That is why the format is flat text - one fact per line,
    /// nothing to parse differently between PowerShell versions - and why every
    /// value is forced onto one line.
    /// </summary>
    internal sealed class LauncherReport
    {
        private readonly List<string> lines = new List<string>();

        public void Add(string key, string value)
        {
            string text = value == null ? string.Empty : value;
            text = text.Replace("\r", " ").Replace("\n", " ");
            lines.Add(key + "=" + text);
        }

        public string[] Lines
        {
            get { return lines.ToArray(); }
        }

        public string Render()
        {
            StringBuilder builder = new StringBuilder();
            foreach (string line in lines)
            {
                builder.AppendLine(line);
            }
            return builder.ToString();
        }

        public void WriteTo(string path)
        {
            string folder = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(folder) && !Directory.Exists(folder))
            {
                Directory.CreateDirectory(folder);
            }
            File.WriteAllText(path, Render(), new UTF8Encoding(false));
        }
    }
}
