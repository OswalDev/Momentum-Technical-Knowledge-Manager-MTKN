using System;

namespace Mtkm.Launcher
{
    /// <summary>
    /// The launcher's command line.
    ///
    /// Parsing is total: every input, including nonsense, produces either a
    /// usable option set or a ParseError string, so Main never has to validate
    /// arguments itself. A switch begins with '-' or '/'; anything else is the
    /// database path, which is also what Explorer hands over when a file is
    /// dropped onto MTKM.exe.
    /// </summary>
    internal sealed class LauncherOptions
    {
        public static readonly string UsageText = string.Join(Environment.NewLine, new string[]
        {
            "MTKM - Momentum Technical Knowledge Manager (launcher)",
            "",
            "Usage:",
            "  MTKM.exe [database path] [options]",
            "",
            "Options:",
            "  -d, --database <path>   Open this database instead of the one next to MTKM.exe",
            "      --runtime           Start Access with the /runtime switch (hides the design surface)",
            "      --trust             Add the database folder to the current user's Access",
            "                          Trusted Locations without asking, then exit",
            "      --no-trust          Do not check or change Access Trusted Locations",
            "      --check             Report what would run, then exit without starting Access",
            "      --report <file>     Write the report to this file as well",
            "  -h, --help              Show this help",
            "",
            "Exit codes:",
            "  0  success (or the access exit code, when Access was started)",
            "  2  invalid command line",
            "  3  database not found",
            "  4  Microsoft Access not installed",
            "  5  Microsoft Access could not be started",
            "  6  the trusted location could not be added"
        });

        private LauncherOptions()
        {
        }

        public string DatabasePath { get; private set; }
        public bool ForceRuntime { get; private set; }
        public bool SkipTrustCheck { get; private set; }
        public bool AddTrust { get; private set; }
        public bool CheckOnly { get; private set; }
        public string ReportPath { get; private set; }
        public bool ShowHelp { get; private set; }
        public string ParseError { get; private set; }

        public static LauncherOptions Parse(string[] arguments)
        {
            LauncherOptions options = new LauncherOptions();
            if (arguments == null)
            {
                return options;
            }

            for (int index = 0; index < arguments.Length; index++)
            {
                string argument = arguments[index];
                if (string.IsNullOrWhiteSpace(argument))
                {
                    continue;
                }

                bool isSwitch = (argument.Length > 1) && (argument[0] == '-' || argument[0] == '/');
                if (!isSwitch)
                {
                    if (options.DatabasePath == null)
                    {
                        options.DatabasePath = argument;
                        continue;
                    }
                    options.ParseError = "More than one database path was given; the second one was: " + argument;
                    return options;
                }

                string name = argument.TrimStart('-', '/').ToLowerInvariant();
                switch (name)
                {
                    case "h":
                    case "?":
                    case "help":
                        options.ShowHelp = true;
                        break;

                    case "runtime":
                        options.ForceRuntime = true;
                        break;

                    case "no-trust":
                        options.SkipTrustCheck = true;
                        break;

                    case "trust":
                        options.AddTrust = true;
                        break;

                    case "check":
                        options.CheckOnly = true;
                        break;

                    case "d":
                    case "database":
                        string database;
                        if (!options.TryTakeValue(arguments, ref index, out database))
                        {
                            options.ParseError = "--database needs the path of an .accdb file.";
                            return options;
                        }
                        options.DatabasePath = database;
                        break;

                    case "report":
                        string report;
                        if (!options.TryTakeValue(arguments, ref index, out report))
                        {
                            options.ParseError = "--report needs a file path.";
                            return options;
                        }
                        options.ReportPath = report;
                        break;

                    default:
                        options.ParseError = "Unknown option: " + argument;
                        return options;
                }
            }

            return options;
        }

        private bool TryTakeValue(string[] arguments, ref int index, out string value)
        {
            value = null;
            if (index + 1 >= arguments.Length)
            {
                return false;
            }
            index++;
            value = arguments[index];
            return !string.IsNullOrWhiteSpace(value);
        }
    }
}
