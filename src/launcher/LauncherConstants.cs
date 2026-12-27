namespace Mtkm.Launcher
{
    /// <summary>
    /// Strings and exit codes the launcher needs before it has asked the machine
    /// anything.
    ///
    /// DatabaseFileName is the one constant that is cross-checked at build time
    /// against config\build.config.psd1: Build-Launcher.ps1 refuses to compile
    /// when the two differ, because a drift would make the executable look for a
    /// file that the build never produces.
    ///
    /// The source files are ASCII only on purpose. csc.exe assumes the ANSI code
    /// page for files without a byte-order mark, and MessageBox text that turns
    /// into mojibake on a non-Western machine is not a defect worth having.
    /// </summary>
    internal static class LauncherConstants
    {
        public const string ApplicationTitle = "Momentum Technical Knowledge Manager";
        public const string ApplicationShortName = "MTKM";
        public const string DatabaseFileName = "MomentumTechnicalKnowledgeManager.accdb";

        public const int ExitSuccess = 0;
        public const int ExitInvalidArguments = 2;
        public const int ExitDatabaseNotFound = 3;
        public const int ExitAccessNotInstalled = 4;
        public const int ExitLaunchFailed = 5;
        public const int ExitTrustFailed = 6;
    }
}
