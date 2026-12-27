using System.Windows.Forms;

namespace Mtkm.Launcher
{
    /// <summary>
    /// The launcher's three dialogs. Kept together so that the wording and the
    /// default buttons can be reviewed in one place: the trust question in
    /// particular defaults to "No", because it is a question about changing a
    /// security setting and an accidental Enter must not answer it.
    /// </summary>
    internal static class UserDialogs
    {
        private const string Caption = LauncherConstants.ApplicationShortName + " - " + LauncherConstants.ApplicationTitle;
        private const string TrustCaption = LauncherConstants.ApplicationShortName + " - Trust the database folder";

        public static void ShowError(string message)
        {
            MessageBox.Show(message, Caption, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        public static void ShowInformation(string message)
        {
            MessageBox.Show(message, Caption, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        /// <summary>
        /// Returns true only when the user explicitly answered Yes. No and the
        /// window's close button both mean "change nothing".
        /// </summary>
        public static bool AskTrustedLocation(string message)
        {
            DialogResult answer = MessageBox.Show(
                message,
                TrustCaption,
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2);
            return answer == DialogResult.Yes;
        }
    }
}
