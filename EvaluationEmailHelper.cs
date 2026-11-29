using System;
using System.Collections.Specialized;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace ZE_Printer_Evaluation
{
    /// <summary>
    /// Creates pre-filled outgoing evaluation email drafts using the standard CTM Labeling
    /// signature, attempting Classic Outlook COM first (with the PDF attached) and falling
    /// back to a native mailto: draft with the PDF copied to the clipboard.
    /// </summary>
    internal static class EvaluationEmailHelper
    {
        public const string RecipientEmail = "matthews@ctmint.com";
        private const string SharedInboxEmail = "techsupport@ctmint.com";
        private const string CompanyEmailDomain = "@ctmint.com";
        private const string CompanyDisplayName = "CTM Labeling";
        private const int NameDisplayFormat = 3;

        [DllImport("secur32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool GetUserNameEx(int nameFormat, StringBuilder userName, ref uint userNameSize);

        /// <summary>
        /// Confirms report completion, asks whether to create an outgoing email draft, and opens it.
        /// </summary>
        public static void PromptAndOpenEvaluationEmailDraft(string jobNumber, string folderPath, string pdfPath, string techInitials)
        {
            DialogResult emailChoice = MessageBox.Show(
                $"Evaluation report and photos saved successfully.\n\n" +
                $"Location:\n{folderPath}\n\n" +
                $"Would you like to create an email to {RecipientEmail} with the report attached?",
                "Report Complete",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information,
                MessageBoxDefaultButton.Button1);

            if (emailChoice == DialogResult.Yes)
            {
                OpenEvaluationEmailDraft(jobNumber, folderPath, pdfPath, techInitials);
            }
        }

        /// <summary>
        /// Opens a pre-filled email draft addressed to <see cref="RecipientEmail"/>, attempting Classic
        /// Outlook COM first (with the PDF attached) and falling back to mailto: + clipboard PDF.
        /// </summary>
        public static void OpenEvaluationEmailDraft(string jobNumber, string folderPath, string pdfPath, string techInitials)
        {
            try
            {
                string trimmedJob = jobNumber.Trim();
                string subject = $"Evaluation {trimmedJob} complete - please review";

                if (TryOpenClassicOutlookDraft(RecipientEmail, subject, folderPath, pdfPath, techInitials))
                {
                    return;
                }

                OpenMailtoDraftWithClipboardPdf(RecipientEmail, subject, folderPath, pdfPath, techInitials);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Report was saved, but the email draft could not be opened: {ex.Message}",
                    "Email Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private static bool TryOpenClassicOutlookDraft(string to, string subject, string folderPath, string pdfPath, string techInitials)
        {
            object? outlookApp = null;
            object? mail = null;
            object? attachments = null;
            object? preferredAccount = null;
            bool displayed = false;

            try
            {
                try
                {
                    outlookApp = Marshal.GetActiveObject("Outlook.Application");
                }
                catch (COMException)
                {
                    Type? outlookType = Type.GetTypeFromProgID("Outlook.Application");
                    if (outlookType == null)
                    {
                        return false;
                    }

                    outlookApp = Activator.CreateInstance(outlookType);
                }

                if (outlookApp == null)
                {
                    return false;
                }

                mail = InvokeMethod(outlookApp, "CreateItem", 0);
                if (mail == null)
                {
                    return false;
                }

                preferredAccount = FindPreferredClassicAccount(outlookApp);
                if (preferredAccount != null)
                {
                    TrySetSendUsingAccount(mail, preferredAccount);
                }

                try
                {
                    SetProperty(mail, "SentOnBehalfOfName", string.Empty);
                }
                catch
                {
                }

                SetProperty(mail, "To", to);
                SetProperty(mail, "Subject", subject);

                if (!string.IsNullOrWhiteSpace(pdfPath) && File.Exists(pdfPath))
                {
                    attachments = GetProperty(mail, "Attachments");
                    if (attachments != null)
                    {
                        InvokeMethod(attachments, "Add", pdfPath);
                    }
                }

                string? senderName = ResolveSenderFullName(preferredAccount, techInitials);

                // Set HTMLBody before Display(false) so Classic Outlook shows only the standard signature without duplicates.
                SetProperty(mail, "HTMLBody", BuildStandardEmailHtml(folderPath, senderName));

                InvokeMethod(mail, "Display", false);
                displayed = true;

                if (preferredAccount != null)
                {
                    EnsurePreferredSendUsingAccount(mail, preferredAccount);
                }

                return true;
            }
            catch
            {
                return displayed;
            }
            finally
            {
                ReleaseComObject(preferredAccount);
                ReleaseComObject(attachments);
                ReleaseComObject(mail);
            }
        }

        private static void OpenMailtoDraftWithClipboardPdf(string to, string subject, string folderPath, string pdfPath, string techInitials)
        {
            CopyPdfToClipboard(pdfPath);

            if (!string.IsNullOrWhiteSpace(pdfPath) && File.Exists(pdfPath))
            {
                MessageBox.Show(
                    "Could not auto-attach the PDF through Classic Outlook, so the report PDF has been copied to your clipboard.\n\n" +
                    "Press Ctrl+V in the email draft to attach it.",
                    "PDF Copied to Clipboard",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }

            string? senderName = ResolveSenderFullName(null, techInitials);
            string body = BuildStandardEmailPlainText(folderPath, senderName);

            string mailtoUri =
                $"mailto:{to}?subject={Uri.EscapeDataString(subject)}&body={Uri.EscapeDataString(body)}";

            Process.Start(new ProcessStartInfo(mailtoUri)
            {
                UseShellExecute = true
            });
        }

        private static string? ResolveSenderFullName(object? classicAccount, string techInitials)
        {
            string? windowsName = TryGetWindowsDisplayName();
            if (windowsName != null &&
                !string.IsNullOrWhiteSpace(windowsName) &&
                !windowsName.Contains("@"))
            {
                return windowsName.Trim();
            }

            if (classicAccount != null)
            {
                string? accountUserName = TryGetClassicAccountUserName(classicAccount);
                if (accountUserName != null &&
                    !string.IsNullOrWhiteSpace(accountUserName) &&
                    !accountUserName.Contains("@") &&
                    !string.Equals(accountUserName.Trim(), SharedInboxEmail, StringComparison.OrdinalIgnoreCase))
                {
                    return accountUserName.Trim();
                }
            }

            string trimmedTech = techInitials.Trim();
            return string.IsNullOrWhiteSpace(trimmedTech) ? null : trimmedTech;
        }

        private static string? TryGetWindowsDisplayName()
        {
            try
            {
                uint size = 256;
                var buffer = new StringBuilder((int)size);
                if (!GetUserNameEx(NameDisplayFormat, buffer, ref size))
                {
                    if (size <= buffer.Capacity)
                    {
                        return null;
                    }

                    buffer = new StringBuilder((int)size);
                    if (!GetUserNameEx(NameDisplayFormat, buffer, ref size))
                    {
                        return null;
                    }
                }

                string result = buffer.ToString().Trim();
                return string.IsNullOrWhiteSpace(result) ? null : result;
            }
            catch
            {
                return null;
            }
        }

        private static string? TryGetClassicAccountUserName(object account)
        {
            object? currentUser = null;
            try
            {
                currentUser = GetProperty(account, "CurrentUser");
                if (currentUser == null)
                {
                    return null;
                }

                string? name = GetProperty(currentUser, "Name") as string;
                if (name == null || string.IsNullOrWhiteSpace(name))
                {
                    return null;
                }

                return name.Trim();
            }
            catch
            {
                return null;
            }
            finally
            {
                ReleaseComObject(currentUser);
            }
        }

        private static string BuildStandardEmailHtml(string folderPath, string? senderName)
        {
            string encodedPath = WebUtility.HtmlEncode(folderPath);
            string encodedCompany = WebUtility.HtmlEncode(CompanyDisplayName);
            string signatureHtml = senderName != null && !string.IsNullOrWhiteSpace(senderName)
                ? $"Thank you,<br>{WebUtility.HtmlEncode(senderName)}<br>{encodedCompany}"
                : $"Thank you,<br>{encodedCompany}";

            const string pStyle = "font-family: Calibri, Arial, sans-serif; font-size: 11pt;";
            return
                "<html><body>" +
                $"<p style=\"{pStyle}\">Matt,</p>" +
                $"<p style=\"{pStyle}\">Please review the attached repair report.</p>" +
                $"<p style=\"{pStyle}\">Folder location:<br>{encodedPath}</p>" +
                $"<p style=\"{pStyle}\">{signatureHtml}</p>" +
                "</body></html>";
        }

        private static string BuildStandardEmailPlainText(string folderPath, string? senderName)
        {
            string signatureBlock = senderName != null && !string.IsNullOrWhiteSpace(senderName)
                ? $"Thank you,\r\n{senderName}\r\n{CompanyDisplayName}"
                : $"Thank you,\r\n{CompanyDisplayName}";

            return
                "Matt,\r\n\r\n" +
                "Please review the attached repair report.\r\n\r\n" +
                $"Folder location:\r\n{folderPath}\r\n\r\n" +
                signatureBlock;
        }

        private static void CopyPdfToClipboard(string pdfPath)
        {
            if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
            {
                return;
            }

            var files = new StringCollection { pdfPath };
            for (int attempt = 0; attempt < 2; attempt++)
            {
                try
                {
                    Clipboard.SetFileDropList(files);
                    return;
                }
                catch when (attempt == 0)
                {
                    Thread.Sleep(50);
                }
                catch
                {
                    return;
                }
            }
        }

        private static object? FindPreferredClassicAccount(object outlookApp)
        {
            object? session = null;
            object? accounts = null;
            object? bestAccount = null;
            int bestRank = 0;

            try
            {
                session = GetProperty(outlookApp, "Session");
                if (session == null)
                {
                    return null;
                }

                accounts = GetProperty(session, "Accounts");
                if (accounts == null)
                {
                    return null;
                }

                int count = Convert.ToInt32(GetProperty(accounts, "Count") ?? 0);
                for (int i = 1; i <= count; i++)
                {
                    object? account = InvokeMethod(accounts, "Item", i);
                    if (account == null)
                    {
                        continue;
                    }

                    string? smtp = GetAccountEmailAddress(account);
                    int rank = GetSenderEmailRank(smtp);
                    if (rank > bestRank)
                    {
                        ReleaseComObject(bestAccount);
                        bestAccount = account;
                        bestRank = rank;
                    }
                    else
                    {
                        ReleaseComObject(account);
                    }
                }

                object? selected = bestAccount;
                bestAccount = null;
                return selected;
            }
            catch
            {
                ReleaseComObject(bestAccount);
                return null;
            }
            finally
            {
                ReleaseComObject(accounts);
                ReleaseComObject(session);
            }
        }

        private static int GetSenderEmailRank(string? email)
        {
            if (email == null || string.IsNullOrWhiteSpace(email))
            {
                return 0;
            }

            string trimmed = email.Trim();
            if (!trimmed.Contains("@") ||
                string.Equals(trimmed, SharedInboxEmail, StringComparison.OrdinalIgnoreCase))
            {
                return 0;
            }

            string expectedPersonal = $"{Environment.UserName.Trim()}{CompanyEmailDomain}";
            if (!string.IsNullOrWhiteSpace(Environment.UserName) &&
                string.Equals(trimmed, expectedPersonal, StringComparison.OrdinalIgnoreCase))
            {
                return 3;
            }

            if (trimmed.EndsWith(CompanyEmailDomain, StringComparison.OrdinalIgnoreCase))
            {
                return 2;
            }

            return 1;
        }

        private static string? GetAccountEmailAddress(object account)
        {
            string? smtp = GetProperty(account, "SmtpAddress") as string;
            if (!string.IsNullOrWhiteSpace(smtp))
            {
                return smtp;
            }

            return GetProperty(account, "DisplayName") as string;
        }

        private static void TrySetSendUsingAccount(object mail, object preferredAccount)
        {
            try
            {
                SetRefProperty(mail, "SendUsingAccount", preferredAccount);
            }
            catch
            {
            }
        }

        private static void EnsurePreferredSendUsingAccount(object mail, object preferredAccount)
        {
            object? currentAccount = null;
            try
            {
                currentAccount = GetProperty(mail, "SendUsingAccount");
                string? currentEmail = currentAccount != null ? GetAccountEmailAddress(currentAccount)?.Trim() : null;
                string? preferredEmail = GetAccountEmailAddress(preferredAccount)?.Trim();

                if (!string.Equals(currentEmail, preferredEmail, StringComparison.OrdinalIgnoreCase))
                {
                    TrySetSendUsingAccount(mail, preferredAccount);
                }
            }
            catch
            {
                TrySetSendUsingAccount(mail, preferredAccount);
            }
            finally
            {
                ReleaseComObject(currentAccount);
            }
        }

        private static object? GetProperty(object target, string name)
        {
            return target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, null);
        }

        private static void SetProperty(object target, string name, object? value)
        {
            target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new[] { value });
        }

        private static void SetRefProperty(object target, string name, object? value)
        {
            try
            {
                target.GetType().InvokeMember(name, BindingFlags.PutRefDispProperty, null, target, new[] { value });
            }
            catch (Exception ex) when (ex is MissingMethodException || ex is COMException)
            {
                SetProperty(target, name, value);
            }
        }

        private static object? InvokeMethod(object target, string name, params object?[] args)
        {
            return target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args);
        }

        private static void ReleaseComObject(object? comObj)
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                Marshal.ReleaseComObject(comObj);
            }
        }
    }
}
