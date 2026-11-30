using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace ZE_Printer_Evaluation
{
    /// <summary>
    /// Represents the outcome of inspecting a target job/RMA folder prior to saving an evaluation report.
    /// </summary>
    internal sealed class EvaluationFolderPreCheckResult
    {
        public EvaluationFolderPreCheckResult(
            bool templateExists,
            bool hasExistingEvaluation,
            string proposedSubFolder,
            string summary)
        {
            TemplateExists = templateExists;
            HasExistingEvaluation = hasExistingEvaluation;
            ProposedSubFolder = proposedSubFolder;
            Summary = summary;
        }

        public bool TemplateExists { get; }
        public bool HasExistingEvaluation { get; }
        public string ProposedSubFolder { get; }
        public string Summary { get; }
    }

    /// <summary>
    /// Inspects job/RMA evaluation folders for existing evaluation artifacts, builds unique
    /// additional-evaluation subfolder paths, and prompts the user when conflicts exist.
    /// </summary>
    internal static class EvaluationFolderHelper
    {
        public const string EvaluationPhotosFolderName = "Evaluation photos";
        private const string AdditionalEvaluationFolderPrefix = "Evaluation - ";

        /// <summary>
        /// Verifies the PDF template exists and checks whether the target job/RMA folder already
        /// contains an evaluation (Evaluation photos, any top-level PDF, or Evaluation - * subfolders).
        /// </summary>
        public static EvaluationFolderPreCheckResult CheckEvaluationFolder(
            string templateFile,
            string baseFolder,
            string serialNumber,
            DateTime evaluationDate)
        {
            if (!File.Exists(templateFile))
            {
                return new EvaluationFolderPreCheckResult(false, false, string.Empty, string.Empty);
            }

            if (!Directory.Exists(baseFolder) || !HasExistingEvaluation(baseFolder))
            {
                return new EvaluationFolderPreCheckResult(true, false, string.Empty, string.Empty);
            }

            string safeSerial = SanitizeFolderSegment(serialNumber);
            string proposedSubFolder = GetUniqueDirectoryPath(
                baseFolder,
                $"{AdditionalEvaluationFolderPrefix}{safeSerial} - {evaluationDate:MM-dd-yyyy}");
            string summary = GetExistingFolderSummary(baseFolder);

            return new EvaluationFolderPreCheckResult(true, true, proposedSubFolder, summary);
        }

        /// <summary>
        /// Returns true if the given job/RMA folder already contains an Evaluation photos folder,
        /// any top-level .pdf file, or any Evaluation - * subfolder.
        /// </summary>
        public static bool HasExistingEvaluation(string folderPath)
        {
            if (!Directory.Exists(folderPath))
            {
                return false;
            }

            try
            {
                if (Directory.Exists(Path.Combine(folderPath, EvaluationPhotosFolderName)))
                {
                    return true;
                }

                // Enumerate "*" and check extension explicitly to avoid .NET Framework Win32 3-char wildcard matching (.pdfx/.pdf_bak).
                foreach (string file in Directory.EnumerateFiles(folderPath, "*", SearchOption.TopDirectoryOnly))
                {
                    if (string.Equals(Path.GetExtension(file), ".pdf", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }

                if (Directory.EnumerateDirectories(folderPath, AdditionalEvaluationFolderPrefix + "*", SearchOption.TopDirectoryOnly).Any())
                {
                    return true;
                }

                return false;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                // Fail conservatively so existing files are never silently overwritten if inspection fails.
                return true;
            }
        }

        /// <summary>
        /// Prompts the user to confirm saving into a new subfolder when an evaluation already exists.
        /// </summary>
        public static bool ConfirmAdditionalEvaluation(
            string idLabel,
            string idValue,
            string baseFolder,
            string summary,
            string proposedSubFolder)
        {
            string prompt =
                $"An evaluation for {idLabel} \"{idValue}\" already exists on the network drive:\n\n" +
                $"{baseFolder}\n\n" +
                $"Existing contents: {summary}\n\n" +
                $"If you mistyped the {idLabel}, click No to go back and correct it.\n\n" +
                $"Click Yes to save this as an additional evaluation in a new subfolder " +
                $"(existing files will NOT be overwritten):\n{Path.GetFileName(proposedSubFolder)}";

            DialogResult result = MessageBox.Show(
                prompt,
                "Existing Evaluation Found",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning,
                MessageBoxDefaultButton.Button2);

            return result == DialogResult.Yes;
        }

        /// <summary>
        /// Builds a human-readable summary of existing evaluation PDFs and photos (excluding receiving photos).
        /// </summary>
        public static string GetExistingFolderSummary(string folderPath)
        {
            try
            {
                var baseDir = new DirectoryInfo(folderPath);
                int pdfCount = 0;
                int photoCount = 0;
                DateTime latestWrite = baseDir.LastWriteTime;

                void ScanDirectory(DirectoryInfo dir)
                {
                    foreach (FileInfo file in dir.EnumerateFiles("*", SearchOption.TopDirectoryOnly))
                    {
                        string ext = file.Extension;
                        if (string.Equals(ext, ".pdf", StringComparison.OrdinalIgnoreCase))
                        {
                            pdfCount++;
                        }
                        else if (string.Equals(ext, ".jpg", StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(ext, ".jpeg", StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(ext, ".png", StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(ext, ".bmp", StringComparison.OrdinalIgnoreCase))
                        {
                            photoCount++;
                        }

                        if (file.LastWriteTime > latestWrite)
                        {
                            latestWrite = file.LastWriteTime;
                        }
                    }
                }

                ScanDirectory(baseDir);

                var basePhotosDir = new DirectoryInfo(Path.Combine(folderPath, EvaluationPhotosFolderName));
                if (basePhotosDir.Exists)
                {
                    ScanDirectory(basePhotosDir);
                }

                foreach (DirectoryInfo evalDir in baseDir.EnumerateDirectories(AdditionalEvaluationFolderPrefix + "*", SearchOption.TopDirectoryOnly))
                {
                    ScanDirectory(evalDir);

                    var evalPhotosDir = new DirectoryInfo(Path.Combine(evalDir.FullName, EvaluationPhotosFolderName));
                    if (evalPhotosDir.Exists)
                    {
                        ScanDirectory(evalPhotosDir);
                    }
                }

                return $"{pdfCount} PDF report(s), {photoCount} photo(s) (last modified: {latestWrite:MM/dd/yyyy h:mm tt})";
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                return "Unable to inspect existing files";
            }
        }

        /// <summary>
        /// Returns a non-conflicting subfolder path under <paramref name="parentFolder"/>.
        /// </summary>
        public static string GetUniqueDirectoryPath(string parentFolder, string folderName)
        {
            string candidate = Path.Combine(parentFolder, folderName);
            if (!Directory.Exists(candidate) && !File.Exists(candidate))
            {
                return candidate;
            }

            int counter = 1;
            while (true)
            {
                string numbered = Path.Combine(parentFolder, $"{folderName} ({counter})");
                if (!Directory.Exists(numbered) && !File.Exists(numbered))
                {
                    return numbered;
                }

                counter++;
            }
        }

        /// <summary>
        /// Trims and replaces characters invalid in file or directory names with underscores.
        /// </summary>
        public static string SanitizeFolderSegment(string value)
        {
            string trimmed = value.Trim();
            char[] invalidChars = Path.GetInvalidFileNameChars();
            foreach (char invalid in invalidChars)
            {
                trimmed = trimmed.Replace(invalid, '_');
            }

            return trimmed;
        }
    }
}
