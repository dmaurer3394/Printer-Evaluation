using iText.Forms;
using iText.Forms.Fields;
using iText.Kernel.Pdf;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;

namespace ZE_Printer_Evaluation
{
    public partial class ZE500 : UserControl
    {
        private sealed class EvaluationReportData
        {
            public string JobNumber { get; set; } = string.Empty;
            public string DateText { get; set; } = string.Empty;
            public DateTime DateValue { get; set; }
            public string SerialNumber { get; set; } = string.Empty;
            public string Distributor { get; set; } = string.Empty;
            public string Rma { get; set; } = string.Empty;
            public string Tech { get; set; } = string.Empty;
            public string StatedIssue { get; set; } = string.Empty;
            public string WorkDone { get; set; } = string.Empty;
            public string ModelSku { get; set; } = string.Empty;
            public List<string> PartNumbers { get; set; } = new List<string>();
            public List<string> Descriptions { get; set; } = new List<string>();
            public List<string> PhotoPaths { get; set; } = new List<string>();
        }

        private static (bool Success, string? ErrorMessage) GenerateEvaluationPDF(string templatePath, string outputPath, EvaluationReportData data)
        {
            if (!File.Exists(templatePath))
            {
                return (false, "Template file not found.");
            }

            try
            {
                using (PdfReader reader = new PdfReader(templatePath))
                using (PdfWriter writer = new PdfWriter(outputPath))
                using (PdfDocument pdf = new PdfDocument(reader, writer))
                {
                    PdfAcroForm form = PdfAcroForm.GetAcroForm(pdf, true);
                    var fields = form.GetAllFormFields();

                    // Extract and format list box data for the PDF
                    if (fields.ContainsKey("txtJobNumber")) fields["txtJobNumber"].SetValue(data.JobNumber);

                    if (fields.ContainsKey("txtDate")) fields["txtDate"].SetValue(data.DateText);

                    if (fields.ContainsKey("txtSerialNumber")) fields["txtSerialNumber"].SetValue(data.SerialNumber);

                    if (fields.ContainsKey("txtDistributor")) fields["txtDistributor"].SetValue(data.Distributor);

                    if (fields.ContainsKey("txtRMA")) fields["txtRMA"].SetValue(data.Rma);

                    if (fields.ContainsKey("txtTech")) fields["txtTech"].SetValue(data.Tech);

                    if (fields.ContainsKey("txtSuspectedIssue")) fields["txtSuspectedIssue"].SetValue(data.StatedIssue);

                    if (fields.ContainsKey("txtWorkDone")) fields["txtWorkDone"].SetValue(data.WorkDone);

                    if (fields.ContainsKey("txtModel")) fields["txtModel"].SetValue(data.ModelSku);

                    if (fields.ContainsKey("txtPartNumber"))
                    {
                        string partListString = string.Join("\n\n", data.PartNumbers);
                        fields["txtPartNumber"].SetValue(partListString.TrimEnd());
                    }

                    if (fields.ContainsKey("txtDescription"))
                    {
                        string descListString = string.Join("\n\n", data.Descriptions);
                        fields["txtDescription"].SetValue(descListString.TrimEnd());
                    }

                    // Lock the PDF so it cannot be edited further
                    form.FlattenFields();
                }

                return (true, null);
            }
            catch (Exception ex)
            {
                return (false, $"Failed to generate PDF: {ex.Message}");
            }
        }

        private const string QueEvaluationsRoot = @"F:\Engineering\Photos-Custom";
        private const string RmaEvaluationsRoot = @"F:\EMPLOYEE FOLDERS\Tech Support\RMA\1 RMA Pictures";
        private const int MaxPhotoDimension = 1920;
        private const long JpegCompressionQuality = 80L;

        private readonly List<string> attachedPhotoPaths = new List<string>();
        private List<PrinterPart> partsDatabase;
        private bool isSavingReport;

        public ZE500()
        {
            InitializeComponent();
            dateTimePicker1.Value = DateTime.Today;
            MouseWheelRedirector.Attach(this, lstResults, lstDescription, txtStatedIssue, txtWorkDone, lstAttachedPhotos);

            //this.FormBorderStyle = FormBorderStyle.Sizable;
            //this.MaximizeBox = true;
            //this.MinimizeBox = true;

            this.Size = new System.Drawing.Size(950, 700);

            this.MinimumSize = new System.Drawing.Size(600, 400);

            this.AutoScroll = true;

            this.AutoScrollMinSize = new System.Drawing.Size(900, 2060);

            partsDatabase = new List<PrinterPart>
            {
                // Outer Casing

                new PrinterPart { PartNumber = "P1046696-077", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-077", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-076", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-076", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-079", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-079", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-078", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-078", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Cover", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-082", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-082", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-082", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-082", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-082", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-082", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-082", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-082", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Control Panel", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-084", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-084", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-083", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-083", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-084", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-084", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-083", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-083", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Electronics Cover", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Window for Media Cover", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-081", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-081", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-081", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-081", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-081", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-081", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-081", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-081", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Hinges for Media Cover", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },

                // Print Mechanism

                new PrinterPart { PartNumber = "P1046696-099", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-016", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-099", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-016", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1004236", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1004237", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1004236", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1004237", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Printhead", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-116", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-116", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-115", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-115", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-118", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-118", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-117", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-117", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Print Mechanism", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-144", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Mounting Screw for Printhead (Qty of 5)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-144", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Mounting Screw for Printhead (Qty of 5)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-144", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Mounting Screw for Printhead (Qty of 5)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-144", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Mounting Screw for Printhead (Qty of 5)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-144", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Mounting Screw for Printhead (Qty of 5)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-144", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Mounting Screw for Printhead (Qty of 5)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-144", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Mounting Screw for Printhead (Qty of 5)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-144", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Mounting Screw for Printhead (Qty of 5)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-009", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-009", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-009", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-009", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-010", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-010", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-010", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-010", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-011", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-011", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-011", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-011", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-011", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-011", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-011", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-011", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Toggle Assemblies", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-043", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-043", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-043", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-043", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-044", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-044", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-044", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-044", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-007", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-007", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-007", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-007", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-007", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-007", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-007", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-007", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },

                // Rollers and Hardware

                new PrinterPart { PartNumber = "P1046696-072", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Platen Roller", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-072", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Platen Roller", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-072", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Platen Roller", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-072", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Platen Roller", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-073", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Platen Roller", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-073", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Platen Roller", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-073", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Platen Roller", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-073", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Platen Roller", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-059", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-059", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-059", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-059", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-060", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-060", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-060", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-060", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Pinch and Peel Rollers", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-096", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-096", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-096", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-096", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-096", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-096", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-096", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-096", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },

                // Electronics

                new PrinterPart { PartNumber = "P1046696-021", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "AC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-021", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "AC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-021", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "AC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-021", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "AC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-021", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "AC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-021", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "AC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-021", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "AC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-021", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "AC Power Supply", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-132", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "DC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-132", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "DC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-132", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "DC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-132", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "DC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-132", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "DC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-132", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "DC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-132", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "DC Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-132", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "DC Power Supply", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-017", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-017", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-017", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-017", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-017", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-017", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-017", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-017", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Main Logic Board", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-001", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Zebranet Wireless b/g PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-001", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Zebranet Wireless b/g PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-001", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Zebranet Wireless b/g PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-001", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Zebranet Wireless b/g PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-001", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Zebranet Wireless b/g PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-001", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Zebranet Wireless b/g PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-001", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Zebranet Wireless b/g PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-001", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Zebranet Wireless b/g PrintServer", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-018", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Applicator Interface 5V/24-28V", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-018", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Applicator Interface 5V/24-28V", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-018", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Applicator Interface 5V/24-28V", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-018", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Applicator Interface 5V/24-28V", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-018", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Applicator Interface 5V/24-28V", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-018", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Applicator Interface 5V/24-28V", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-018", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Applicator Interface 5V/24-28V", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-018", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Applicator Interface 5V/24-28V", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-134", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-134", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-134", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-134", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-134", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-134", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-134", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-134", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-135", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-135", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-135", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-135", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-026", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Power Entry Module and Power Switch", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-026", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Power Entry Module and Power Switch", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-026", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Power Entry Module and Power Switch", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-026", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Power Entry Module and Power Switch", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-026", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Power Entry Module and Power Switch", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-026", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Power Entry Module and Power Switch", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-026", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Power Entry Module and Power Switch", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-026", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Power Entry Module and Power Switch", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "79823", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "79823", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "79823", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "79823", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "79823", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "79823", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "79823", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "79823", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-020", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Voltage Regulator PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-020", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Voltage Regulator PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-020", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Voltage Regulator PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-020", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Voltage Regulator PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-020", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Voltage Regulator PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-020", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Voltage Regulator PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-020", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Voltage Regulator PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-020", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Voltage Regulator PCBA", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-025", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-025", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-025", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-025", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-025", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-025", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-025", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-025", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Electronics Cables", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1032276", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Replacement Antenna for b/g Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1032276", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Replacement Antenna for b/g Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1032276", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Replacement Antenna for b/g Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1032276", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Replacement Antenna for b/g Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1032276", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Replacement Antenna for b/g Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1032276", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Replacement Antenna for b/g Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1032276", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Replacement Antenna for b/g Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1032276", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Replacement Antenna for b/g Wireless PrintServer", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-086", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-086", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-086", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-086", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-086", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-086", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-086", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-086", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Slot Covers for Options", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-088", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-088", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-088", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-088", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-088", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-088", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-088", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-088", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },

                // Sensors

                new PrinterPart { PartNumber = "P1046696-028", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-028", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-027", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-027", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-030", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-030", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-029", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-029", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Sensor", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-032", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-032", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-032", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-032", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-032", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-032", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-032", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-032", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Door Open Sensor", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-034", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-034", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-034", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-034", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-034", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-034", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-034", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-034", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-033", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-033", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-033", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-033", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-033", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-033", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-033", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-033", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Printhead Open Sensor", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-031", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-031", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-031", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-031", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-031", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-031", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-031", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-031", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ribbon Sensor", CtmPartNumber = "" },

                // Media Drive System

                new PrinterPart { PartNumber = "P1046696-149", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-150", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-147", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-148", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-149", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-150", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-147", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-148", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Drive System", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-145", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Drive Belts (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-145", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Drive Belts (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-145", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Drive Belts (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-145", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Drive Belts (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-145", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Drive Belts (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-145", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Drive Belts (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-145", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Drive Belts (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-145", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Drive Belts (Standard Life Media)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Drive Belts (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Drive Belts (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Drive Belts (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Drive Belts (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Drive Belts (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Drive Belts (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Drive Belts (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Drive Belts (Extended Life Media)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-126", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-126", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-125", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-125", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-126", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-126", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-125", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-125", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Drive Motor", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-104", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Drive Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-105", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Drive Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-104", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Drive Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-105", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Drive Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-104", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Drive Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-105", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Drive Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-104", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Drive Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-105", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Drive Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-127", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Drive Pulleys (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Drive Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-127", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Drive Pulleys (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Drive Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-127", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Drive Pulleys (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Drive Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-127", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Drive Pulleys (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Drive Pulleys (Extended Life Media)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-106", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Hardware for Media Drive System (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-106", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Hardware for Media Drive System (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-106", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Hardware for Media Drive System (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-106", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Hardware for Media Drive System (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-106", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Hardware for Media Drive System (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-106", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Hardware for Media Drive System (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-106", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Hardware for Media Drive System (Standard Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-106", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Hardware for Media Drive System (Standard Life Media)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Hardware for Media Drive System (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Hardware for Media Drive System (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Hardware for Media Drive System (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Hardware for Media Drive System (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Hardware for Media Drive System (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Hardware for Media Drive System (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Hardware for Media Drive System (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Hardware for Media Drive System (Extended Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-108", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Idler Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-108", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Idler Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-108", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Idler Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-108", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Idler Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-108", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Idler Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-108", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Idler Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-108", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Idler Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-108", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Idler Pulleys (Standard Life Media)", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Idler Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Idler Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Idler Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Idler Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Idler Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Idler Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Idler Pulleys (Extended Life Media)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Idler Pulleys (Extended Life Media)", CtmPartNumber = "" },

                // Ribbon Drive System

                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ribbon Drive System (44197-102 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ribbon Drive System (44197-102 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-135", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ribbon Drive System (44197-102 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-135", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ribbon Drive System (44197-102 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ribbon Drive System (44197-102 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ribbon Drive System (44197-102 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-135", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ribbon Drive System (44197-102 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-135", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ribbon Drive System (44197-102 currently installed)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ribbon Drive System (44197-502 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ribbon Drive System (44197-502 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-136", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ribbon Drive System (44197-502 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-136", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ribbon Drive System (44197-502 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ribbon Drive System (44197-502 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-137", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ribbon Drive System (44197-502 currently installed)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-136", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ribbon Drive System (44197-502 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-136", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ribbon Drive System (44197-502 currently installed)", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-041", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-041", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-041", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-041", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-042", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-042", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-042", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-042", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Ribbon Rollers", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-045", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-045", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-045", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-045", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-045", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-045", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-045", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-045", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },

                // Media Path Components

                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Guide Posts", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-056", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-056", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-055", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-055", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-058", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-058", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-057", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-057", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Media Guides", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-112", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-112", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-111", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-111", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-114", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-114", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-113", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-113", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Latch and Deflector", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-109", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-109", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-109", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-109", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-110", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-110", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-110", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-110", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-068", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-068", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-068", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-068", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-069", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-069", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-069", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-069", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Peel Bar", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "P1046696-071", Model = "ZE500-4", Hand = "LH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-071", Model = "ZE500-4", Hand = "LH", DPI = "300", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-070", Model = "ZE500-4", Hand = "RH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-070", Model = "ZE500-4", Hand = "RH", DPI = "300", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-071", Model = "ZE500-6", Hand = "LH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-071", Model = "ZE500-6", Hand = "LH", DPI = "300", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-070", Model = "ZE500-6", Hand = "RH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "P1046696-070", Model = "ZE500-6", Hand = "RH", DPI = "300", PartType = "Roller Plates", CtmPartNumber = "" },
            };

            cmbModel.Items.Add("ZE500-4");
            cmbModel.Items.Add("ZE500-6");

            cmbHand.Items.Add("LH");
            cmbHand.Items.Add("RH");

            cmbDPI.Items.Add("203");
            cmbDPI.Items.Add("300");

            cmbDistributor.Items.Add("QUE");
            cmbDistributor.Items.Add("AMA");
            cmbDistributor.Items.Add("API");
            cmbDistributor.Items.Add("DEM");
            cmbDistributor.Items.Add("ITG");
            cmbDistributor.Items.Add("PMI");
        }

        private void ClearAllControls(Control parentControl)
        {
            foreach (Control ctrl in parentControl.Controls)
            {
                if (ctrl.HasChildren)
                {
                    ClearAllControls(ctrl);
                }

                if (ctrl is TextBox textBox)
                {
                    textBox.Clear();
                }
                else if (ctrl is ComboBox comboBox)
                {
                    comboBox.SelectedIndex = -1;
                }
                else if (ctrl is CheckBox checkBox)
                {
                    checkBox.Checked = false;
                }
                else if (ctrl is RadioButton radioButton)
                {
                    radioButton.Checked = false;
                }
                else if (ctrl is DateTimePicker dateTimePicker)
                {
                    dateTimePicker.Value = DateTime.Today;
                }
            }

            lstResults.Items.Clear();
            lstDescription.Items.Clear();
        }

        private void ClearCheckboxes(Control parentControl)
        {
            foreach (Control ctrl in parentControl.Controls)
            {
                if (ctrl.HasChildren)
                {
                    ClearCheckboxes(ctrl);
                }
                if (ctrl is CheckBox checkBox)
                {
                    checkBox.Checked = false;
                }
            }

            lstResults.Items.Clear();
            lstDescription.Items.Clear();
        }

        private bool ConfirmAction(string message, string title)
        {
            DialogResult result = MessageBox.Show(
                message,
                title,
                MessageBoxButtons.YesNo,
                MessageBoxIcon.None,
                MessageBoxDefaultButton.Button2);

            return result == DialogResult.Yes;
        }

        private void btnClearCheckboxes_Click(object sender, EventArgs e)
        {
            if (ConfirmAction("Are you sure you want to clear all selected part checkboxes?", "Confirm Clear Checkboxes"))
            {
                ClearCheckboxes(this);
            }
        }

        private void btnClearForm_Click(object sender, EventArgs e)
        {
            if (ConfirmAction("Are you sure you want to clear the entire form? All entered data will be lost.", "Confirm Clear Form"))
            {
                ClearAllControls(this);
                ClearAttachedPhotos();
            }
        }

        private void btnBack_Click(object sender, EventArgs e)
        {
            if (ConfirmAction("Return to the home page? All entered data will be lost.", "Confirm Navigation"))
            {
                MainForm? main = MainForm.FindMainForm(this);
                main?.ShowHome();
            }
        }

        private void btnSubmit_Click(object sender, EventArgs e)
        {

            List<string> missingParts = new List<string>();

            if (cmbModel.SelectedItem == null || cmbHand.SelectedItem == null || cmbDPI.SelectedItem == null)
            {
                MessageBox.Show("Printer information has not been completed.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            if (cmbDistributor.SelectedItem == null)
            {
                MessageBox.Show("Select a distributor.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            string selectedModel = cmbModel.SelectedItem.ToString();
            string selectedHand = cmbHand.SelectedItem.ToString();
            string selectedDPI = cmbDPI.SelectedItem.ToString();

            lstResults.Items.Clear();
            lstDescription.Items.Clear();

            // Outer Casing
            LookupAndAddPart(chkMediaCover, "Media Cover", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkControlPanel, "Control Panel", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkElectronicsCover, "Electronics Cover", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkCoverWindow, "Window for Media Cover", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkCoverHinges, "Hinges for Media Cover", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkCoverScrews, "Long Screws for the Electronics Cover (Qty of 4)", selectedModel, selectedHand, selectedDPI, missingParts);

            // Print Mechanism
            LookupAndAddPart(chkPrinthead, "Printhead", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintMechanism, "Print Mechanism", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPivotBar, "Pivot Bar and Toggle Assemblies", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkToggle, "Toggle Assemblies", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonPlate, "Ribbon Strip Plate & Ribbon Static Brush", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintheadCables, "Cables for Printhead (power, data, ground)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkLatchPrint, "Latch for Print Mechanism", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintheadGround, "Ground Contact for Print Mechanism", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintheadScrew, "Mounting Screw for Printhead (Qty of 5)", selectedModel, selectedHand, selectedDPI, missingParts);

            //Rollers and Hardware
            LookupAndAddPart(chkPlaten, "Platen Roller", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPinchPeel, "Pinch and Peel Rollers", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkAssortedHardware, "Assorted Hardware (screws, washers, etc…)", selectedModel, selectedHand, selectedDPI, missingParts);

            // Electronics
            LookupAndAddPart(chkACPowerSupply, "AC Power Supply", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkDCPowerSupply, "DC Power Supply", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMainLogicBoard, "Main Logic Board", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintServer, "Zebranet Wireless b/g PrintServer", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPowerSwitch, "Power Entry Module and Power Switch", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkVoltageRegulator, "Voltage Regulator PCBA", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkLatchElectronics, "Latch for Electronics Chassis", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkApplicatorPCB, "Applicator Interface 5V/24-28V", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonPCBp, "Ribbon Motor Control PCBA (PCBA P1061330-01 currently installed)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonPCB5, "Ribbon Motor Control PCBA (PCBA 57311-002 currently installed)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkZebraNetPrintServer, "Internal ZebraNet 10/100 PrintServer", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkElectronicsCables, "Electronics Cables", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkReplacementAntenna, "Replacement Antenna b/g Wireless PrintServer", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkSlotCovers, "Slot Covers for Options", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPCBMountingPlates, "Mounting Plates/Brackets for PCBAs", selectedModel, selectedHand, selectedDPI, missingParts);

            // Sensors
            LookupAndAddPart(chkMediaSensor, "Media Sensor", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaDoorOpen, "Media Door Open Sensor", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonEncoder, "Encoder Sensors for Ribbon Drive System", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintheadOpen, "Printhead Open Sensor", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonSensor, "Ribbon Sensor", selectedModel, selectedHand, selectedDPI, missingParts);

            // Media Drive System
            LookupAndAddPart(chkMediaDrive, "Media Drive System", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaBeltsS, "Media Drive Belts (Standard Life Media)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaBeltsE, "Media Drive Belts (Extended Life Media)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaMotor, "Media Drive Motor", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRollerCouplers, "Couplers for Media Rollers", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPulleysS, "Media Drive Pulleys (Standard Life Media)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPulleysE, "Media Drive Pulleys (Extended Life Media)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaHardwareS, "Hardware for Media Drive System (Standard Life Media)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaHardwareE, "Hardware for Media Drive System (Extended Life Media)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkIdlerS, "Idler Pulleys (Standard Life Media)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkIdlerE, "Idler Pulleys (Extended Life Media)", selectedModel, selectedHand, selectedDPI, missingParts);

            // Ribbon Drive System
            LookupAndAddPart(chkRibbonDriveSystem1, "Ribbon Drive System (44197-102 currently installed)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonDriveSystem5, "Ribbon Drive System (44197-502 currently installed)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonGears, "Drive Gears for Ribbon Spindles", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonSpindles, "Ribbon Spindles (Supply & Take-Up)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonRollers, "Ribbon Rollers", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonHardware, "Mounting Hardware for Ribbon Drive System", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonShield, "Shield for the Ribbon Take Up Spindle", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonCovers, "Covers for Media Drive System & Ribbon Spindle Drive", selectedModel, selectedHand, selectedDPI, missingParts);

            // Media Path Components
            LookupAndAddPart(chkMediaGuidePosts, "Media Guide Posts", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkUpperPinchRoller, "Upper Segmented Pinch Roller Assembly", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaGuides, "Media Guides", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkLatchAndDeflector, "Latch and Deflector", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPeelBracket, "Peel Bracket Assembly", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPlatenSupport, "Platen Support and Guard for Printhead", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkStandardPeelBar, "Peel Bar", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRollerPlates, "Roller Plates", selectedModel, selectedHand, selectedDPI, missingParts);

            if (missingParts.Count > 0)
            {
                string missingList = string.Join("\n- ", missingParts);

                MessageBox.Show("The following selected parts do not have a CTM part number. Please submit a request to purchasing before continuing:\n\n- " + missingList,
                        "Missing CTM Part Numbers",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.None);

                lstResults.Items.Clear();
                lstDescription.Items.Clear();

                return;
            }

            if (lstResults.Items.Count == 0)
            {
                MessageBox.Show("No parts selected.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

        }

        private void LookupAndAddPart(CheckBox chk, string partType, string model, string hand, string dpi, List<string> missingParts)
        {
            if (chk.Checked)
            {
                var part = partsDatabase.FirstOrDefault(p =>
                    p.Model == model &&
                    p.Hand == hand &&
                    p.DPI == dpi &&
                    p.PartType == partType);

                if (part == null)
                {
                    lstResults.Items.Add(partType + ": Not found");
                    return;
                }

                if (cmbDistributor.Text == "QUE")
                {
                    lstResults.Items.Add(part.PartNumber);
                    lstDescription.Items.Add(part.PartType);
                }
                else
                {
                    if (string.Equals(part.CtmPartNumber?.Trim(), "NO CTM PART NUMBER", StringComparison.OrdinalIgnoreCase))
                    {
                        missingParts.Add($"{part.PartType} (OEM: {part.PartNumber})");
                    }
                    else
                    {
                        lstResults.Items.Add(part.CtmPartNumber);
                        lstDescription.Items.Add(part.PartType);
                    }
                }
            }
        }

        private string GenerateZebraSKU(string model, string hand, string dpi)
        {
            string dpiCode;
            switch (dpi)
            {
                case "203": dpiCode = "2"; break;
                case "300": dpiCode = "3"; break;
                case "600": dpiCode = "6"; break;
                default: dpiCode = "X"; break;
            }

            string handCode;
            if (hand.StartsWith("R", StringComparison.OrdinalIgnoreCase))
            {
                handCode = "R";
            }
            else if (hand.StartsWith("L", StringComparison.OrdinalIgnoreCase))
            {
                handCode = "L";
            }
            else
            {
                handCode = "X";
            }

            string suffix = "010000Z";

            if (model == "ZE500-4")
            {
                return $"ZE5004{dpiCode}-{handCode}{suffix}";
            }
            else if (model == "ZE500-6")
            {
                return $"ZE5006{dpiCode}-{handCode}{suffix}";
            }
            else
            {
                return $"{model}{dpiCode}-{handCode}{suffix}";
            }
        }

        private async void btnCreate_Click(object sender, EventArgs e)
        {
            if (isSavingReport)
            {
                return;
            }

            if (lstResults.Items.Count == 0)
            {
                MessageBox.Show("The parts list is empty. 'Get Parts' before generating a PDF.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtJobNumber.Text))
            {
                MessageBox.Show("Enter a Job Number.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtSerialNumber.Text))
            {
                MessageBox.Show("Enter a Serial Number.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtTech.Text))
            {
                MessageBox.Show("Enter Technitian initials.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtStatedIssue.Text))
            {
                MessageBox.Show("Enter a suspected issue, even if unknown.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            if (string.IsNullOrWhiteSpace(txtWorkDone.Text))
            {
                MessageBox.Show("Complete the 'Work Done' section.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            if (string.IsNullOrWhiteSpace(cmbDistributor.Text))
            {
                MessageBox.Show("Select a Distributor.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            if (cmbDistributor.Text != "QUE")
            {
                if (string.IsNullOrWhiteSpace(txtRMA.Text))
                {
                    MessageBox.Show("Enter an RMA number", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                    return;
                }
            }

            if (attachedPhotoPaths.Count == 0)
            {
                MessageBox.Show("Attach at least 1 evaluation photo before generating a PDF.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

            //string templateFile = @"C:\myStuff\apps\ZE Printer Evaluation\photos\printerTemplate.pdf";
            string templateFile = @"F:\EMPLOYEE FOLDERS\Tech Support\1 - Employee Folders\Dalton M\printerTemplate.pdf";

            var reportData = new EvaluationReportData
            {
                JobNumber = txtJobNumber.Text,
                DateText = dateTimePicker1.Text,
                DateValue = dateTimePicker1.Value,
                SerialNumber = txtSerialNumber.Text,
                Distributor = cmbDistributor.Text,
                Rma = txtRMA.Text,
                Tech = txtTech.Text,
                StatedIssue = txtStatedIssue.Text,
                WorkDone = txtWorkDone.Text,
                ModelSku = GenerateZebraSKU(cmbModel.Text, cmbHand.Text, cmbDPI.Text),
                PartNumbers = lstResults.Items.Cast<object?>().Select(item => item?.ToString() ?? string.Empty).ToList(),
                Descriptions = lstDescription.Items.Cast<object?>().Select(item => item?.ToString() ?? string.Empty).ToList(),
                PhotoPaths = new List<string>(attachedPhotoPaths)
            };

            string baseFolder = GetEvaluationFolderPath();
            string targetFolder = baseFolder;

            isSavingReport = true;
            btnCreate.Text = "Checking folder...";
            UseWaitCursor = true;

            try
            {
                var preCheck = await Task.Run(() =>
                    EvaluationFolderHelper.CheckEvaluationFolder(
                        templateFile,
                        baseFolder,
                        reportData.SerialNumber,
                        reportData.DateValue));

                if (!preCheck.TemplateExists)
                {
                    UseWaitCursor = false;
                    MessageBox.Show("Template file not found.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                if (preCheck.HasExistingEvaluation)
                {
                    UseWaitCursor = false;

                    bool isQue = string.Equals(reportData.Distributor.Trim(), "QUE", StringComparison.OrdinalIgnoreCase);
                    string idLabel = isQue ? "Job Number" : "RMA Number";
                    string idValue = isQue ? reportData.JobNumber.Trim() : reportData.Rma.Trim();

                    if (!EvaluationFolderHelper.ConfirmAdditionalEvaluation(
                        idLabel,
                        idValue,
                        baseFolder,
                        preCheck.Summary,
                        preCheck.ProposedSubFolder))
                    {
                        TextBox targetField = isQue ? txtJobNumber : txtRMA;
                        targetField.Focus();
                        targetField.SelectAll();
                        return;
                    }

                    targetFolder = preCheck.ProposedSubFolder;
                    UseWaitCursor = true;
                }

                IProgress<string> progress = new Progress<string>(status =>
                {
                    if (!IsDisposed)
                    {
                        btnCreate.Text = status;
                    }
                });

                var saveResult = await Task.Run(() =>
                {
                    Directory.CreateDirectory(targetFolder);

                    progress.Report("Generating PDF...");
                    string safeJobNumber = EvaluationFolderHelper.SanitizeFolderSegment(reportData.JobNumber);
                    string pdfFileName = $"Evaluation Report - {safeJobNumber} - {DateTime.Now:MM-dd-yyyy}.pdf";
                    string outputFile = GetUniqueDestinationPath(targetFolder, pdfFileName);

                    var pdfResult = GenerateEvaluationPDF(templateFile, outputFile, reportData);
                    if (!pdfResult.Success)
                    {
                        return (Success: false, ErrorMessage: pdfResult.ErrorMessage, PdfPath: string.Empty);
                    }

                    SaveEvaluationPhotosToNetwork(targetFolder, reportData.PhotoPaths, progress);
                    return (Success: true, ErrorMessage: (string?)null, PdfPath: outputFile);
                });

                UseWaitCursor = false;

                if (!saveResult.Success)
                {
                    MessageBox.Show(
                        saveResult.ErrorMessage ?? "Failed to generate PDF.",
                        "System Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return;
                }

                EvaluationEmailHelper.PromptAndOpenEvaluationEmailDraft(
                    reportData.JobNumber,
                    targetFolder,
                    saveResult.PdfPath,
                    reportData.Tech);
            }
            catch (Exception ex)
            {
                UseWaitCursor = false;
                MessageBox.Show($"Failed to save evaluation report or photos: {ex.Message}", "Save Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                isSavingReport = false;
                if (!IsDisposed)
                {
                    UseWaitCursor = false;
                    btnCreate.Text = "Complete report";
                }
            }
        }

        private static readonly Guid DownloadsFolderGuid = new Guid("374DE290-123F-4565-9164-39C4925E467B");

        [DllImport("shell32.dll")]
        private static extern int SHGetKnownFolderPath(ref Guid rfid, uint dwFlags, IntPtr hToken, out IntPtr ppszPath);

        private static string GetDownloadsFolderPath()
        {
            IntPtr pathPtr = IntPtr.Zero;
            try
            {
                Guid folderId = DownloadsFolderGuid;
                int hr = SHGetKnownFolderPath(ref folderId, 0, IntPtr.Zero, out pathPtr);
                if (hr == 0 && pathPtr != IntPtr.Zero)
                {
                    string? knownPath = Marshal.PtrToStringUni(pathPtr);
                    if (!string.IsNullOrWhiteSpace(knownPath) && Directory.Exists(knownPath))
                    {
                        return knownPath;
                    }
                }
            }
            catch
            {
            }
            finally
            {
                if (pathPtr != IntPtr.Zero)
                {
                    Marshal.FreeCoTaskMem(pathPtr);
                }
            }

            string profileDownloads = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                "Downloads");
            if (Directory.Exists(profileDownloads))
            {
                return profileDownloads;
            }

            return Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
        }

        private void btnAttachPhotos_Click(object? sender, EventArgs e)
        {
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                openFileDialog.InitialDirectory = GetDownloadsFolderPath();
                openFileDialog.Filter = "Image Files (*.png;*.jpg;*.jpeg;*.bmp)|*.png;*.jpg;*.jpeg;*.bmp";
                openFileDialog.Multiselect = true;
                openFileDialog.Title = "Select Evaluation Photos";

                if (openFileDialog.ShowDialog() != DialogResult.OK)
                {
                    return;
                }

                foreach (string filePath in openFileDialog.FileNames)
                {
                    if (!attachedPhotoPaths.Contains(filePath, StringComparer.OrdinalIgnoreCase))
                    {
                        attachedPhotoPaths.Add(filePath);
                        lstAttachedPhotos.Items.Add(Path.GetFileName(filePath));
                    }
                }

                if (lstAttachedPhotos.Items.Count > 0 && lstAttachedPhotos.SelectedIndex < 0)
                {
                    lstAttachedPhotos.SelectedIndex = 0;
                }
            }
        }

        private void lstAttachedPhotos_SelectedIndexChanged(object? sender, EventArgs e)
        {
            UpdatePhotoPreview();
        }

        private void btnRemovePhoto_Click(object? sender, EventArgs e)
        {
            int index = lstAttachedPhotos.SelectedIndex;
            if (index < 0 || index >= attachedPhotoPaths.Count)
            {
                return;
            }

            attachedPhotoPaths.RemoveAt(index);
            lstAttachedPhotos.Items.RemoveAt(index);

            if (lstAttachedPhotos.Items.Count > 0)
            {
                lstAttachedPhotos.SelectedIndex = Math.Min(index, lstAttachedPhotos.Items.Count - 1);
            }
            else
            {
                UpdatePhotoPreview();
            }
        }

        private void btnClearPhotos_Click(object? sender, EventArgs e)
        {
            ClearAttachedPhotos();
        }

        private void ClearAttachedPhotos()
        {
            attachedPhotoPaths.Clear();
            lstAttachedPhotos.Items.Clear();
            UpdatePhotoPreview();
        }

        private void UpdatePhotoPreview()
        {
            pictureBoxPhotoPreview.Image?.Dispose();
            pictureBoxPhotoPreview.Image = null;

            int index = lstAttachedPhotos.SelectedIndex;
            if (index < 0 || index >= attachedPhotoPaths.Count)
            {
                return;
            }

            string photoPath = attachedPhotoPaths[index];
            if (!File.Exists(photoPath))
            {
                return;
            }

            byte[] bytes = File.ReadAllBytes(photoPath);
            using (MemoryStream ms = new MemoryStream(bytes))
            using (Image temp = Image.FromStream(ms))
            {
                pictureBoxPhotoPreview.Image = new Bitmap(temp);
            }
        }

        private string GetEvaluationFolderPath()
        {
            string year = dateTimePicker1.Value.Year.ToString();
            string distributor = cmbDistributor.Text.Trim();

            if (string.Equals(distributor, "QUE", StringComparison.OrdinalIgnoreCase))
            {
                string safeJobNumber = EvaluationFolderHelper.SanitizeFolderSegment(txtJobNumber.Text);
                return Path.Combine(QueEvaluationsRoot, year, "Quest", safeJobNumber);
            }

            string safeRma = EvaluationFolderHelper.SanitizeFolderSegment(txtRMA.Text);
            return Path.Combine(RmaEvaluationsRoot, $"{year} RMA Photos", safeRma);
        }

        private static void SaveEvaluationPhotosToNetwork(string evaluationFolder, List<string> photoPaths, IProgress<string>? progress)
        {
            string photosFolder = Path.Combine(evaluationFolder, EvaluationFolderHelper.EvaluationPhotosFolderName);
            Directory.CreateDirectory(photosFolder);

            var reservedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var workItems = new List<(string SourcePath, string DestPath)>(photoPaths.Count);

            foreach (string sourcePath in photoPaths)
            {
                if (!File.Exists(sourcePath))
                {
                    continue;
                }

                string targetFileName = Path.GetFileNameWithoutExtension(sourcePath) + ".jpg";
                string destPath = GetUniqueDestinationPath(photosFolder, targetFileName, reservedPaths);
                workItems.Add((sourcePath, destPath));
            }

            if (workItems.Count == 0)
            {
                return;
            }

            int total = workItems.Count;
            int completed = 0;
            progress?.Report($"Photos 0/{total}...");

            ImageCodecInfo? jpegCodec = GetJpegCodec();
            var parallelOptions = new ParallelOptions
            {
                MaxDegreeOfParallelism = Math.Min(4, Environment.ProcessorCount)
            };

            Parallel.ForEach(workItems, parallelOptions, item =>
            {
                SaveCompressedPhoto(item.SourcePath, item.DestPath, jpegCodec);
                int done = Interlocked.Increment(ref completed);
                progress?.Report($"Photos {done}/{total}...");
            });
        }

        private static void SaveCompressedPhoto(string sourcePath, string destinationPath, ImageCodecInfo? jpegCodec)
        {
            byte[] sourceBytes = File.ReadAllBytes(sourcePath);
            using (MemoryStream ms = new MemoryStream(sourceBytes))
            using (Image original = Image.FromStream(ms, useEmbeddedColorManagement: false, validateImageData: false))
            {
                int targetWidth = original.Width;
                int targetHeight = original.Height;
                int longestSide = Math.Max(original.Width, original.Height);

                if (longestSide > MaxPhotoDimension)
                {
                    double scale = (double)MaxPhotoDimension / longestSide;
                    targetWidth = Math.Max(1, (int)Math.Round(original.Width * scale));
                    targetHeight = Math.Max(1, (int)Math.Round(original.Height * scale));
                }

                using (Bitmap resized = new Bitmap(targetWidth, targetHeight))
                {
                    using (Graphics graphics = Graphics.FromImage(resized))
                    {
                        graphics.CompositingQuality = CompositingQuality.HighQuality;
                        graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        graphics.SmoothingMode = SmoothingMode.HighQuality;
                        graphics.DrawImage(original, 0, 0, targetWidth, targetHeight);
                    }

                    using (MemoryStream outputMs = new MemoryStream())
                    {
                        if (jpegCodec != null)
                        {
                            using (EncoderParameters encoderParams = new EncoderParameters(1))
                            {
                                encoderParams.Param[0] = new EncoderParameter(Encoder.Quality, JpegCompressionQuality);
                                resized.Save(outputMs, jpegCodec, encoderParams);
                            }
                        }
                        else
                        {
                            resized.Save(outputMs, ImageFormat.Jpeg);
                        }

                        File.WriteAllBytes(destinationPath, outputMs.ToArray());
                    }
                }
            }
        }

        private static ImageCodecInfo? GetJpegCodec()
        {
            return ImageCodecInfo.GetImageEncoders()
                .FirstOrDefault(codec => codec.FormatID == ImageFormat.Jpeg.Guid);
        }

        private static string GetUniqueDestinationPath(string folder, string fileName, HashSet<string>? reservedPaths = null)
        {
            string candidate = Path.Combine(folder, fileName);
            if (!File.Exists(candidate) && (reservedPaths == null || reservedPaths.Add(candidate)))
            {
                return candidate;
            }

            string baseName = Path.GetFileNameWithoutExtension(fileName);
            string extension = Path.GetExtension(fileName);
            int counter = 1;

            while (true)
            {
                string numbered = Path.Combine(folder, $"{baseName} ({counter}){extension}");
                if (!File.Exists(numbered) && (reservedPaths == null || reservedPaths.Add(numbered)))
                {
                    return numbered;
                }

                counter++;
            }
        }

        private void chkPrintMechanism_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void chkLatchAndDeflector_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void chkRollerPlates_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void chkMediaGuides_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void chkPeelBracket_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void chkUpperPinchRoller_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void chkMediaGuidePosts_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void chkPlatenSupport_CheckedChanged(object sender, EventArgs e)
        {

        }
    }
}