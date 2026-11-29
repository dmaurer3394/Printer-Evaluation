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
    public partial class S84_S86ex : UserControl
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

        public S84_S86ex()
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

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Cover", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Control Panel", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Electronics Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Electronics Cover", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Window for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Window for Media Cover", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Hinges for Media Cover", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Hinges for Media Cover", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Covers for the Control Panel", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Covers for the Control Panel", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Printhead", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Print Mechanism", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Toggle Assemblies", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Toggle Assemblies", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Latch for Print Mechanism", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "" },

                // Rollers and Hardware

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "" },

                // Electronics

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Power Supply", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Power Supply", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Main Logic Board", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Main Logic Board", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Latch for Electronics Chassis", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Applicator Interface PCBA", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Parallel Port Card", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Parallel Port Card", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "RFID Module, USA and Canada", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Electronics Cables", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Electronics Cables", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Slot Covers for Options", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Slot Covers for Options", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "" },

                // Sensors

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Sensor", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Door Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Door Open Sensor", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Printhead Open Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Printhead Open Sensor", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Sensor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Sensor", CtmPartNumber = "" },

                // Media Drive System

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Drive System", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Drive Belts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Drive Belts", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Drive Motor", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Drive Motor", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Couplers for Media Rollers", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Drive Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Drive Pulleys", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Hardware for Media Drive System", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Idler Pulleys", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Idler Pulleys", CtmPartNumber = "" },

                // Ribbon Drive System

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Drive System", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Ribbon Rollers", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Ribbon Rollers", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "" },

                // Media Path Components

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Guide Posts", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Guide Posts", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Media Guides", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Media Guides", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Latch and Deflector", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Latch and Deflector", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Peel Bracket Assembly", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Standard Length Peel Bar", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Extended Length Peel Bar", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Roller Plates", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Roller Plates", CtmPartNumber = "" },

                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "203", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "305", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "LH", DPI = "609", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "203", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "305", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S84-ex", Hand = "RH", DPI = "609", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "203", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "305", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "LH", DPI = "609", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "203", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "305", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
                new PrinterPart { PartNumber = "", Model = "S86-ex", Hand = "RH", DPI = "609", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "" },
            };

            cmbModel.Items.Add("S84-ex");
            cmbModel.Items.Add("S86-ex");

            cmbHand.Items.Add("LH");
            cmbHand.Items.Add("RH");

            cmbDPI.Items.Add("203");
            cmbDPI.Items.Add("305");
            cmbDPI.Items.Add("609");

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
            LookupAndAddPart(chkControlPanelCovers, "Covers for the Control Panel", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkCoverScrews, "Long Screws for the Electronics Cover (Qty of 4)", selectedModel, selectedHand, selectedDPI, missingParts);

            // Print Mechanism
            LookupAndAddPart(chkPrinthead, "Printhead", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintMechanism, "Print Mechanism", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPivotBar, "Pivot Bar and Toggle Assemblies", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkToggle, "Toggle Assemblies", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonPlate, "Ribbon Strip Plate & Ribbon Static Brush", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintheadCables, "Cables for Printhead (power, data, ground)", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkLatchPrint, "Latch for Print Mechanism", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRuler, "Ruler for Toggle Position, Qty of 3", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintheadPCB, "PCBA for the Printhead Interface Adapter", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintheadGround, "Ground Contact for Print Mechanism", selectedModel, selectedHand, selectedDPI, missingParts);

            //Rollers and Hardware
            LookupAndAddPart(chkRollers, "Platen, Pinch and Peel Rollers", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkAssortedHardware, "Assorted Hardware (screws, washers, etc…)", selectedModel, selectedHand, selectedDPI, missingParts);

            // Electronics
            LookupAndAddPart(chkPowerSupply, "Power Supply", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMainLogicBoard, "Main Logic Board", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPrintServer, "Wireless 802.11ac PrintServer, USA and Canada", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkLatchElectronics, "Latch for Electronics Chassis", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkApplicatorPCB, "Applicator Interface PCBA", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRibbonPCB, "Ribbon Motor Control PCBA", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkParallelCard, "Parallel Port Card", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkZebraNetPrintServer, "Internal ZebraNet 10/100 PrintServer", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRFIDModule, "RFID Module, USA and Canada", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkReplacementRFIDCovers, "Replacement RFID Covers, Cables, etc..Hardware", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkElectronicsCables, "Electronics Cables", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkReplacementAntenna, "Replacement Antenna for 802.11ac Wireless PrintServer", selectedModel, selectedHand, selectedDPI, missingParts);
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
            LookupAndAddPart(chkMediaBelts, "Media Drive Belts", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaMotor, "Media Drive Motor", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRollerCouplers, "Couplers for Media Rollers", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPulleys, "Media Drive Pulleys", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkMediaHardware, "Hardware for Media Drive System", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkIdler, "Idler Pulleys", selectedModel, selectedHand, selectedDPI, missingParts);

            // Ribbon Drive System
            LookupAndAddPart(chkRibbonDriveSystem, "Ribbon Drive System", selectedModel, selectedHand, selectedDPI, missingParts);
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
            LookupAndAddPart(chkStandardPeelBar, "Standard Length Peel Bar", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkExtendedPeelBar, "Extended Length Peel Bar", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkRollerPlates, "Roller Plates", selectedModel, selectedHand, selectedDPI, missingParts);
            LookupAndAddPart(chkPeelScrew, "Screw for mounting the Peel Bracket Assembly, Qty of 5", selectedModel, selectedHand, selectedDPI, missingParts);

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

        private string FormatSatoModel(string model, string hand, string dpi)
        {
            return $"{model} {dpi} DPI {hand}";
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
                ModelSku = FormatSatoModel(cmbModel.Text, cmbHand.Text, cmbDPI.Text),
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
                {
                    bool templateExists = File.Exists(templateFile);
                    if (!templateExists)
                    {
                        return (TemplateExists: false, FolderExists: false, ProposedSubFolder: string.Empty, Summary: string.Empty);
                    }

                    bool folderExists = Directory.Exists(baseFolder);
                    if (!folderExists)
                    {
                        return (TemplateExists: true, FolderExists: false, ProposedSubFolder: string.Empty, Summary: string.Empty);
                    }

                    string safeSerial = SanitizeFolderSegment(reportData.SerialNumber);
                    string proposedSubFolder = GetUniqueDirectoryPath(
                        baseFolder,
                        $"Evaluation - {safeSerial} - {reportData.DateValue:MM-dd-yyyy}");
                    string summary = GetExistingFolderSummary(baseFolder);

                    return (TemplateExists: true, FolderExists: true, ProposedSubFolder: proposedSubFolder, Summary: summary);
                });

                if (!preCheck.TemplateExists)
                {
                    UseWaitCursor = false;
                    MessageBox.Show("Template file not found.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                if (preCheck.FolderExists)
                {
                    UseWaitCursor = false;

                    bool isQue = string.Equals(reportData.Distributor.Trim(), "QUE", StringComparison.OrdinalIgnoreCase);
                    string idLabel = isQue ? "Job Number" : "RMA Number";
                    string idValue = isQue ? reportData.JobNumber.Trim() : reportData.Rma.Trim();

                    string prompt =
                        $"A folder for {idLabel} \"{idValue}\" already exists on the network drive:\n\n" +
                        $"{baseFolder}\n\n" +
                        $"Existing contents: {preCheck.Summary}\n\n" +
                        $"If you mistyped the {idLabel}, click No to go back and correct it.\n\n" +
                        $"Click Yes to save this as an additional evaluation in a new subfolder " +
                        $"(existing files will NOT be overwritten):\n{Path.GetFileName(preCheck.ProposedSubFolder)}";

                    DialogResult result = MessageBox.Show(
                        prompt,
                        "Existing Folder Found",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Warning,
                        MessageBoxDefaultButton.Button2);

                    if (result != DialogResult.Yes)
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
                    string safeJobNumber = SanitizeFolderSegment(reportData.JobNumber);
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
                string safeJobNumber = SanitizeFolderSegment(txtJobNumber.Text);
                return Path.Combine(QueEvaluationsRoot, year, "Quest", safeJobNumber);
            }

            string safeRma = SanitizeFolderSegment(txtRMA.Text);
            return Path.Combine(RmaEvaluationsRoot, $"{year} RMA Photos", safeRma);
        }

        private static void SaveEvaluationPhotosToNetwork(string evaluationFolder, List<string> photoPaths, IProgress<string>? progress)
        {
            string photosFolder = Path.Combine(evaluationFolder, "Evaluation photos");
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

        private static string SanitizeFolderSegment(string value)
        {
            string trimmed = value.Trim();
            char[] invalidChars = Path.GetInvalidFileNameChars();
            foreach (char invalid in invalidChars)
            {
                trimmed = trimmed.Replace(invalid, '_');
            }

            return trimmed;
        }

        private static string GetUniqueDirectoryPath(string parentFolder, string folderName)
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

        private static string GetExistingFolderSummary(string folderPath)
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

                var basePhotosDir = new DirectoryInfo(Path.Combine(folderPath, "Evaluation photos"));
                if (basePhotosDir.Exists)
                {
                    ScanDirectory(basePhotosDir);
                }

                foreach (DirectoryInfo evalDir in baseDir.EnumerateDirectories("Evaluation - *", SearchOption.TopDirectoryOnly))
                {
                    ScanDirectory(evalDir);

                    var evalPhotosDir = new DirectoryInfo(Path.Combine(evalDir.FullName, "Evaluation photos"));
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
    }
}