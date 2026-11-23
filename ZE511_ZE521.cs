using iText.Forms;
using iText.Forms.Fields;
using iText.Kernel.Pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Xml.Linq;

namespace ZE_Printer_Evaluation
{
    public partial class ZE511_ZE521 : UserControl
    {
        private void GenerateEvaluationPDF(string templatePath, string outputPath)
        {
            if (!File.Exists(templatePath))
            {
                MessageBox.Show("Template file not found.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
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
                    if (fields.ContainsKey("txtJobNumber")) fields["txtJobNumber"].SetValue(txtJobNumber.Text);

                    if (fields.ContainsKey("txtDate")) fields["txtDate"].SetValue(dateTimePicker1.Text);

                    if (fields.ContainsKey("txtSerialNumber")) fields["txtSerialNumber"].SetValue(txtSerialNumber.Text);

                    if (fields.ContainsKey("txtDistributor")) fields["txtDistributor"].SetValue(cmbDistributor.Text);

                    if (fields.ContainsKey("txtRMA")) fields["txtRMA"].SetValue(txtRMA.Text);

                    if (fields.ContainsKey("txtTech")) fields["txtTech"].SetValue(txtTech.Text);

                    if (fields.ContainsKey("txtSuspectedIssue")) fields["txtSuspectedIssue"].SetValue(txtStatedIssue.Text);

                    if (fields.ContainsKey("txtWorkDone")) fields["txtWorkDone"].SetValue(txtWorkDone.Text);

                    if (fields.ContainsKey("txtModel")) fields["txtModel"].SetValue(GenerateZebraSKU(cmbModel.Text, cmbHand.Text, cmbDPI.Text));

                    if (fields.ContainsKey("txtPartNumber"))
                    {
                        string partListString = "";
                        for (int i = 0; i < lstResults.Items.Count; i++)
                        {
                            partListString += $"{lstResults.Items[i]}\n\n";
                        }
                        
                        fields["txtPartNumber"].SetValue(partListString.TrimEnd());
                    }

                    if (fields.ContainsKey("txtDescription"))
                    {
                        string descListString = "";
                        for (int i = 0; i < lstDescription.Items.Count; i++)
                        {
                            descListString += $"{lstDescription.Items[i]}\n\n";
                        }
                        
                        fields["txtDescription"].SetValue(descListString.TrimEnd());
                    }

                    // Lock the PDF so it cannot be edited further
                    form.FlattenFields();
                }

                MessageBox.Show("PDF generated successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed to generate PDF: {ex.Message}", "System Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private List<PrinterPart> partsDatabase;

        public ZE511_ZE521()
        {
            InitializeComponent();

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
                new PrinterPart { PartNumber = "P1112750-002", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-002" },
                new PrinterPart { PartNumber = "P1112750-002", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-002" },
                new PrinterPart { PartNumber = "P1112750-002", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-002" },
                new PrinterPart { PartNumber = "P1112750-001", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-001" },
                new PrinterPart { PartNumber = "P1112750-001", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-001" },
                new PrinterPart { PartNumber = "P1112750-001", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-001" },
                new PrinterPart { PartNumber = "P1112750-004", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-004", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Cover", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-004", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Cover", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-003", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-003" },
                new PrinterPart { PartNumber = "P1112750-003", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-003" },
                new PrinterPart { PartNumber = "P1112750-003", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Cover", CtmPartNumber = "ZEB-P1112750-003" },

                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },
                new PrinterPart { PartNumber = "P1112750-005", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Control Panel", CtmPartNumber = "ZEB-P1112750-005 " },

                new PrinterPart { PartNumber = "P1112750-008", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-008" },
                new PrinterPart { PartNumber = "P1112750-008", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-008" },
                new PrinterPart { PartNumber = "P1112750-008", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-008" },
                new PrinterPart { PartNumber = "P1112750-007", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-007" },
                new PrinterPart { PartNumber = "P1112750-007", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-007" },
                new PrinterPart { PartNumber = "P1112750-007", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-007" },
                new PrinterPart { PartNumber = "P1112750-008", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-008" },
                new PrinterPart { PartNumber = "P1112750-008", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-008" },
                new PrinterPart { PartNumber = "P1112750-008", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-008" },
                new PrinterPart { PartNumber = "P1112750-007", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-007" },
                new PrinterPart { PartNumber = "P1112750-007", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-007" },
                new PrinterPart { PartNumber = "P1112750-007", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Electronics Cover", CtmPartNumber = "ZEB-P1112750-007" },

                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Window for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },

                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },
                new PrinterPart { PartNumber = "P1046696-080", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Hinges for Media Cover", CtmPartNumber = "ZEB-P1046696-080" },

                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-076", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Covers for the Control Panel", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },
                new PrinterPart { PartNumber = "P1046696-085", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Long Screws for the Electronics Cover (Qty of 4)", CtmPartNumber = "ZEB-P1046696-085" },

                new PrinterPart { PartNumber = "P1112750-009", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Printhead", CtmPartNumber = "ZEB-P1112750-009" },
                new PrinterPart { PartNumber = "P1112750-010", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Printhead", CtmPartNumber = "ZEB-P1112750-010" },
                new PrinterPart { PartNumber = "P1112750-011", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Printhead", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-009", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Printhead", CtmPartNumber = "ZEB-P1112750-009" },
                new PrinterPart { PartNumber = "P1112750-010", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Printhead", CtmPartNumber = "ZEB-P1112750-010" },
                new PrinterPart { PartNumber = "P1112750-011", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Printhead", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-012", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Printhead", CtmPartNumber = "ZEB-P1112750-012" },
                new PrinterPart { PartNumber = "P1112750-013", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Printhead", CtmPartNumber = "ZEB-P1112750-013" },
                new PrinterPart { PartNumber = "NO PART NUMBER", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Printhead", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-012", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Printhead", CtmPartNumber = "ZEB-P1112750-012" },
                new PrinterPart { PartNumber = "P1112750-013", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Printhead", CtmPartNumber = "ZEB-P1112750-013" },
                new PrinterPart { PartNumber = "NO PART NUMBER", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Printhead", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1112750-031", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-031" },
                new PrinterPart { PartNumber = "P1112750-031", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-031" },
                new PrinterPart { PartNumber = "P1112750-031", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-031" },
                new PrinterPart { PartNumber = "P1112750-030", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-030" },
                new PrinterPart { PartNumber = "P1112750-030", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-030" },
                new PrinterPart { PartNumber = "P1112750-030", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-030" },
                new PrinterPart { PartNumber = "P1112750-033", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-033" },
                new PrinterPart { PartNumber = "P1112750-033", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-033" },
                new PrinterPart { PartNumber = "P1112750-033", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-033" },
                new PrinterPart { PartNumber = "P1112750-032", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-032" },
                new PrinterPart { PartNumber = "P1112750-032", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-032" },
                new PrinterPart { PartNumber = "P1112750-032", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Print Mechanism", CtmPartNumber = "ZEB-P1112750-032" },

                new PrinterPart { PartNumber = "P1112750-023", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-023" },
                new PrinterPart { PartNumber = "P1112750-023", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-023" },
                new PrinterPart { PartNumber = "P1112750-023", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-023" },
                new PrinterPart { PartNumber = "P1112750-023", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-023" },
                new PrinterPart { PartNumber = "P1112750-023", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-023" },
                new PrinterPart { PartNumber = "P1112750-023", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-023" },
                new PrinterPart { PartNumber = "P1112750-024", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-024", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-024", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-024", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-024", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-024", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Pivot Bar and Toggle Assemblies", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },
                new PrinterPart { PartNumber = "P1112750-025", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Toggle Assemblies", CtmPartNumber = "ZEB-P1112750-025" },

                new PrinterPart { PartNumber = "P1112750-034", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-034" },
                new PrinterPart { PartNumber = "P1112750-034", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-034" },
                new PrinterPart { PartNumber = "P1112750-034", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-034" },
                new PrinterPart { PartNumber = "P1112750-034", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-034" },
                new PrinterPart { PartNumber = "P1112750-034", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-034" },
                new PrinterPart { PartNumber = "P1112750-034", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-034" },
                new PrinterPart { PartNumber = "P1112750-035", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-035" },
                new PrinterPart { PartNumber = "P1112750-035", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-035" },
                new PrinterPart { PartNumber = "P1112750-035", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-035" },
                new PrinterPart { PartNumber = "P1112750-035", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-035" },
                new PrinterPart { PartNumber = "P1112750-035", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-035" },
                new PrinterPart { PartNumber = "P1112750-035", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Ribbon Strip Plate & Ribbon Static Brush", CtmPartNumber = "ZEB-P1112750-035" },

                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },
                new PrinterPart { PartNumber = "P1112750-038", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Cables for Printhead (power, data, ground)", CtmPartNumber = "ZEB-P1112750-038" },

                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },
                new PrinterPart { PartNumber = "P1046696-008", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Latch for Print Mechanism", CtmPartNumber = "ZEB-P1046696-008" },

                new PrinterPart { PartNumber = "P1112750-027", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "ZEB-P1112750-027" },
                new PrinterPart { PartNumber = "P1112750-027", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "ZEB-P1112750-027" },
                new PrinterPart { PartNumber = "P1112750-027", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "ZEB-P1112750-027" },
                new PrinterPart { PartNumber = "P1112750-026", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "ZEB-P1112750-026" },
                new PrinterPart { PartNumber = "P1112750-026", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "ZEB-P1112750-026" },
                new PrinterPart { PartNumber = "P1112750-026", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "ZEB-P1112750-026" },
                new PrinterPart { PartNumber = "P1112750-029", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-029", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-029", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-028", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-028", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-028", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Ruler for Toggle Position, Qty of 3", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1112750-036", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-036" },
                new PrinterPart { PartNumber = "P1112750-036", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-036" },
                new PrinterPart { PartNumber = "P1112750-036", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-036" },
                new PrinterPart { PartNumber = "P1112750-036", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-036" },
                new PrinterPart { PartNumber = "P1112750-036", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-036" },
                new PrinterPart { PartNumber = "P1112750-036", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-036" },
                new PrinterPart { PartNumber = "P1112750-037", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-037" },
                new PrinterPart { PartNumber = "P1112750-037", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-037" },
                new PrinterPart { PartNumber = "P1112750-037", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-037" },
                new PrinterPart { PartNumber = "P1112750-037", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-037" },
                new PrinterPart { PartNumber = "P1112750-037", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-037" },
                new PrinterPart { PartNumber = "P1112750-037", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "PCBA for the Printhead Interface Adapter", CtmPartNumber = "ZEB-P1112750-037" },

                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },
                new PrinterPart { PartNumber = "P1046696-107", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Ground Contact for Print Mechanism", CtmPartNumber = "ZEB-P1046696-107" },

                // Rollers and Hardware
                new PrinterPart { PartNumber = "P1112750-039", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-039" },
                new PrinterPart { PartNumber = "P1112750-039", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-039" },
                new PrinterPart { PartNumber = "P1112750-039", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-039" },
                new PrinterPart { PartNumber = "P1112750-039", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-039" },
                new PrinterPart { PartNumber = "P1112750-039", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-039" },
                new PrinterPart { PartNumber = "P1112750-039", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-039" },
                new PrinterPart { PartNumber = "P1112750-040", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-040" },
                new PrinterPart { PartNumber = "P1112750-040", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-040" },
                new PrinterPart { PartNumber = "P1112750-040", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-040" },
                new PrinterPart { PartNumber = "P1112750-040", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-040" },
                new PrinterPart { PartNumber = "P1112750-040", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-040" },
                new PrinterPart { PartNumber = "P1112750-040", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Platen, Pinch and Peel Rollers", CtmPartNumber = "ZEB-P1112750-040" },

                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },
                new PrinterPart { PartNumber = "P1112750-070", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Assorted Hardware (screws, washers, etc…)", CtmPartNumber = "ZEB-P1112750-070" },

                // Electronics
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },
                new PrinterPart { PartNumber = "P1112750-042", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Power Supply", CtmPartNumber = "ZEB-P1112750-042" },

                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },
                new PrinterPart { PartNumber = "P1112750-041", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Main Logic Board", CtmPartNumber = "ZEB-P1112750-041" },

                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },
                new PrinterPart { PartNumber = "P1112750-045A", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Wireless 802.11ac PrintServer, USA and Canada", CtmPartNumber = "ZEB-P1112750-045A" },

                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-087", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Latch for Electronics Chassis", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },
                new PrinterPart { PartNumber = "P1112750-044", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Applicator Interface PCBA", CtmPartNumber = "ZEB-P1112750-044" },

                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },
                new PrinterPart { PartNumber = "P1112750-043", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Ribbon Motor Control PCBA", CtmPartNumber = "ZEB-P1112750-043" },

                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },
                new PrinterPart { PartNumber = "P1083320-040", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Parallel Port Card", CtmPartNumber = "ZEB-P1083320-040" },

                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },
                new PrinterPart { PartNumber = "P1058930-074", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Internal ZebraNet 10/100 PrintServer", CtmPartNumber = "ZEB-P1058930-074" },

                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },
                new PrinterPart { PartNumber = "P1112750-046A", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "RFID Module, USA and Canada", CtmPartNumber = "ZEB-P1112750-046A" },

                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-047", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Replacement RFID Covers, Cables, etc..Hardware", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },
                new PrinterPart { PartNumber = "P1112750-048", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Electronics Cables", CtmPartNumber = "ZEB-P1112750-048" },

                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },
                new PrinterPart { PartNumber = "P1037974-053", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Replacement Antenna for 802.11ac Wireless PrintServer", CtmPartNumber = "ZEB-P1037974-053" },

                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },
                new PrinterPart { PartNumber = "P1112750-050", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Slot Covers for Options", CtmPartNumber = "ZEB-P1112750-050" },

                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-049", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Mounting Plates/Brackets for PCBAs", CtmPartNumber = "NO CTM PART NUMBER" },

                // Sensors
                new PrinterPart { PartNumber = "P1112750-052", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-052" },
                new PrinterPart { PartNumber = "P1112750-052", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-052" },
                new PrinterPart { PartNumber = "P1112750-052", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-052" },
                new PrinterPart { PartNumber = "P1112750-051", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-051" },
                new PrinterPart { PartNumber = "P1112750-051", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-051" },
                new PrinterPart { PartNumber = "P1112750-051", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-051" },
                new PrinterPart { PartNumber = "P1112750-054", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-054" },
                new PrinterPart { PartNumber = "P1112750-054", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-054" },
                new PrinterPart { PartNumber = "P1112750-054", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-054" },
                new PrinterPart { PartNumber = "P1112750-053", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-053" },
                new PrinterPart { PartNumber = "P1112750-053", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-053" },
                new PrinterPart { PartNumber = "P1112750-053", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Sensor", CtmPartNumber = "ZEB-P1112750-053" },

                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },
                new PrinterPart { PartNumber = "P1112750-055", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Door Open Sensor", CtmPartNumber = "ZEB-P1112750-055" },

                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },
                new PrinterPart { PartNumber = "P1112750-056", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Encoder Sensors for Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-056" },

                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },
                new PrinterPart { PartNumber = "P1112750-057", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Printhead Open Sensor", CtmPartNumber = "ZEB-P1112750-057" },

                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },
                new PrinterPart { PartNumber = "P1112750-058", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Ribbon Sensor", CtmPartNumber = "ZEB-P1112750-058" },

                // Media Drive System
                new PrinterPart { PartNumber = "P1112750-061", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-062", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Drive System", CtmPartNumber = "ZEB-P1112750-062" },
                new PrinterPart { PartNumber = "P1112750-062", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Drive System", CtmPartNumber = "ZEB-P1112750-062" },
                new PrinterPart { PartNumber = "P1112750-059", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "ZEB-P1112750-059" },
                new PrinterPart { PartNumber = "P1112750-060", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Drive System", CtmPartNumber = "ZEB-P1112750-060" },
                new PrinterPart { PartNumber = "P1112750-060", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Drive System", CtmPartNumber = "ZEB-P1112750-060" },
                new PrinterPart { PartNumber = "P1112750-061", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-062", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Drive System", CtmPartNumber = "ZEB-P1112750-062" },
                new PrinterPart { PartNumber = "NO PART NUMBER", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-059", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Drive System", CtmPartNumber = "ZEB-P1112750-059" },
                new PrinterPart { PartNumber = "P1112750-060", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Drive System", CtmPartNumber = "ZEB-P1112750-060" },
                new PrinterPart { PartNumber = "NO PART NUMBER", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },
                new PrinterPart { PartNumber = "P1046696-146", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Drive Belts", CtmPartNumber = "ZEB-P1046696-146" },

                new PrinterPart { PartNumber = "P1112750-064", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-064", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-064", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-063", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-063", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-063", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-064", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-064", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-064", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-063", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-063", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-063", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Drive Motor", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "ZEB-P1046696-103" },
                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Couplers for Media Rollers", CtmPartNumber = "ZEB-P1046696-103" },
                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Couplers for Media Rollers", CtmPartNumber = "ZEB-P1046696-103" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "ZEB-P1046696-103" },
                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Couplers for Media Rollers", CtmPartNumber = "ZEB-P1046696-103" },
                new PrinterPart { PartNumber = "P1046696-103", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Couplers for Media Rollers", CtmPartNumber = "ZEB-P1046696-103" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-102", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Couplers for Media Rollers", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-127", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Drive Pulleys", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Drive Pulleys", CtmPartNumber = "ZEB-P1046696-128" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Drive Pulleys", CtmPartNumber = "ZEB-P1046696-128" },
                new PrinterPart { PartNumber = "P1046696-127", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Drive Pulleys", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Drive Pulleys", CtmPartNumber = "ZEB-P1046696-128" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Drive Pulleys", CtmPartNumber = "ZEB-P1046696-128" },
                new PrinterPart { PartNumber = "P1046696-127", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Drive Pulleys", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Drive Pulleys", CtmPartNumber = "ZEB-P1046696-128" },
                new PrinterPart { PartNumber = "NO PART NUMBER", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Drive Pulleys", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-127", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Drive Pulleys", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-128", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Drive Pulleys", CtmPartNumber = "ZEB-P1046696-128" },
                new PrinterPart { PartNumber = "NO PART NUMBER", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Drive Pulleys", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-129", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Hardware for Media Drive System", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },
                new PrinterPart { PartNumber = "P1046696-130", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Idler Pulleys", CtmPartNumber = "ZEB-P1046696-130" },

                // Ribbon Drive System
                new PrinterPart { PartNumber = "P1112750-083", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-083" },
                new PrinterPart { PartNumber = "P1112750-083", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-083" },
                new PrinterPart { PartNumber = "P1112750-083", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-083" },
                new PrinterPart { PartNumber = "P1112750-082", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-082" },
                new PrinterPart { PartNumber = "P1112750-082", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-082" },
                new PrinterPart { PartNumber = "P1112750-082", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-082" },
                new PrinterPart { PartNumber = "P1112750-083", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-083" },
                new PrinterPart { PartNumber = "P1112750-083", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-083" },
                new PrinterPart { PartNumber = "P1112750-083", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-083" },
                new PrinterPart { PartNumber = "P1112750-082", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-082" },
                new PrinterPart { PartNumber = "P1112750-082", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-082" },
                new PrinterPart { PartNumber = "P1112750-082", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Ribbon Drive System", CtmPartNumber = "ZEB-P1112750-082" },

                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-040", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Drive Gears for Ribbon Spindles", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-037", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-038", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Ribbon Spindles (Supply & Take-Up)", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1112750-019", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-019" },
                new PrinterPart { PartNumber = "P1112750-019", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-019" },
                new PrinterPart { PartNumber = "P1112750-019", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-019" },
                new PrinterPart { PartNumber = "P1112750-019", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-019" },
                new PrinterPart { PartNumber = "P1112750-019", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-019" },
                new PrinterPart { PartNumber = "P1112750-019", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-019" },
                new PrinterPart { PartNumber = "P1112750-020", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-020" },
                new PrinterPart { PartNumber = "P1112750-020", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-020" },
                new PrinterPart { PartNumber = "P1112750-020", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-020" },
                new PrinterPart { PartNumber = "P1112750-020", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-020" },
                new PrinterPart { PartNumber = "P1112750-020", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-020" },
                new PrinterPart { PartNumber = "P1112750-020", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Ribbon Rollers", CtmPartNumber = "ZEB-P1112750-020" },

                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-084", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Mounting Hardware for Ribbon Drive System", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-131", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Shield for the Ribbon Take Up Spindle", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "ZEB-P1046696-091" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "ZEB-P1046696-091" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "ZEB-P1046696-091" },
                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-092", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "ZEB-P1046696-091" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "ZEB-P1046696-091" },
                new PrinterPart { PartNumber = "P1046696-091", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Covers for Media Drive System & Ribbon Spindle Drive", CtmPartNumber = "ZEB-P1046696-091" },

                // Media Path Components
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-053" },
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-053" },
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-053" },
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-053" },
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-053" },
                new PrinterPart { PartNumber = "P1046696-053", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-053" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-054" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-054" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-054" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-054" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-054" },
                new PrinterPart { PartNumber = "P1046696-054", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Guide Posts", CtmPartNumber = "ZEB-P1046696-054" },

                new PrinterPart { PartNumber = "P1046696-056", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-056" },
                new PrinterPart { PartNumber = "P1046696-056", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-056" },
                new PrinterPart { PartNumber = "P1046696-056", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-056" },
                new PrinterPart { PartNumber = "P1046696-055", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-055" },
                new PrinterPart { PartNumber = "P1046696-055", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-055" },
                new PrinterPart { PartNumber = "P1046696-055", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-055" },
                new PrinterPart { PartNumber = "P1046696-058", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-058" },
                new PrinterPart { PartNumber = "P1046696-058", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-058" },
                new PrinterPart { PartNumber = "P1046696-058", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-058" },
                new PrinterPart { PartNumber = "P1046696-057", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-057" },
                new PrinterPart { PartNumber = "P1046696-057", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-057" },
                new PrinterPart { PartNumber = "P1046696-057", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Upper Segmented Pinch Roller Assembly", CtmPartNumber = "ZEB-P1046696-057" },

                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },
                new PrinterPart { PartNumber = "P1046696-061", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Media Guides", CtmPartNumber = "ZEB-P1046696-061" },

                new PrinterPart { PartNumber = "P1046696-112", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-112" },
                new PrinterPart { PartNumber = "P1046696-112", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-112" },
                new PrinterPart { PartNumber = "P1046696-112", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-112" },
                new PrinterPart { PartNumber = "P1046696-111", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-111" },
                new PrinterPart { PartNumber = "P1046696-111", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-111" },
                new PrinterPart { PartNumber = "P1046696-111", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-111" },
                new PrinterPart { PartNumber = "P1046696-114", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-114" },
                new PrinterPart { PartNumber = "P1046696-114", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-114" },
                new PrinterPart { PartNumber = "P1046696-114", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-114" },
                new PrinterPart { PartNumber = "P1046696-113", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-113" },
                new PrinterPart { PartNumber = "P1046696-113", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-113" },
                new PrinterPart { PartNumber = "P1046696-113", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Latch and Deflector", CtmPartNumber = "ZEB-P1046696-113" },

                new PrinterPart { PartNumber = "P1112750-077", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-077" },
                new PrinterPart { PartNumber = "P1112750-077", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-077" },
                new PrinterPart { PartNumber = "P1112750-077", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-077" },
                new PrinterPart { PartNumber = "P1112750-077", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-077" },
                new PrinterPart { PartNumber = "P1112750-077", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-077" },
                new PrinterPart { PartNumber = "P1112750-077", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-077" },
                new PrinterPart { PartNumber = "P1112750-078", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-078" },
                new PrinterPart { PartNumber = "P1112750-078", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-078" },
                new PrinterPart { PartNumber = "P1112750-078", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-078" },
                new PrinterPart { PartNumber = "P1112750-078", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-078" },
                new PrinterPart { PartNumber = "P1112750-078", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-078" },
                new PrinterPart { PartNumber = "P1112750-078", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Peel Bracket Assembly", CtmPartNumber = "ZEB-P1112750-078" },

                new PrinterPart { PartNumber = "P1112750-065", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "ZEB-P1112750-065" },
                new PrinterPart { PartNumber = "P1112750-065", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "ZEB-P1112750-065" },
                new PrinterPart { PartNumber = "P1112750-065", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "ZEB-P1112750-065" },
                new PrinterPart { PartNumber = "P1112750-065", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "ZEB-P1112750-065" },
                new PrinterPart { PartNumber = "P1112750-065", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "ZEB-P1112750-065" },
                new PrinterPart { PartNumber = "P1112750-065", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "ZEB-P1112750-065" },
                new PrinterPart { PartNumber = "P1112750-066", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-066", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-066", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-066", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-066", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "NO CTM PART NUMBER" },
                new PrinterPart { PartNumber = "P1112750-066", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Platen Support and Guard for Printhead", CtmPartNumber = "NO CTM PART NUMBER" },

                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-074" },
                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-074" },
                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-074" },
                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-074" },
                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-074" },
                new PrinterPart { PartNumber = "P1046696-074", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-074" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-075" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-075" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-075" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-075" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-075" },
                new PrinterPart { PartNumber = "P1046696-075", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Standard Length Peel Bar", CtmPartNumber = "ZEB-P1046696-075" },

                new PrinterPart { PartNumber = "P1112750-067", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-067" },
                new PrinterPart { PartNumber = "P1112750-067", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-067" },
                new PrinterPart { PartNumber = "P1112750-067", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-067" },
                new PrinterPart { PartNumber = "P1112750-067", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-067" },
                new PrinterPart { PartNumber = "P1112750-067", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-067" },
                new PrinterPart { PartNumber = "P1112750-067", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-067" },
                new PrinterPart { PartNumber = "P1112750-068", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-068" },
                new PrinterPart { PartNumber = "P1112750-068", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-068" },
                new PrinterPart { PartNumber = "P1112750-068", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-068" },
                new PrinterPart { PartNumber = "P1112750-068", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-068" },
                new PrinterPart { PartNumber = "P1112750-068", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-068" },
                new PrinterPart { PartNumber = "P1112750-068", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Extended Length Peel Bar", CtmPartNumber = "ZEB-P1112750-068" },

                new PrinterPart { PartNumber = "P1112750-080", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-080" },
                new PrinterPart { PartNumber = "P1112750-080", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-080" },
                new PrinterPart { PartNumber = "P1112750-080", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-080" },
                new PrinterPart { PartNumber = "P1112750-079", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-079" },
                new PrinterPart { PartNumber = "P1112750-079", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-079" },
                new PrinterPart { PartNumber = "P1112750-079", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-079" },
                new PrinterPart { PartNumber = "P1112750-080", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-080" },
                new PrinterPart { PartNumber = "P1112750-080", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-080" },
                new PrinterPart { PartNumber = "P1112750-080", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-080" },
                new PrinterPart { PartNumber = "P1112750-079", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-079" },
                new PrinterPart { PartNumber = "P1112750-079", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-079" },
                new PrinterPart { PartNumber = "P1112750-079", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Roller Plates", CtmPartNumber = "ZEB-P1112750-079" },

                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE511", Hand = "LH", DPI = "203", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE511", Hand = "LH", DPI = "300", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE511", Hand = "LH", DPI = "600", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE511", Hand = "RH", DPI = "203", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE511", Hand = "RH", DPI = "300", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE511", Hand = "RH", DPI = "600", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE521", Hand = "LH", DPI = "203", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE521", Hand = "LH", DPI = "300", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE521", Hand = "LH", DPI = "600", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE521", Hand = "RH", DPI = "203", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE521", Hand = "RH", DPI = "300", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },
                new PrinterPart { PartNumber = "P1112750-081", Model = "ZE521", Hand = "RH", DPI = "600", PartType = "Screw for mounting the Peel Bracket Assembly, Qty of 5", CtmPartNumber = "ZEB-P1112750-081" },

            };

            cmbModel.Items.Add("ZE511");
            cmbModel.Items.Add("ZE521");

            cmbHand.Items.Add("LH");
            cmbHand.Items.Add("RH");

            cmbDPI.Items.Add("203");
            cmbDPI.Items.Add("300");
            cmbDPI.Items.Add("600");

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

            if (lstResults.Items.Count == 0)
            {
                MessageBox.Show("No parts selected.", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                return;
            }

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

                if (cmbDistributor.Text == "QUE")
                {
                    lstResults.Items.Add(part.PartNumber);
                    lstDescription.Items.Add(part.PartType);
                }

                else if (cmbDistributor.Text != "QUE")
                {
                    if (part.CtmPartNumber == "NO CTM PART NUMBER")
                    {
                        missingParts.Add($"{part.PartType} (OEM: {part.PartNumber})");
                    }
                    else
                    {
                        lstResults.Items.Add(part.CtmPartNumber);
                        lstDescription.Items.Add(part.PartType);
                    }

                }
                else
                {
                    lstResults.Items.Add(partType + ": Not found");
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

            if (model == "ZE511")
            {
                return $"ZE5114{dpiCode}-{handCode}{suffix}";
            }
            else if (model == "ZE521")
            {
                return $"ZE5216{dpiCode}-{handCode}{suffix}";
            }
            else
            {
                return $"{model}{dpiCode}-{handCode}{suffix}";
            }
        }

        private void btnCreate_Click(object sender, EventArgs e)
        {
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

            if (cmbDistributor.Text != "QUE")
            {
                if (string.IsNullOrWhiteSpace(txtRMA.Text))
                {
                    MessageBox.Show("Enter an RMA number", "Required Field", MessageBoxButtons.OK, MessageBoxIcon.None);
                    return;
                }
            }

            //string templateFile = @"C:\myStuff\apps\ZE Printer Evaluation\photos\printerTemplate.pdf";
            string templateFile = @"F:\EMPLOYEE FOLDERS\Tech Support\1 - Employee Folders\Dalton M\printerTemplate.pdf";

            using (SaveFileDialog saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Filter = "PDF Documents (*.pdf)|*.pdf";
                saveFileDialog.Title = "Save Evaluation PDF";

                saveFileDialog.FileName = $"Evaluation Report - {txtJobNumber.Text} - {DateTime.Now:MM-dd-yyyy}.pdf";

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    string outputFile = saveFileDialog.FileName;
                    GenerateEvaluationPDF(templateFile, outputFile);
                }
            }
        }

        private void chkPrintMechanism_CheckedChanged(object sender, EventArgs e)
        {

        }
    }

    public class PrinterPart
    {
        public string PartNumber { get; set; }
        public string Model { get; set; }
        public string Hand { get; set; }
        public string DPI { get; set; }
        public string PartType { get; set; }
        public string CtmPartNumber { get; set; }
    }
}