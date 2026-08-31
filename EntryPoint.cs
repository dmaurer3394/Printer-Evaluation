using ModuleContracts;
using System.Windows.Forms;

namespace ZE_Printer_Evaluation
{
    public class EntryPoint : IModuleTab
    {
        public string Title => "Printer Evaluation";

        public UserControl GetMainControl()
        {
            return new MainForm();
        }
    }
}
