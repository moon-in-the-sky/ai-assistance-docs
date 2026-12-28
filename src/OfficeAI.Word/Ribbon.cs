using System.IO;
using System.Runtime.InteropServices;
using OfficeAI.Core;
using Office = Microsoft.Office.Core;

namespace OfficeAI.WordAddIn
{
    /// <summary>Ribbon.xml의 단추를 눌렀을 때 Word가 호출한다.</summary>
    [ComVisible(true)]
    public sealed class Ribbon : Office.IRibbonExtensibility
    {
        public string GetCustomUI(string ribbonId)
        {
            using (var reader = new StreamReader(typeof(Ribbon).Assembly.GetManifestResourceStream("OfficeAI.WordAddIn.Ribbon.xml")))
                return reader.ReadToEnd();
        }

        public void OnPane(Office.IRibbonControl control) => Globals.ThisAddIn.TogglePane();
        public void OnKey(Office.IRibbonControl control) => Globals.ThisAddIn.EditKey();

        public void OnAction(Office.IRibbonControl control)
        {
            switch (control.Id)
            {
                case "officeaiFormal": Globals.ThisAddIn.Run(EditAction.Formal); break;
                case "officeaiProofread": Globals.ThisAddIn.Run(EditAction.Proofread); break;
                case "officeaiSummarize": Globals.ThisAddIn.Run(EditAction.Summarize); break;
                case "officeaiTranslate": Globals.ThisAddIn.Run(EditAction.Translate); break;
            }
        }
    }
}
