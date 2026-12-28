using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Forms;
using System.Windows.Forms.Integration;

namespace OfficeAI.WordAddIn
{
    /// <summary>Word가 작업창 안에 만드는 빈 틀. 그 안에 WPF 화면을 넣는다.</summary>
    [ComVisible(true), Guid(ComIds.PaneGuid), ProgId(ComIds.Pane), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class PaneControl : UserControl
    {
        internal void Show(UIElement view)
        {
            Controls.Add(new ElementHost { Dock = DockStyle.Fill, Child = view });
        }
    }
}
