using System.Windows;
using OfficeAI.Core;
using OfficeAI.UI;

namespace OfficeAI.Demo
{
    public partial class MainWindow : Window
    {
        const string Profiles = "{\"approved_hosts\":[\"ai.example.invalid\"],\"profiles\":[" +
            "{\"name\":\"모델 A\",\"base_url\":\"https://ai.example.invalid/v1\",\"model\":\"sample-a\"}," +
            "{\"name\":\"모델 B\",\"base_url\":\"https://ai.example.invalid/v1\",\"model\":\"sample-b\"}]}";

        public MainWindow()
        {
            InitializeComponent();
            Page.Text = "4월 장비 점검 결과 보고\n\n1. 점검 결과\n" + SampleChat.Paragraph + "\n\n2. 향후 일정\n수리가 끝난 장비는 재점검을 거쳐 순차적으로 가동한다.\n";
            Page.Select(Page.Text.IndexOf(SampleChat.Paragraph), SampleChat.Paragraph.Length);
            Cases.ItemsSource = SampleChat.Cases;
            var model = new PaneViewModel(new TextBoxHost(Page), new SampleChat(() => (string)Cases.SelectedItem),
                Settings.Parse(Profiles).Profiles, Clipboard.SetText);
            PaneSlot.Content = new AssistantPane(model);
            Closed += (s, e) => model.Close();
        }
    }
}
