using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using OfficeAI.Demo;
using OfficeAI.UI;

// 시험용 프로그램을 띄워 실제 버튼을 누르고 화면을 PNG로 남긴다. Windows에서만 실행한다.
static partial class Program
{
    static string shots;

    static void Screens()
    {
        Exception error = null;
        var thread = new Thread(() =>
        {
            try { DriveDemo(); }
            catch (Exception e) { error = e; }
            finally { Dispatcher.CurrentDispatcher.InvokeShutdown(); }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        if (!thread.Join(TimeSpan.FromSeconds(90))) throw new TimeoutException();
        if (error != null) throw new Exception("화면 시험 실패", error);
    }

    static void DriveDemo()
    {
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(Dispatcher.CurrentDispatcher));
        var window = new MainWindow();
        window.Show();
        window.Activate();
        var page = (TextBox)window.FindName("Page");
        var cases = (ComboBox)window.FindName("Cases");
        var pane = (AssistantPane)((ContentControl)window.FindName("PaneSlot")).Content;
        var model = (PaneViewModel)pane.DataContext;
        var before = page.Text;
        Until(() => pane.IsLoaded && model.IsReady);
        Shot(window, "1-ready");

        Click(pane, "FormalButton");
        Until(() => model.IsWaiting);
        Shot(window, "2-waiting");
        Until(() => model.IsReview);
        Equal(before, page.Text, "승인 전 문서");
        Shot(window, "3-review");
        Click(pane, "ReplaceButton");
        Until(() => model.IsDone);
        Check(page.Text.Contains("이상이 확인됨") && page.Text.EndsWith("가동한다.\n"), page.Text);
        Shot(window, "4-done");
        page.Undo();
        Equal(before, page.Text, "실행 취소 한 번");

        Click(pane, "NextButton");
        Until(() => model.IsReady);
        page.Select(page.Text.IndexOf("이번 달"), SampleChat.Paragraph.Length);
        cases.SelectedIndex = 1;
        Click(pane, "FormalButton");
        Until(() => model.IsReview);
        Check(model.HasWarning && !Find<Button>(pane, "ReplaceButton").IsEnabled, "경고 확인 전 교체 버튼");
        Shot(window, "5-warning");
        Find<CheckBox>(pane, "ConfirmBox").IsChecked = true;
        Until(() => Find<Button>(pane, "ReplaceButton").IsEnabled);

        // 요청한 뒤 사용자가 문서를 고친 경우
        page.Text = page.Text.Replace("이번 달", "지난달");
        var edited = page.Text;
        Click(pane, "ReplaceButton");
        Until(() => model.HasNotice);
        Equal(edited, page.Text, "달라진 문서에 쓰지 않음");
        Shot(window, "6-changed");
        Click(pane, "CancelReviewButton");
        Until(() => model.IsReady);

        // 좁은 작업창과 오류 안내
        ((Grid)((ContentControl)window.FindName("PaneSlot")).Parent).ColumnDefinitions[2].Width = new GridLength(280);
        page.Select(0, 30);
        cases.SelectedIndex = 3;
        Click(pane, "ProofreadButton");
        Until(() => model.IsReady && model.HasNotice);
        Shot(window, "7-error-narrow");
        foreach (var name in new[] { "FormalButton", "ProofreadButton", "SummarizeButton", "TranslateButton" }) Fits(Find<Button>(pane, name));
        cases.SelectedIndex = 1;
        page.Select(0, page.Text.Length);
        Click(pane, "FormalButton");
        Until(() => model.IsReview);
        Shot(window, "8-long-narrow");
        foreach (var name in new[] { "ReplaceButton", "CopyButton", "AgainButton", "CancelReviewButton" }) Fits(Find<Button>(pane, name));
        var button = Find<Button>(pane, "ReplaceButton");
        Check(button.TranslatePoint(new Point(0, button.ActualHeight), pane).Y <= pane.ActualHeight, "긴 글에서 버튼이 화면 밖으로 나감");

        // 키보드로 작업하던 사용자는 단계가 바뀌어도 작업창 안에 남는다.
        Click(pane, "CancelReviewButton");
        Until(() => model.IsReady);
        cases.SelectedIndex = 0;
        if (Find<Button>(pane, "FormalButton").Focus() && pane.IsKeyboardFocusWithin)
        {
            Click(pane, "FormalButton");
            Until(() => ReferenceEquals(Keyboard.FocusedElement, Find<Button>(pane, "CancelWaitButton")));
            Until(() => ReferenceEquals(Keyboard.FocusedElement, Find<Button>(pane, "CopyButton")));
        }
        else throw new Exception("키보드 포커스를 얻지 못함");
        // 문서에서 입력 중이면 포커스를 뺏지 않는다.
        page.Focus();
        Click(pane, "CancelReviewButton");
        Until(() => model.IsReady);
        Until(() => ReferenceEquals(Keyboard.FocusedElement, page));
        window.Close();
        Equal(PaneStep.Ready, model.Step);
        DriveKeyDialog();
    }

    sealed class Vault : OfficeAI.Core.IKeyVault
    {
        internal string Name, Key;
        public string Read(string name) { return name == Name ? Key : null; }
        public void Write(string name, string key) { Name = name; Key = key; }
        public void Delete(string name) { Name = Key = null; }
    }

    static void DriveKeyDialog()
    {
        var vault = new Vault();
        var profiles = OfficeAI.Core.Settings.Load(RepoFile("examples/settings.example.json")).Profiles;
        var dialog = new KeyDialog(profiles, vault);
        dialog.Show();
        Pump(100);
        Press(Find<Button>(dialog, "SaveButton"));
        Check(vault.Key == null && Find<TextBlock>(dialog, "ErrorText").IsVisible, "빈 키");
        Find<PasswordBox>(dialog, "KeyBox").Password = "한글 키";
        Press(Find<Button>(dialog, "SaveButton"));
        Check(vault.Key == null, "잘못된 키");
        Shot(dialog, "9-key");
        Find<PasswordBox>(dialog, "KeyBox").Password = " sample-key ";
        Press(Find<Button>(dialog, "SaveButton"));
        Check(vault.Name == profiles[0].KeyName && vault.Key == "sample-key" && !dialog.IsVisible, "키 저장");

        dialog = new KeyDialog(profiles, vault);
        dialog.Show();
        Pump(100);
        Check(Find<PasswordBox>(dialog, "KeyBox").Password == "", "저장된 키를 화면에 넣지 않음");
        Press(Find<Button>(dialog, "DeleteButton"));
        Check(vault.Key == null && !dialog.IsVisible, "키 삭제");

        var two = OfficeAI.Core.Settings.Parse("{\"approved_hosts\":[\"a.example.invalid\",\"b.example.invalid\"],\"profiles\":[" +
            "{\"name\":\"A\",\"base_url\":\"https://a.example.invalid/v1\",\"model\":\"a\"}," +
            "{\"name\":\"B\",\"base_url\":\"https://b.example.invalid/v1\",\"model\":\"b\"}]}").Profiles;
        dialog = new KeyDialog(two, vault);
        dialog.Show();
        Pump(100);
        Find<PasswordBox>(dialog, "KeyBox").Password = "key-for-a";
        Find<ComboBox>(dialog, "Servers").SelectedIndex = 1;
        Press(Find<Button>(dialog, "SaveButton"));
        Check(vault.Key == null && dialog.IsVisible, "서버를 바꾸면 입력하던 키를 버림");
        dialog.Close();
    }

    static T Find<T>(FrameworkElement root, string name) where T : class
    {
        var found = root.FindName(name) as T;
        if (found == null) throw new Exception("찾을 수 없음: " + name);
        return found;
    }

    // 버튼 글자가 잘리지 않는지 확인한다.
    static void Fits(Button button)
    {
        var text = new FormattedText((string)button.Content, System.Globalization.CultureInfo.InvariantCulture, FlowDirection.LeftToRight,
            new Typeface(button.FontFamily, button.FontStyle, button.FontWeight, button.FontStretch), button.FontSize, Brushes.Black, 1);
        double room = button.ActualWidth - button.Padding.Left - button.Padding.Right - 2;
        Check(text.Width <= room, button.Content + " 버튼 글자 폭 " + text.Width + ", 자리 " + room);
    }

    static void Click(AssistantPane pane, string name)
    {
        var button = Find<Button>(pane, name);
        Until(() => button.IsEnabled && button.IsVisible);
        Press(button);
    }

    static void Press(Button button)
    {
        ((IInvokeProvider)new ButtonAutomationPeer(button).GetPattern(PatternInterface.Invoke)).Invoke();
        Pump(50);
    }

    static void Until(Func<bool> done)
    {
        var limit = DateTime.UtcNow.AddSeconds(8);
        do { Pump(30); if (done()) { Pump(60); return; } } while (DateTime.UtcNow < limit);
        throw new TimeoutException("화면 상태가 바뀌지 않음");
    }

    static void Pump(int milliseconds)
    {
        var frame = new DispatcherFrame();
        var timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(milliseconds) };
        timer.Tick += (s, e) => { timer.Stop(); frame.Continue = false; };
        timer.Start();
        Dispatcher.PushFrame(frame);
    }

    static void Shot(Window window, string name)
    {
        if (shots == null) return;
        Directory.CreateDirectory(shots);
        var root = (FrameworkElement)VisualTreeHelper.GetChild(window, 0);
        var image = new RenderTargetBitmap((int)(root.ActualWidth * 1.5), (int)(root.ActualHeight * 1.5), 144, 144, PixelFormats.Pbgra32);
        var visual = new DrawingVisual();
        using (var draw = visual.RenderOpen())
        {
            var area = new Rect(0, 0, root.ActualWidth, root.ActualHeight);
            draw.DrawRectangle(window.Background, null, area);
            draw.DrawRectangle(new VisualBrush(root) { Stretch = Stretch.None, ViewboxUnits = BrushMappingMode.Absolute, Viewbox = area }, null, area);
        }
        image.Render(visual);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(image));
        using (var file = File.Create(Path.Combine(shots, name + ".png"))) encoder.Save(file);
    }
}
