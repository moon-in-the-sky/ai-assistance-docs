using System;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;
using OfficeAI.WordAddIn;

/// <summary>
/// 추가 기능을 현재 사용자의 폴더에 복사하고 Word에 등록한다. 관리자 권한이 필요 없고 다른 사용자에게는 영향을 주지 않는다.
/// /install, /uninstall을 주면 묻지 않고 실행한다.
/// </summary>
static class Program
{
    const string Title = "AI 문서 도우미 설치";
    const string AddInKey = @"Software\Microsoft\Office\Word\Addins\" + ComIds.AddIn;
    static readonly string[] Files = { "OfficeAI.Core.dll", "OfficeAI.UI.dll", "OfficeAI.Word.dll" };
    static readonly string Source = AppDomain.CurrentDomain.BaseDirectory;
    static readonly string Target = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeAI");

    [STAThread]
    static int Main(string[] args)
    {
        bool quiet = args.Length > 0;
        try
        {
            bool remove = quiet && args[0] == "/uninstall";
            if (!quiet)
            {
                bool installed;
                using (var key = Registry.CurrentUser.OpenSubKey(AddInKey)) installed = key != null;
                var answer = installed
                    ? MessageBox.Show("이미 설치돼 있습니다.\n\n예: 이 버전으로 다시 설치\n아니요: 제거", Title, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question)
                    : MessageBox.Show("Word에 AI 문서 도우미를 설치할까요?", Title, MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (answer == DialogResult.Cancel) return 0;
                remove = answer == DialogResult.No;
            }
            if (remove) Uninstall();
            else Install();
            if (!quiet) MessageBox.Show(Result(remove), Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return 0;
        }
        catch (Exception e)
        {
            var message = e is FileNotFoundException ? e.Message
                : e is IOException || e is UnauthorizedAccessException ? "파일을 바꿀 수 없습니다. Word를 모두 닫고 다시 실행하세요."
                : "설치하지 못했습니다: " + e.GetType().Name;
            if (quiet) Console.Error.WriteLine(message);
            else MessageBox.Show(message, Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return 1;
        }
    }

    static string Result(bool removed)
    {
        if (removed) return "제거했습니다. 저장한 API 키는 Windows 자격 증명 관리자에 남아 있습니다.";
        return File.Exists(Path.Combine(Target, "settings.json"))
            ? "설치했습니다. Word를 열어 ‘AI 도우미’ 탭을 확인하세요."
            : "설치했지만 설정 파일이 없습니다. 관리자에게 받은 settings.json을 아래 폴더에 넣으세요.\n\n" + Target;
    }

    static void Install()
    {
        foreach (var file in Files)
            if (!File.Exists(Path.Combine(Source, file))) throw new FileNotFoundException(file + " 파일이 설치 프로그램 옆에 없습니다.");
        Directory.CreateDirectory(Target);
        foreach (var file in Files) File.Copy(Path.Combine(Source, file), Path.Combine(Target, file), true);
        // 설정 파일이 함께 배포됐을 때만 바꾼다.
        var settings = Path.Combine(Source, "settings.json");
        if (File.Exists(settings)) File.Copy(settings, Path.Combine(Target, "settings.json"), true);

        var assembly = Path.Combine(Target, "OfficeAI.Word.dll");
        Register(assembly, ComIds.AddIn, ComIds.AddInGuid, "OfficeAI.WordAddIn.Connect", false);
        Register(assembly, ComIds.Pane, ComIds.PaneGuid, "OfficeAI.WordAddIn.PaneControl", true);
        using (var key = Registry.CurrentUser.CreateSubKey(AddInKey))
        {
            key.SetValue("FriendlyName", "AI 문서 도우미");
            key.SetValue("Description", "선택한 글을 사내 AI로 다듬습니다.");
            key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
        }
    }

    static void Register(string path, string progId, string guid, string type, bool control)
    {
        using (var key = Registry.CurrentUser.CreateSubKey(@"Software\Classes\" + progId + @"\CLSID")) key.SetValue("", "{" + guid + "}");
        var root = @"Software\Classes\CLSID\{" + guid + "}";
        using (var key = Registry.CurrentUser.CreateSubKey(root)) key.SetValue("", type);
        using (var key = Registry.CurrentUser.CreateSubKey(root + @"\ProgId")) key.SetValue("", progId);
        if (control) Registry.CurrentUser.CreateSubKey(root + @"\Control").Close();
        using (var key = Registry.CurrentUser.CreateSubKey(root + @"\InprocServer32"))
        {
            key.SetValue("", Path.Combine(Environment.SystemDirectory, "mscoree.dll"));
            key.SetValue("ThreadingModel", "Both");
            key.SetValue("Class", type);
            key.SetValue("Assembly", AssemblyName.GetAssemblyName(path).FullName);
            key.SetValue("RuntimeVersion", "v4.0.30319");
            key.SetValue("CodeBase", new Uri(path).AbsoluteUri);
        }
    }

    static void Uninstall()
    {
        if (Directory.Exists(Target)) Directory.Delete(Target, true);
        foreach (var name in new[]
        {
            AddInKey, @"Software\Classes\" + ComIds.AddIn, @"Software\Classes\" + ComIds.Pane,
            @"Software\Classes\CLSID\{" + ComIds.AddInGuid + "}", @"Software\Classes\CLSID\{" + ComIds.PaneGuid + "}"
        }) Registry.CurrentUser.DeleteSubKeyTree(name, false);
    }
}
