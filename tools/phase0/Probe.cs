using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using Microsoft.Win32;

class Probe
{
    [DllImport("ole32.dll", PreserveSig = false)]
    static extern void GetRunningObjectTable(int reserved, out IRunningObjectTable table);
    [DllImport("ole32.dll", PreserveSig = false)]
    static extern void CreateBindCtx(int reserved, out IBindCtx context);

    // 실행 중인 한글을 새로 만들지 않고 찾는다. 다른 항목에는 문서 경로가 있을 수 있어 이름을 출력하지 않는다.
    static int ProbeRunningHwp()
    {
        IRunningObjectTable table;
        IBindCtx context;
        IEnumMoniker items;
        GetRunningObjectTable(0, out table);
        CreateBindCtx(0, out context);
        table.EnumRunning(out items);
        var item = new IMoniker[1];
        int found = 0;
        while (items.Next(1, item, IntPtr.Zero) == 0)
        {
            string name;
            item[0].GetDisplayName(context, null, out name);
            if (name == null || !name.StartsWith("!HwpObject", StringComparison.OrdinalIgnoreCase)) continue;
            found++;
            Console.Write("running " + name + " ");
            try
            {
                object running;
                Marshal.ThrowExceptionForHR(table.GetObject(item[0], out running));
                dynamic app = running;
                int list = 0, para = 0, pos = 0;
                app.GetPos(ref list, ref para, ref pos);
                Console.WriteLine("cursor=" + list + "/" + para + "/" + pos);
            }
            catch (Exception e) { Console.WriteLine("unverified " + e.GetType().Name); }
        }
        return found;
    }

    [STAThread]
    static int Main(string[] args)
    {
        if (args.Length == 1 && args[0] == "self-test") return Api.Test();
        if (Environment.OSVersion.Platform != PlatformID.Win32NT)
        {
            Console.WriteLine("Windows required for live checks.");
            return 2;
        }
        if (args.Length == 1 && args[0] == "api") return Api.Run();
        if (args.Length != 0) return 2;

        int release = Convert.ToInt32(Registry.GetValue(
            @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", "Release", 0));
        Console.WriteLine(".NET 4.8+ " + (release >= 528040));
        foreach (var view in new[] { RegistryView.Registry32, RegistryView.Registry64 })
        {
            if (!Environment.Is64BitOperatingSystem && view == RegistryView.Registry64) continue;
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
            using (var key = root.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4R"))
                Console.WriteLine(view + " VSTO v4R Install=" +
                    (key == null ? "unknown" : key.GetValue("Install", "unknown")));
        }
        foreach (string id in new[] { "Word.Application", "Excel.Application",
                                      "PowerPoint.Application", "HWPFrame.HwpObject" })
        {
            Console.Write(id + " ");
            try
            {
                if (Type.GetTypeFromProgID(id) == null)
                {
                    Console.WriteLine("registration not found");
                    continue;
                }
                Console.Write("registered ");
                if (id == "HWPFrame.HwpObject")
                {
                    Console.WriteLine();
                    if (ProbeRunningHwp() == 0) Console.WriteLine("unverified: no running HwpObject entry");
                    continue;
                }
                dynamic app = Marshal.GetActiveObject(id);
                Console.Write("version=" + app.Version + " ");
                switch (id)
                {
                    case "Word.Application":
                        Console.WriteLine("characters=" + app.Selection.Range.Characters.Count);
                        break;
                    case "Excel.Application":
                        Console.WriteLine("cells=" + app.Selection.CountLarge);
                        break;
                    case "PowerPoint.Application":
                        Console.WriteLine("characters=" + app.ActiveWindow.Selection.TextRange.Length);
                        break;
                }
            }
            catch (Exception e) { Console.WriteLine("unverified " + e.GetType().Name); }
        }
        return 0;
    }
}
