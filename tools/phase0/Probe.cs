using System;
using System.Runtime.InteropServices;
using Microsoft.Win32;

class Probe
{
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
                    default:
                        int list = 0, para = 0, pos = 0;
                        app.GetPos(ref list, ref para, ref pos);
                        Console.WriteLine("cursor=" + list + "/" + para + "/" + pos);
                        break;
                }
            }
            catch (Exception e) { Console.WriteLine("unverified " + e.GetType().Name); }
        }
        return 0;
    }
}
