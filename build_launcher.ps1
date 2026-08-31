# build_launcher.ps1
# Builds COSA.exe, a thin launcher that runs cosa.ps1 sitting beside it.
# Double-clicking a .ps1 does not run it, so the release ships this shim.

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path

$src = @'
using System;
using System.Diagnostics;
using System.IO;

class Program
{
    static int Fail(string message)
    {
        Console.ForegroundColor = ConsoleColor.Red;
        Console.Error.WriteLine(message);
        Console.ResetColor();
        Console.Error.WriteLine();
        Console.Error.WriteLine("Press any key to close...");
        try { Console.ReadKey(true); } catch { }
        return 2;
    }

    static int Main(string[] args)
    {
        try
        {
            var root = AppDomain.CurrentDomain.BaseDirectory;
            var ps1 = Path.Combine(root, "cosa.ps1");

            if (!File.Exists(ps1))
                return Fail("cosa.ps1 is missing. Extract the whole COSA folder, not just the EXE.");

            // cosa.ps1 dot-sources these; a partial extract is a common mistake.
            var lib = Path.Combine(root, "lib");
            if (!Directory.Exists(lib))
                return Fail("The 'lib' folder is missing. Extract the whole COSA folder, keeping lib\\ beside COSA.exe.");

            var catalog = Path.Combine(root, "catalog", "apps.json");
            if (!File.Exists(catalog))
                return Fail("catalog\\apps.json is missing. Extract the whole COSA folder.");

            var psi = new ProcessStartInfo();
            psi.FileName = "powershell.exe";

            var quoted = "";
            if (args != null)
            {
                foreach (var a in args)
                {
                    // Re-quote anything containing a space so it survives the hop.
                    quoted += a.IndexOf(' ') >= 0 ? " \"" + a.Replace("\"", "\\\"") + "\"" : " " + a;
                }
            }

            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File \"" + ps1 + "\"" + quoted;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = false;
            psi.WorkingDirectory = root;

            using (var p = Process.Start(psi))
            {
                p.WaitForExit();
                return p.ExitCode;
            }
        }
        catch (Exception ex)
        {
            return Fail(ex.Message);
        }
    }
}
'@

$outExe = Join-Path $root "COSA.exe"
Add-Type -TypeDefinition $src -Language CSharp -OutputAssembly $outExe -OutputType ConsoleApplication
Write-Host ("Built: " + $outExe) -ForegroundColor Green
