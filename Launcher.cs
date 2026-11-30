using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

internal static class Launcher
{
    [STAThread]
    private static void Main(string[] args)
    {
        try
        {
            string appDirectory = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "WRP-text");
            Directory.CreateDirectory(appDirectory);

            string scriptPath = Path.Combine(appDirectory, "WRP-text.ps1");
            CopyEmbeddedResource("WRPTextScript", scriptPath);
            CopyEmbeddedResource("WRPTextIcon", Path.Combine(appDirectory, "WRP-text.ico"));

            string powershell = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Windows),
                "System32", "WindowsPowerShell", "v1.0", "powershell.exe");
            if (!File.Exists(powershell))
                throw new FileNotFoundException("Windows PowerShell 5.1 was not found.", powershell);

            string commandLine = "-NoProfile -STA -ExecutionPolicy Bypass -File " + Quote(scriptPath);
            foreach (string arg in args)
                commandLine += " " + Quote(arg);

            ProcessStartInfo startInfo = new ProcessStartInfo();
            startInfo.FileName = powershell;
            startInfo.Arguments = commandLine;
            startInfo.UseShellExecute = false;
            startInfo.CreateNoWindow = true;
            startInfo.WindowStyle = ProcessWindowStyle.Hidden;
            Process.Start(startInfo);
        }
        catch (Exception exception)
        {
            MessageBox.Show(
                "WRP-text could not start.\r\n\r\n" + exception.Message,
                "WRP-text",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private static string Quote(string value)
    {
        return "\"" + value.Replace("\"", "\\\"") + "\"";
    }

    private static void CopyEmbeddedResource(string resourceName, string destinationPath)
    {
        using (Stream source = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
        {
            if (source == null)
                throw new InvalidOperationException("An embedded WRP-text resource is missing: " + resourceName);

            using (FileStream destination = File.Create(destinationPath))
                source.CopyTo(destination);
        }
    }
}
