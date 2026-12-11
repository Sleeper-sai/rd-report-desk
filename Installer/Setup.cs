using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("RD Report PDF Setup")]
[assembly: AssemblyDescription("Single-file installer for the RD Report PDF Excel add-in")]
[assembly: AssemblyProduct("RD Report PDF")]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]
[assembly: AssemblyInformationalVersion("1.1.0")]

internal static class Setup
{
    private const string Title = "RD Report PDF v1.1.0 Setup";
    private const string PayloadName = "RDReportInstaller.zip";

    [STAThread]
    private static int Main()
    {
        Application.EnableVisualStyles();
        try
        {
            while (ExcelIsRunning())
            {
                if (MessageBox.Show("Save your work and close Excel before installing RD Report PDF.",
                        Title, MessageBoxButtons.RetryCancel, MessageBoxIcon.Information) != DialogResult.Retry)
                    return 1602;
            }

            using (var gate = new Mutex(false, @"Local\RDReportPdf.Setup.v1.1.0"))
            {
                bool held;
                try { held = gate.WaitOne(0); }
                catch (AbandonedMutexException) { held = true; }
                if (!held)
                    throw new InvalidOperationException("Another RD Report PDF installer is already running.");

                try
                {
                    string cache = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "RD Report PDF", "Installer Cache", "v1.1.0");
                    if (cache.Length == 0 || !Path.IsPathRooted(cache))
                        throw new IOException("Windows did not provide a local installer cache folder.");
                    PreparePayload(cache);
                    using (var installer = Process.Start(new ProcessStartInfo
                    {
                        FileName = Path.Combine(cache, "setup.exe"),
                        WorkingDirectory = cache,
                        UseShellExecute = true
                    }))
                    {
                        if (installer == null) throw new InvalidOperationException("Windows did not start the add-in installer.");
                        installer.WaitForExit();
                        return installer.ExitCode;
                    }
                }
                finally { gate.ReleaseMutex(); }
            }
        }
        catch (Exception error)
        {
            MessageBox.Show(error.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    private static bool ExcelIsRunning()
    {
        int session;
        using (var current = Process.GetCurrentProcess()) session = current.SessionId;
        var processes = Process.GetProcessesByName("EXCEL");
        try
        {
            foreach (var process in processes)
            {
                try { if (!process.HasExited && process.SessionId == session) return true; }
                catch (InvalidOperationException) { /* Excel closed while being checked. */ }
            }
            return false;
        }
        finally
        {
            foreach (var process in processes) process.Dispose();
        }
    }

    private static void PreparePayload(string destination)
    {
        using (var embedded = typeof(Setup).Assembly.GetManifestResourceStream(PayloadName))
        using (var archive = new ZipArchive(embedded, ZipArchiveMode.Read))
        {
            if (Directory.Exists(destination))
            {
                VerifyPayload(archive, destination);
                return;
            }

            string parent = Path.GetDirectoryName(destination);
            Directory.CreateDirectory(parent);
            string stage = Path.Combine(parent, ".setup-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(stage);
            try
            {
                foreach (var entry in archive.Entries)
                {
                    if (entry.Name.Length == 0) continue;
                    string path = PackagePath(stage, entry.FullName);
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    entry.ExtractToFile(path);
                }
                VerifyPayload(archive, stage);
                Directory.Move(stage, destination);
            }
            finally
            {
                if (Directory.Exists(stage)) Directory.Delete(stage, recursive: true);
            }
        }
    }

    private static void VerifyPayload(ZipArchive archive, string folder)
    {
        if ((File.GetAttributes(folder) & FileAttributes.ReparsePoint) != 0)
            throw new IOException("The installer cache points to another folder.");
        if (archive.GetEntry("setup.exe") == null || archive.GetEntry("RdReportVsto.vsto") == null)
            throw new InvalidDataException("The installer package is incomplete.");
        using (var sha = SHA256.Create())
        {
            foreach (var entry in archive.Entries)
            {
                if (entry.Name.Length == 0) continue;
                string path = PackagePath(folder, entry.FullName);
                if (!File.Exists(path) || (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("The installer cache is incomplete. The add-in installer was not started.");
                for (var directory = new FileInfo(path).Directory; directory != null &&
                    !string.Equals(directory.FullName, folder, StringComparison.OrdinalIgnoreCase); directory = directory.Parent)
                {
                    if ((directory.Attributes & FileAttributes.ReparsePoint) != 0)
                        throw new IOException("The installer cache contains a linked folder.");
                }
                using (var expected = entry.Open())
                using (var actual = File.OpenRead(path))
                {
                    if (Convert.ToBase64String(sha.ComputeHash(expected)) != Convert.ToBase64String(sha.ComputeHash(actual)))
                        throw new IOException("The installer cache failed its integrity check. The add-in installer was not started.");
                }
            }
        }
    }

    private static string PackagePath(string folder, string name)
    {
        string root = Path.GetFullPath(folder).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        string path = Path.GetFullPath(Path.Combine(root, name.Replace('/', Path.DirectorySeparatorChar)));
        if (!path.StartsWith(root, StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("The installer contains an invalid file path.");
        return path;
    }
}
