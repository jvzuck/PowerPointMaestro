namespace Loupedeck.PowerPointBuilderPlugin
{
    using System;
    using System.Diagnostics;
    using System.Text;

    // Runs AppleScript on the Mac by handing it to /usr/bin/osascript.
    // The first time, macOS asks whether Logi Plugin Service may control Microsoft PowerPoint;
    // allow it (System Settings > Privacy & Security > Automation lets you change it later).
    // Every failure is written to ~/Library/Logs/PowerPointBuilder.log (newest at the end) with
    // PowerPoint's full error message and the script that caused it - send that file when reporting a problem.
    internal static class AppleScript
    {
        private const Int32 TimeoutMilliseconds = 5000;
        private const Int64 MaxLogBytes = 1_000_000;
        private static readonly Object LogGate = new Object();

        public static String LogPath =>
            System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Library", "Logs", "PowerPointBuilder.log");

        private static void LogFailure(String script, String error)
        {
            try
            {
                lock (LogGate)
                {
                    var info = new System.IO.FileInfo(LogPath);
                    if (info.Exists && info.Length > MaxLogBytes)
                    {
                        info.Delete(); // start over rather than grow forever
                    }

                    System.IO.Directory.CreateDirectory(info.DirectoryName);
                    System.IO.File.AppendAllText(LogPath,
                        $"==== {DateTime.Now:yyyy-MM-dd HH:mm:ss}\nERROR: {error}\nSCRIPT:\n{script}\n\n");
                }
            }
            catch (Exception)
            {
                // Logging must never break a command.
            }
        }

        // Runs the script. Returns its result as text (trimmed), or null if it failed.
        // error gets osascript's message when it fails (e.g. "Not authorized to send Apple events").
        public static String Run(String script, out String error, Int32 timeoutMs = TimeoutMilliseconds)
        {
            error = null;
            var start = new ProcessStartInfo("/usr/bin/osascript", "-")
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
            };

            try
            {
                using (var process = Process.Start(start))
                {
                    process.StandardInput.Write(script);
                    process.StandardInput.Close();

                    var output = process.StandardOutput.ReadToEndAsync();
                    var stderr = process.StandardError.ReadToEndAsync();
                    if (!process.WaitForExit(timeoutMs))
                    {
                        try
                        {
                            process.Kill();
                        }
                        catch (Exception)
                        {
                        }

                        error = "PowerPoint didn't answer";
                        LogFailure(script, error);
                        return null;
                    }

                    if (process.ExitCode != 0)
                    {
                        error = stderr.Result.Trim();
                        LogFailure(script, error);
                        return null;
                    }

                    return output.Result.Trim();
                }
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return null;
            }
        }

        // Wraps statements in a "tell PowerPoint" block.
        public static String TellPowerPoint(String body) =>
            "tell application \"Microsoft PowerPoint\"\n" + body + "\nend tell";
    }
}
