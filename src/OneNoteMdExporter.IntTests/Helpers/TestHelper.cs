using System;
using System.Diagnostics;
using System.IO;
using System.Linq;

namespace alxnbl.OneNoteMdExporter.IntTests.Helpers
{
    public static class TestHelper
    {
        public static (string output, int exitCode, string folder) RunExporter(string work, string format, string notebook, string section, string page)
        {
            var startInfo = new ProcessStartInfo
            {
                FileName = Path.Combine(AppContext.BaseDirectory, "OneNoteMdExporter.exe"),
                WorkingDirectory = work,
                ArgumentList = { "-f", format, "-n", notebook, "-s", section, "-p", page, "--no-input" },
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };

            using var process = Process.Start(startInfo);
            var stdout = process.StandardOutput.ReadToEndAsync();
            var stderr = process.StandardError.ReadToEndAsync();
            process.WaitForExit();
            return (stdout.Result + stderr.Result, process.ExitCode,
                Directory.GetDirectories(work, "output", SearchOption.AllDirectories).SingleOrDefault());
        }
    }
}
