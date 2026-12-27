using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Diagnostics;
using System.IO;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace alxnbl.OneNoteMdExporter.Services
{
    public static class ConverterService
    {
        private static readonly Lazy<string> Gfm = new(() =>
            RunPandoc(null, AppContext.BaseDirectory, "--list-extensions=gfm").Contains("tex_math_gfm")
                ? "gfm-tex_math_gfm+tex_math_dollars" : "gfm");

        internal static string MarkdownFormat => AppSettings.PanDocMarkdownFormat == "gfm"
            ? Gfm.Value : AppSettings.PanDocMarkdownFormat;

        internal static string PandocPath()
        {
            var executable = OperatingSystem.IsWindows() ? "pandoc.exe" : "pandoc";
            var bundled = Path.Combine(AppContext.BaseDirectory, "pandoc", executable);
            if (File.Exists(bundled)) return bundled;
            foreach (var directory in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(Path.PathSeparator))
            {
                if (string.IsNullOrWhiteSpace(directory)) continue;
                var candidate = Path.Combine(directory.Trim('"'), executable);
                if (File.Exists(candidate)) return Path.GetFullPath(candidate);
            }
            throw new FileNotFoundException($"Install {executable} in the application's pandoc folder or on PATH.");
        }

        /// <summary>
        /// Convert DocX file into MD using PanDoc
        /// </summary>
        /// <param name="page">OneNote  page to convert</param>
        /// <param name="inputFilePath">docx file exported from OneNote page</param>
        /// <param name="tmpFolderPath">path to the folder container attachments</param>
        public static string ConvertDocxToMd(Page page, string inputFilePath, string tmpFolderPath)
        {
            var tmpDir = Path.Combine(tmpFolderPath, "pandoc");
            if (Directory.Exists(tmpDir))
                Directory.Delete(tmpDir, true);
            Directory.CreateDirectory(tmpDir);

            RunPandoc(page, tmpDir, Path.GetFullPath(inputFilePath), $"--to={MarkdownFormat}",
                "-o", "page.md", "--wrap=none", "--extract-media=.");
            var markdown = File.ReadAllText(Path.Combine(tmpDir, "page.md"));
            File.Delete(inputFilePath);
            return markdown;
        }

        private static string RunPandoc(Page page, string tmpDir, params string[] arguments)
        {
            var startInfo = new ProcessStartInfo
            {
                FileName = PandocPath(),
                WorkingDirectory = tmpDir,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };

            foreach (var argument in arguments) startInfo.ArgumentList.Add(argument);
            Log.Debug("Starting Pandoc for {Id}", page?.Id ?? "format detection");

            try
            {
                using Process exeProcess = Process.Start(startInfo)
                    ?? throw new InvalidOperationException("Unable to start Pandoc.");
                Task<string> standardOutputTask = exeProcess.StandardOutput.ReadToEndAsync();
                Task<string> standardErrorTask = exeProcess.StandardError.ReadToEndAsync();

                var exited = true;
                if (AppSettings.PanDocTimeoutSeconds > 0)
                {
                    var timeoutMilliseconds = (int)Math.Min(
                        int.MaxValue,
                        AppSettings.PanDocTimeoutSeconds * 1000L);
                    exited = exeProcess.WaitForExit(timeoutMilliseconds);
                }
                else
                {
                    exeProcess.WaitForExit();
                }

                if (!exited)
                {
                    try
                    {
                        exeProcess.Kill(true);
                    }
                    catch (InvalidOperationException)
                    {
                        // Process exited between the timeout and termination request.
                    }

                    exeProcess.WaitForExit();
                    throw new TimeoutException(
                        $"Pandoc conversion exceeded the {AppSettings.PanDocTimeoutSeconds}-second timeout.");
                }

                // Ensure redirected asynchronous output has been fully drained.
                exeProcess.WaitForExit();
                var standardOutput = standardOutputTask.GetAwaiter().GetResult();
                var standardError = standardErrorTask.GetAwaiter().GetResult();

                if (exeProcess.ExitCode != 0)
                {
                    Log.Error("Pandoc error output: {Error}", standardError);
                    throw new InvalidDataException($"Pandoc failed with exit code {exeProcess.ExitCode}.");
                }
                if (!string.IsNullOrWhiteSpace(standardError))
                {
                    if (page != null) page.Warn($"Pandoc: {standardError.Trim()}");
                    else Log.Warning("Pandoc: {Warning}", standardError.Trim());
                }
                return standardOutput;
            }
            catch (System.ComponentModel.Win32Exception ex)
            {
                throw new IOException($"Cannot execute Pandoc: {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Apply post-conversion to md file
        /// </summary>
        /// <param name="page">Section page</param>
        /// <param name="mdFileContent"></param>
        public static void PageMdPostConversion(ref string mdFileContent, string title, bool useHtmlStyling = true)
        {
            if (AppSettings.PostProcessingRemoveOneNoteHeader && !string.IsNullOrWhiteSpace(title))
            {
                var header = @"\A" + Regex.Escape(title) +
                    @"[ \t]*(?:\r?\n){1,2}(?=[^\r\n]*\d{4})[^\r\n]+(?:\r?\n){1,2}\d{1,2}:\d{2}(?: [AP]M)?[ \t]*(?:\r?\n|$)";
                mdFileContent = Regex.Replace(mdFileContent, header, "");
            }
            mdFileContent = OutsideCode(mdFileContent, text => ProcessText(text, useHtmlStyling));
        }

        internal const string ImageTag = @"<(?i:img)\b(?:[^>""']|""[^""]*""|'[^']*')*>";
        internal const string MarkdownImage = @"!\[(?<alt>(?:\\.|[^\\\]])*)\]\(\s*(?:<(?<angle>[^>]+)>|(?<plain>(?:\\.|[^\\\s\)])+))(?:\s+(?:""[^""]*""|'[^']*'|\([^)]*\)))?\s*\)";
        internal const string ImageMarkup = ImageTag + "|" + MarkdownImage;

        internal static string OutsideCode(string markdown, Func<string, string> transform)
        {
            var output = new System.Text.StringBuilder();
            var start = 0;
            foreach (Match block in Regex.Matches(markdown, @"(?ms)^ {0,3}(?<fence>`{3,}|~{3,})[^\n]*\n.*?(?:^ {0,3}\k<fence>[ \t]*\r?$|\z)|(?<ticks>`+)[^\r\n]*?\k<ticks>|(?<image>" + ImageMarkup + ")"))
            {
                // A Pandoc alt attribute may contain backticks. Consume the whole tag before looking for code.
                if (block.Groups["image"].Success) continue;
                output.Append(transform(markdown[start..block.Index])).Append(block.Value);
                start = block.Index + block.Length;
            }
            return output.Append(transform(markdown[start..])).ToString();
        }

        private static string ProcessText(string mdFileContent, bool useHtmlStyling)
        {
            if (AppSettings.DeduplicateLinebreaks)
            {
                mdFileContent = DeduplicateLinebreaks(mdFileContent);
            }

            mdFileContent = RemoveHtmlCommentBlocks(mdFileContent);

            mdFileContent = RemoveUTF8NonBreakingSpace(mdFileContent);

            if (AppSettings.PostProcessingRemoveQuotationBlocks)
            {
                mdFileContent = RemoveQuotationBlocks(mdFileContent);
            }

            if (AppSettings.MaxTwoLineBreaksInARow)
            {
                mdFileContent = MaxTwoLineBreaksInARow(mdFileContent);
            }

            if (useHtmlStyling)
                mdFileContent = UnEscapeStylingSpan(mdFileContent);

            mdFileContent = InsertMdHighlight(mdFileContent);

            return InsertMdTodoMarks(mdFileContent);
        }

        private static string InsertMdTodoMarks(string mdFileContent)
        {
            return Regex.Replace(mdFileContent, @"(?m)^([ \t]*(?:>[ \t]*)*)(?:[-+*][ \t]+)?«([☐☑])»[ \t]*",
                m => m.Groups[1].Value + (m.Groups[2].Value == "☑" ? "- [x] " : "- [ ] "))
                .Replace("«☐»", "☐").Replace("«☑»", "☑");
           
        }

        private static string RemoveUTF8NonBreakingSpace(string pageTxt)
            => pageTxt.Replace('\u00a0', ' ');

        private static string RemoveHtmlCommentBlocks(string pageTxt)
        {
            // Pandoc produce <!-- --> tags
            var pageTxtModified = Regex.Replace(pageTxt, @"(\n|\r|\r\n)( )*\<!--( )*--\>( )*", "");

            return pageTxtModified;
        }

        

        private static string DeduplicateLinebreaks(string pageTxt)
        {
            // PanDoc seems to produce 2 linebreaks characters for each linebreak in original DocX file
            // Replace all pair of linebreak by a single linebreak
            var pageTxtModified = Regex.Replace(pageTxt, @"(\n>?\n|\r>?\r|\r\n>?\r\n)", Environment.NewLine);

            return pageTxtModified;
        }

        private static string MaxTwoLineBreaksInARow(string pageTxt)
            => Regex.Replace(pageTxt, @"(\r\n|\n|\r)[ \t]*\1+", "$1$1");

        private static string RemoveQuotationBlocks(string pageTxt)
        {
            string regex = @"(\n|\r|\r\n)>(\n|\r|\r\n)";
            var pageTxtModified = Regex.Replace(pageTxt, regex, delegate (Match match)
            {
                return Environment.NewLine;
            });

            string regex2 = @"(\n|\r|\r\n)>[ ]?";
            pageTxtModified = Regex.Replace(pageTxtModified, regex2, delegate (Match match)
            {
                return Environment.NewLine;
            });


            return pageTxtModified;
        }

        /// <summary>
        /// Replace PanDoc html tags <span class="mark">text</span> by ==text== 
        /// </summary>
        /// <param name="pageTxt"></param>
        /// <returns></returns>
        private static string InsertMdHighlight(string pageTxt)
        {
            // match and replace each span block of a row
            string regex = @"\<span class=\""mark\""\>(?<text>((?!\</span\>).)*)\</span\>"; // https://stackoverflow.com/questions/406230/regular-expression-to-match-a-line-that-doesnt-contain-a-word
            var pageTxtModified = Regex.Replace(pageTxt, regex, delegate (Match match)
            {
                return "==" + (match.Groups["text"]?.Value ?? "") + "==";
            });

            return pageTxtModified;
        }

        private static string UnEscapeStylingSpan(string pageTxt)
        {
            // Unescape the highlighting span tags (after Pandoc conversion)
            string highlightRegex = @"«span\s+style='(\s*[a-zA-Z0-9\s\.\#;:-]*)'»(.*?)«\/span»";
            var pageTxtModified = Regex.Replace(pageTxt, highlightRegex, delegate (Match match)
            {
                return $"<span style='{match.Groups[1]}'>{match.Groups[2]}</span>";
            });

            return pageTxtModified;
        }
    }
}
