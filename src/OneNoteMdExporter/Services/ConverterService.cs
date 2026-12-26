using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Text.RegularExpressions;
using System.Web;
using System.Linq;
using System.Threading.Tasks;

namespace alxnbl.OneNoteMdExporter.Services
{
    public static class ConverterService
    {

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

            var pandocPath = Path.Combine(AppContext.BaseDirectory, "pandoc", "pandoc.exe");
            if (!File.Exists(pandocPath)) pandocPath = OperatingSystem.IsWindows() ? "pandoc.exe" : "pandoc";
            var mdFilePath = Path.Combine(tmpDir, "page.md");
 
            var arguments = $"\"{Path.GetFullPath(inputFilePath)}\" " +
                            $"--to={AppSettings.PanDocMarkdownFormat} " +
                            $"-o \"{Path.GetFullPath(mdFilePath)}\" " +
                            $"--wrap=none " + // Mandatory to avoid random quote block to be added to markdown
                            $"--extract-media=\"{tmpDir}\"";

            var startInfo = new ProcessStartInfo
            {
                FileName = pandocPath,
                Arguments = arguments,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };

            Log.Debug($"{page.Id} : Start Pandoc");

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

                if (exeProcess.ExitCode == 0)
                {
                    Log.Debug($"{page.Id} : Pandoc success");
                    if (!string.IsNullOrWhiteSpace(standardError)) page.Warn($"Pandoc: {standardError.Trim()}");


                    if (AppSettings.Debug)
                        Log.Debug($"Pandoc output: {standardOutput}");

                    File.Delete(inputFilePath);

                    var mdFileContent = File.ReadAllText(mdFilePath);

                    return mdFileContent;
                }
                else
                {
                    Log.Error($"{page.Id} : Pandoc error");
                    Log.Error("Pandoc error output: {0}", standardError);

                    throw new Exception("Error during PanDoc execution");
                }
            }
            catch (System.ComponentModel.Win32Exception)
            {
                throw new Exception(@"pandoc.exe not found in \pandoc\ subfolder. Have you unzip the pandoc archive ?");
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

        internal static string OutsideCode(string markdown, Func<string, string> transform)
        {
            var output = new System.Text.StringBuilder();
            var start = 0;
            foreach (Match block in Regex.Matches(markdown, @"(?ms)^ {0,3}(?<fence>`{3,}|~{3,})[^\n]*\n.*?(?:^ {0,3}\k<fence>[ \t]*\r?$|\z)|(?<ticks>`+)[^\r\n]*?\k<ticks>"))
            {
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
            return mdFileContent.Replace("«☐»", "- [ ] ").Replace("«☑»", "- [x] ");
           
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
        {
            // Max 2 consecutive linebreaks
            var pageTxtModified = Regex.Replace(pageTxt, @"((\n[ \t]*\n+)|(\r[ \t]*\r+)|(\r\n[ \t]*(\r\n)+))",
                Environment.NewLine + Environment.NewLine, RegexOptions.Multiline);

            return pageTxtModified;
        }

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
