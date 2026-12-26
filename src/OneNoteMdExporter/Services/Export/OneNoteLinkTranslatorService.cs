using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Collections.Generic;
using System.Net;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    internal sealed class OneNoteLinkTranslatorService
    {
        private readonly Dictionary<string, Page> pages = new(StringComparer.OrdinalIgnoreCase);

        private static string PageId(string url)
            => Regex.Match(Uri.UnescapeDataString(WebUtility.HtmlDecode(url)),
                @"(?:^|[?&#])page-id=\{?([a-z0-9-]+)\}?", RegexOptions.IgnoreCase).Groups[1].Value;

        public void Register(Page page, string hyperlink)
        {
            var id = PageId(hyperlink);
            if (id.Length > 0)
            {
                if (!pages.TryAdd(id, page)) pages[id] = null;
            }
            else Log.Warning("Cannot identify link target for {Title}", page.Title);
        }

        public void Index(IEnumerable<Page> selected)
        {
            if (AppSettings.OneNoteLinksHandling is OneNoteLinksHandlingEnum.KeepOriginal or OneNoteLinksHandlingEnum.Remove)
                return;

            foreach (var page in selected)
            {
                try
                {
                    OneNoteApp.Instance.GetHyperlinkToObject(page.OneNoteId, null, out var url);
                    Register(page, url);
                }
                catch (COMException ex)
                {
                    Log.Warning(ex, "Cannot obtain hyperlink for {Title}", page.Title);
                }
            }
        }

        public string Convert(Page source, string markdown, Func<Page, Page, string, string> render,
            Func<Page, Page, string> htmlTarget)
        {
            if (AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.KeepOriginal) return markdown;

            string Rewrite(Match match)
            {
                var text = match.Groups["text"].Value;
                if (AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.Remove) return text;
                if (pages.TryGetValue(PageId(match.Groups["url"].Value), out var target) && target != null)
                {
                    source.LinkedPages.Add(target);
                    if (match.Value.StartsWith('<'))
                        return $"<a href=\"{WebUtility.HtmlEncode(htmlTarget(source, target))}\">{text}</a>";
                    return render(source, target, text);
                }
                source.Warn($"Unresolved OneNote link: {text}. Original link retained.");
                return match.Value;
            }

            markdown = Regex.Replace(markdown, @"<a\b[^>]*?\bhref\s*=\s*[""'](?<url>onenote:[^""']+)[""'][^>]*>(?<text>.*?)</a>",
                Rewrite, RegexOptions.IgnoreCase | RegexOptions.Singleline);
            return Regex.Replace(markdown, @"\[(?<text>(?:\\.|[^\]\\])*)\]\(<?(?<url>onenote:(?:[^()\r\n]|\([^()]*\))+?)>?\)",
                Rewrite, RegexOptions.IgnoreCase);
        }
    }
}
