using Newtonsoft.Json.Linq;
using System;
using System.Globalization;
using System.IO;
using System.Collections.Concurrent;

namespace alxnbl.OneNoteMdExporter.Infrastructure
{
    public static class Localizer
    {
        private static readonly ConcurrentDictionary<string, JObject> translations = new();

        private static JObject Load(string lang) => translations.GetOrAdd(lang, key =>
        {
            var path = Path.Combine(AppContext.BaseDirectory, "Resources", $"trad.{key}.json");
            return File.Exists(path) ? JObject.Parse(File.ReadAllText(path)) : new JObject();
        });

        public static string GetString(string code)
        {
            var lang = CultureInfo.CurrentCulture.TwoLetterISOLanguageName;
            return Load(lang)[code]?.ToString() ?? Load("en")[code]?.ToString()
                ?? throw new InvalidOperationException($"Missing translation for code {code}");
        }
    }
}
