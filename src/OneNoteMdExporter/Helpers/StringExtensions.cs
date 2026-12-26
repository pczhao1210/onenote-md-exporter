using System;
using System.IO;
using System.Text.RegularExpressions;

namespace alxnbl.OneNoteMdExporter.Helpers
{
    public static class StringExtensions
    {
        public static string RemoveInvalidFileNameChars(this string filename)
            => Regex.Replace(filename ?? "", @"[<>:""/\\|?*\x00-\x1f]", "");

        public static string SafeName(this string title, int limit, string fallback)
        {
            var name = title.RemoveInvalidFileNameChars().Trim().Trim(' ', '.').Left(limit).TrimEnd(' ', '.');
            if (name.Length == 0) return fallback;
            if (Regex.IsMatch(name, @"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)", RegexOptions.IgnoreCase))
                name = ("_" + name).Left(limit);
            return name;
        }

        public static string AddPrefixLevel(this string label, int level)
        {
            var prefix = "";
            for (int i = 1; i < level; i++) prefix += "---";
            return prefix + (!string.IsNullOrEmpty(prefix) ? " " : "") + label;
        }

        /// <summary>
        /// Remove space character that is not supported for md references
        /// </summary>
        /// <param name="reference"></param>
        /// <returns></returns>
        public static string RemoveMdReferenceInvalidChars(this string reference)
            => reference?.Replace(" ", "_");

        public static string Left(this string input, int length)
        {
            if (input.Length <= length) return input;
            if (length > 0 && char.IsHighSurrogate(input[length - 1])) length--;
            return input[..length];
        }
        
    }
}
