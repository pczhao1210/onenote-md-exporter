using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    // Cache only Pandoc intermediates, never output paths, assigned IDs or rewritten links.
    internal sealed class PageCheckpoint
    {
        private readonly string archive;
        private readonly string directory;

        public PageCheckpoint(Page page, string xml, bool html)
        {
            directory = Path.Combine(page.GetNotebook().TempFolder, "pandoc");
            var settings = $"{typeof(PageCheckpoint).Module.ModuleVersionId}:{AppSettings.PanDocMarkdownFormat}:" +
                $"{AppSettings.DisablePageXmlPreProcessing}:{AppSettings.IndentingStyle}:{html}:{page.OneNoteId}:";
            using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            hash.AppendData(Encoding.UTF8.GetBytes(settings));
            hash.AppendData(System.Runtime.InteropServices.MemoryMarshal.AsBytes(xml.AsSpan()));
            var key = Convert.ToHexString(hash.GetHashAndReset());
            archive = Path.Combine(AppSettings.CheckpointDirectory, key + ".zip");
        }

        private static string Digest(string file)
        {
            using var stream = File.OpenRead(file);
            return Convert.ToHexString(SHA256.HashData(stream));
        }

        public bool TryRestore()
        {
            if (!File.Exists(archive)) return false;
            try
            {
                if (File.ReadAllText(archive + ".sha256") != Digest(archive))
                    throw new InvalidDataException("Checkpoint checksum mismatch.");
                if (Directory.Exists(directory)) Directory.Delete(directory, true);
                ZipFile.ExtractToDirectory(archive, directory);
                if (!File.Exists(Path.Combine(directory, "page.md")))
                    throw new InvalidDataException("No Markdown in checkpoint.");
                return true;
            }
            catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException)
            {
                Log.Warning(ex, "Ignoring invalid checkpoint {Path}; converting again", archive);
                return false;
            }
        }

        public void Save(Page page)
        {
            var staging = archive + "." + Guid.NewGuid().ToString("N");
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(archive));
                ZipFile.CreateFromDirectory(directory, staging, CompressionLevel.Fastest, false);
                var digest = Digest(staging);
                File.Move(staging, archive, true);
                File.WriteAllText(archive + ".sha256", digest);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                page.Warn($"Cannot save checkpoint: {ex.Message}");
            }
        }
    }
}
