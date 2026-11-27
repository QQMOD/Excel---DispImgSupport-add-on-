using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace DispImgSupport
{
    /// <summary>
    /// Extracts WPS Office embedded cell images (xl/cellimages.xml + xl/_rels/cellimages.xml.rels + xl/media/*)
    /// directly from an .xlsx/.xlsm archive without modifying the source file.
    /// </summary>
    public static class DispImgExtractor
    {
        private static readonly object CacheLock = new object();
        private static readonly Dictionary<string, WorkbookImageCache> Cache =
            new Dictionary<string, WorkbookImageCache>(StringComparer.OrdinalIgnoreCase);

        private static readonly Regex FormulaIdRegex = new Regex(
            @"(?:_xlfn\.)?DISPIMG\s*\(\s*""([^""]+)""",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private class WorkbookImageCache
        {
            public DateTime LastWriteUtc;
            public string TempDir;
            public Dictionary<string, string> IdToTempFile =
                new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            public bool HasCellImages;
        }

        /// <summary>
        /// Parses the image ID (e.g. "ID_16357BA3B9B242EAAF6161914D65055A") from a DISPIMG formula string.
        /// </summary>
        public static string ExtractImageIdFromFormula(string formula)
        {
            if (string.IsNullOrEmpty(formula))
                return null;

            Match match = FormulaIdRegex.Match(formula);
            return match.Success ? match.Groups[1].Value.Trim() : null;
        }

        /// <summary>
        /// Quick check to see whether a saved .xlsx/.xlsm file contains WPS cellimages.xml.
        /// </summary>
        public static bool WorkbookHasCellImages(string workbookPath)
        {
            if (string.IsNullOrEmpty(workbookPath) || !File.Exists(workbookPath))
                return false;

            try
            {
                WorkbookImageCache entry = GetOrBuildCache(workbookPath);
                return entry != null && entry.HasCellImages && entry.IdToTempFile.Count > 0;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Returns the local temp image file path for a given workbook and WPS image ID, or null if not found.
        /// </summary>
        public static string GetImageFile(string workbookPath, string imageId)
        {
            if (string.IsNullOrEmpty(workbookPath) || string.IsNullOrEmpty(imageId))
                return null;

            if (!File.Exists(workbookPath))
                return null;

            WorkbookImageCache entry = GetOrBuildCache(workbookPath);
            if (entry == null)
                return null;

            string path;
            if (entry.IdToTempFile.TryGetValue(imageId.Trim(), out path) && File.Exists(path))
                return path;

            return null;
        }

        /// <summary>
        /// Forces re-reading of a workbook's zip archive on next access.
        /// </summary>
        public static void InvalidateWorkbook(string workbookPath)
        {
            if (string.IsNullOrEmpty(workbookPath))
                return;

            lock (CacheLock)
            {
                Cache.Remove(workbookPath);
            }
        }

        private static WorkbookImageCache GetOrBuildCache(string workbookPath)
        {
            DateTime lastWrite = File.GetLastWriteTimeUtc(workbookPath);

            lock (CacheLock)
            {
                WorkbookImageCache existing;
                if (Cache.TryGetValue(workbookPath, out existing) && existing.LastWriteUtc == lastWrite)
                {
                    // Verify temp dir still exists
                    if (!existing.HasCellImages || Directory.Exists(existing.TempDir))
                        return existing;
                }
            }

            WorkbookImageCache built = BuildCacheFromZip(workbookPath, lastWrite);

            lock (CacheLock)
            {
                Cache[workbookPath] = built;
            }

            return built;
        }

        private static WorkbookImageCache BuildCacheFromZip(string workbookPath, DateTime lastWrite)
        {
            var result = new WorkbookImageCache
            {
                LastWriteUtc = lastWrite,
                HasCellImages = false
            };

            string hash = ComputeShortHash(workbookPath + "|" + lastWrite.Ticks);
            string tempDir = Path.Combine(Path.GetTempPath(), "DispImgSupport", hash);
            result.TempDir = tempDir;

            using (var fs = new FileStream(workbookPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var archive = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false))
            {
                ZipArchiveEntry cellImagesEntry = FindEntry(archive, "xl/cellimages.xml");
                ZipArchiveEntry relsEntry = FindEntry(archive, "xl/_rels/cellimages.xml.rels");

                if (cellImagesEntry == null || relsEntry == null)
                    return result;

                result.HasCellImages = true;

                // 1. Parse relationships: rId -> normalized zip path (e.g. xl/media/image1.png)
                var ridToTarget = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                using (Stream relsStream = relsEntry.Open())
                {
                    XDocument relsDoc = XDocument.Load(relsStream);
                    foreach (XElement rel in relsDoc.Descendants().Where(e => e.Name.LocalName == "Relationship"))
                    {
                        string id = (string)rel.Attribute("Id");
                        string target = (string)rel.Attribute("Target");
                        if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                        {
                            ridToTarget[id] = NormalizeMediaTarget(target);
                        }
                    }
                }

                // 2. Parse cellimages.xml: ID_... -> rId
                var idToMediaPath = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                using (Stream ciStream = cellImagesEntry.Open())
                {
                    XDocument ciDoc = XDocument.Load(ciStream);
                    foreach (XElement pic in ciDoc.Descendants().Where(e =>
                        e.Name.LocalName == "cellImage" || e.Name.LocalName == "pic"))
                    {
                        XElement cNvPr = pic.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr");
                        XElement blip = pic.Descendants().FirstOrDefault(e => e.Name.LocalName == "blip");
                        if (cNvPr == null || blip == null)
                            continue;

                        string imgId = (string)cNvPr.Attribute("name");
                        XAttribute embedAttr = blip.Attributes().FirstOrDefault(a => a.Name.LocalName == "embed");
                        string rId = embedAttr != null ? embedAttr.Value : null;

                        if (!string.IsNullOrEmpty(imgId) && !string.IsNullOrEmpty(rId))
                        {
                            string mediaPath;
                            if (ridToTarget.TryGetValue(rId, out mediaPath))
                            {
                                idToMediaPath[imgId.Trim()] = mediaPath;
                            }
                        }
                    }
                }

                if (idToMediaPath.Count == 0)
                    return result;

                Directory.CreateDirectory(tempDir);

                // 3. Extract referenced media files to temp folder
                foreach (KeyValuePair<string, string> kvp in idToMediaPath)
                {
                    ZipArchiveEntry mediaEntry = FindEntry(archive, kvp.Value);
                    if (mediaEntry == null)
                        continue;

                    string ext = Path.GetExtension(mediaEntry.FullName);
                    if (string.IsNullOrEmpty(ext))
                        ext = ".png";

                    string safeName = SanitizeFileName(kvp.Key) + ext;
                    string outPath = Path.Combine(tempDir, safeName);

                    if (!File.Exists(outPath))
                    {
                        using (Stream src = mediaEntry.Open())
                        using (var dst = new FileStream(outPath, FileMode.Create, FileAccess.Write, FileShare.Read))
                        {
                            src.CopyTo(dst);
                        }
                    }

                    result.IdToTempFile[kvp.Key] = outPath;
                }
            }

            return result;
        }

        private static ZipArchiveEntry FindEntry(ZipArchive archive, string normalizedPath)
        {
            string target = normalizedPath.Replace('\\', '/').TrimStart('/');
            return archive.Entries.FirstOrDefault(e =>
                string.Equals(e.FullName.Replace('\\', '/').TrimStart('/'), target, StringComparison.OrdinalIgnoreCase));
        }

        private static string NormalizeMediaTarget(string target)
        {
            string clean = target.Replace('\\', '/').Trim();
            while (clean.StartsWith("../", StringComparison.Ordinal))
                clean = clean.Substring(3);
            clean = clean.TrimStart('/');

            if (!clean.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
                clean = "xl/" + clean;

            return clean;
        }

        private static string SanitizeFileName(string name)
        {
            var sb = new StringBuilder(name.Length);
            foreach (char c in name)
            {
                if (char.IsLetterOrDigit(c) || c == '_' || c == '-')
                    sb.Append(c);
                else
                    sb.Append('_');
            }
            return sb.ToString();
        }

        private static string ComputeShortHash(string input)
        {
            using (var sha = SHA256.Create())
            {
                byte[] bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(input));
                var sb = new StringBuilder(16);
                for (int i = 0; i < 8; i++)
                    sb.Append(bytes[i].ToString("x2"));
                return sb.ToString();
            }
        }
    }
}
