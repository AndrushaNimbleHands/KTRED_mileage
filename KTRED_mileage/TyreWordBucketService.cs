using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace KTRED_mileage
{
    public sealed class TyreWordBucketService
    {
        private const int BucketSize = 50;
        private const string ConfigFileName = "tyre_word_buckets.json";

        public sealed class BucketConfig
        {
            public int BaseStart { get; set; }
        }

        public sealed class TyreNumberParts
        {
            public string Prefix { get; set; } = "";
            public int Number { get; set; }
        }

        public sealed class BucketTarget
        {
            public string Prefix { get; set; } = "";
            public string SizeFolder { get; set; } = "";
            public int BucketStart { get; set; }
            public int BucketEnd { get; set; }
            public string PrefixFolder { get; set; } = "";
            public string FilePath { get; set; } = "";
            public string MetaFilePath { get; set; } = "";
            public List<string> RequestedTyres { get; set; } = new();
        }

        public static string NormalizeTyreNumber(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return string.Empty;

            return value.Trim().ToUpper();
        }
        public static TyreNumberParts ParseTyreNumber(string tyreNumber)
        {
            tyreNumber = NormalizeTyreNumber(tyreNumber);

            var match = Regex.Match(tyreNumber, @"^([^\d]+)(\d+)$");
            if (!match.Success)
                throw new ArgumentException($"Некоректний номер шини: {tyreNumber}");

            return new TyreNumberParts
            {
                Prefix = match.Groups[1].Value,
                Number = int.Parse(match.Groups[2].Value)
            };
        }
        public static int ExtractTyreNumericPart(string tyreNumber)
        {
            return ParseTyreNumber(tyreNumber).Number;
        }
        public static string ExtractTyrePrefix(string tyreNumber)
        {
            return ParseTyreNumber(tyreNumber).Prefix;
        }
        public static string BuildTyreNumber(string prefix, int number)
        {
            return $"{prefix}{number}";
        }
        public static List<string> ParseTyreInput(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return new List<string>();

            var result = new SortedSet<string>(Comparer<string>.Create((a, b) =>
            {
                var pa = ParseTyreNumber(a);
                var pb = ParseTyreNumber(b);

                int prefixCompare = string.Compare(pa.Prefix, pb.Prefix, StringComparison.Ordinal);
                if (prefixCompare != 0)
                    return prefixCompare;

                return pa.Number.CompareTo(pb.Number);
            }));

            var parts = input.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

            foreach (var rawPart in parts)
            {
                var part = NormalizeTyreNumber(rawPart);

                if (part.Contains('-'))
                {
                    var rangeParts = part.Split('-', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
                    if (rangeParts.Length != 2)
                        throw new ArgumentException($"Некоректний діапазон: {part}");

                    var start = ParseTyreNumber(rangeParts[0]);
                    var end = ParseTyreNumber(rangeParts[1]);

                    if (!string.Equals(start.Prefix, end.Prefix, StringComparison.Ordinal))
                        throw new ArgumentException($"У діапазоні різні префікси: {part}");

                    if (end.Number < start.Number)
                        throw new ArgumentException($"Кінець діапазону менший за початок: {part}");

                    for (int i = start.Number; i <= end.Number; i++)
                        result.Add(BuildTyreNumber(start.Prefix, i));
                }
                else
                {
                    var parsed = ParseTyreNumber(part);
                    result.Add(BuildTyreNumber(parsed.Prefix, parsed.Number));
                }
            }

            return result.ToList();
        }
        public static string GetSizeFolder(string rootFolder, string? size)
        {
            return Path.Combine(rootFolder, NormalizeSizeForFolder(size));
        }
        public static string GetPrefixFolder(string rootFolder, string? size, string prefix)
        {
            return Path.Combine(GetSizeFolder(rootFolder, size), prefix);
        }
        public static string GetConfigPath(string prefixFolder)
        {
            return Path.Combine(prefixFolder, ConfigFileName);
        }
        public static BucketConfig? LoadConfig(string prefixFolder)
        {
            var path = GetConfigPath(prefixFolder);
            if (!File.Exists(path))
                return null;

            var json = File.ReadAllText(path);
            return JsonSerializer.Deserialize<BucketConfig>(json);
        }
        public static void SaveConfig(string prefixFolder, BucketConfig config)
        {
            Directory.CreateDirectory(prefixFolder);
            var path = GetConfigPath(prefixFolder);
            var json = JsonSerializer.Serialize(config, new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText(path, json);
        }
        public static int EnsureBaseStart(string prefixFolder, IEnumerable<string> tyresForThisPrefix)
        {
            var config = LoadConfig(prefixFolder);
            if (config != null)
                return config.BaseStart;

            var firstTyre = tyresForThisPrefix
                .Select(ParseTyreNumber)
                .OrderBy(x => x.Number)
                .First();

            config = new BucketConfig { BaseStart = firstTyre.Number };
            SaveConfig(prefixFolder, config);

            return config.BaseStart;
        }
        public static int GetBucketIndex(int tyreNumber, int baseStart)
        {
            int offset = tyreNumber - baseStart;
            return (int)Math.Floor(offset / (double)BucketSize);
        }
        public static (int Start, int End) GetBucketRange(int tyreNumber, int baseStart)
        {
            int index = GetBucketIndex(tyreNumber, baseStart);
            int start = baseStart + index * BucketSize;
            int end = start + BucketSize - 1;
            return (start, end);
        }
        public static string BuildBucketFileName(string prefix, int bucketStart, int bucketEnd)
        {
            return $"Картки врахування роботи шин ({prefix}{bucketStart} - {prefix}{bucketEnd}).docx";
        }
        public static string BuildBucketMetaFileName(string prefix, int bucketStart, int bucketEnd)
        {
            return $"Картки врахування роботи шин ({prefix}{bucketStart} - {prefix}{bucketEnd}).json";
        }
        public static List<BucketTarget> BuildBucketTargets(string rootFolder, IEnumerable<Tyre> tyres)
        {
            var tyreList = tyres
                .Where(t => !string.IsNullOrWhiteSpace(t.number))
                .OrderBy(t => ExtractTyrePrefix(t.number))
                .ThenBy(t => ExtractTyreNumericPart(t.number))
                .ToList();

            var grouped = tyreList
                .GroupBy(t => new
                {
                    SizeFolder = NormalizeSizeForFolder(t.size),
                    Prefix = ExtractTyrePrefix(t.number)
                });

            var result = new List<BucketTarget>();

            foreach (var group in grouped)
            {
                string prefix = group.Key.Prefix;
                string sizeFolderName = group.Key.SizeFolder;
                string prefixFolder = Path.Combine(rootFolder, sizeFolderName, prefix);

                var tyresInGroup = group
                    .Select(t => NormalizeTyreNumber(t.number))
                    .OrderBy(ExtractTyreNumericPart)
                    .ToList();

                int baseStart = EnsureBaseStart(prefixFolder, tyresInGroup);

                var groupedByBucket = tyresInGroup
                    .GroupBy(t =>
                    {
                        int n = ExtractTyreNumericPart(t);
                        return GetBucketRange(n, baseStart);
                    });

                foreach (var bucketGroup in groupedByBucket)
                {
                    result.Add(new BucketTarget
                    {
                        Prefix = prefix,
                        SizeFolder = sizeFolderName,
                        BucketStart = bucketGroup.Key.Start,
                        BucketEnd = bucketGroup.Key.End,
                        PrefixFolder = prefixFolder,
                        FilePath = Path.Combine(prefixFolder, BuildBucketFileName(prefix, bucketGroup.Key.Start, bucketGroup.Key.End)),
                        MetaFilePath = Path.Combine( GetMetaFolderPath(prefixFolder), BuildBucketMetaFileName(prefix, bucketGroup.Key.Start, bucketGroup.Key.End)),
                        RequestedTyres = bucketGroup .OrderBy(ExtractTyreNumericPart) .ToList()
                    });
                }
            }

            return result
                .OrderBy(x => x.PrefixFolder)
                .ThenBy(x => x.BucketStart)
                .ToList();
        }
        public static string NormalizeSizeForFolder(string? size)
        {
            if (string.IsNullOrWhiteSpace(size))
                return "Без_розміру";

            return size.Trim().Replace("/", "_").Replace(" ", "");
        }
        public static string GetMetaFolderPath(string prefixFolder)
        {
            return Path.Combine(prefixFolder, "_meta");
        }
    }
}
