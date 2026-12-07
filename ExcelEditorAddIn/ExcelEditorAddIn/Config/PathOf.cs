using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;

namespace ExcelEditorAddIn
{
    public static class PathOf
    {
        private static string ProjectName { get; } = "ExcelEditor";

        public static string LocalRootDirectory
            => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), ProjectName);

        public static string TemporaryFilePath(string sourcePath)
        {
            var fullPath = Path.GetFullPath(sourcePath);
            using (var hash = SHA256.Create())
            {
                var pathBytes = Encoding.UTF8.GetBytes(fullPath.ToUpperInvariant());
                var suffix = BitConverter.ToString(hash.ComputeHash(pathBytes), 0, 12).Replace("-", "");
                var name = Path.GetFileNameWithoutExtension(fullPath);
                return Path.Combine(LocalRootDirectory, $"{name.Substring(0, Math.Min(name.Length, 48))}-{suffix}.xlsx");
            }
        }

        public static string RecentsPath()
            => Path.Combine(LocalRootDirectory, "recents.json");

        public static string FavoritesPath()
            => Path.Combine(LocalRootDirectory, "favorites.json");
    }
}
