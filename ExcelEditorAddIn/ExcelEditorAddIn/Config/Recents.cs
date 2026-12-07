using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelEditorAddIn
{
    public class RecentItem
    {
        public string FilePath { get; set; }
        public DateTime OpenedTime { get; set; }
    }

    public class Recents
    {
        private const int MaxItems = 20;

        public static event EventHandler<List<RecentItem>> ItemUpdated;
        public static List<RecentItem> Items
        {
            get
            {
                if (File.Exists(PathOf.RecentsPath()))
                {
                    try
                    {
                        var jsonText = File.ReadAllText(PathOf.RecentsPath());
                        var recents = JsonConvert.DeserializeObject<List<RecentItem>>(jsonText);
                        return recents
                            .OrderByDescending(x => x.OpenedTime)
                            .Take(MaxItems)
                            .ToList();
                    }
                    catch
                    {
                    }
                }

                return new List<RecentItem>();
            }

            private set
            {
                var jsonText = JsonConvert.SerializeObject(value, Formatting.Indented);
                Directory.CreateDirectory(PathOf.LocalRootDirectory);
                File.WriteAllText(PathOf.RecentsPath(), jsonText, Encoding.UTF8);
            }
        }

        public static void Update(string filePath)
        {
            var items = Items;
            items.RemoveAll(x => x.FilePath == filePath);
            items.Insert(0, new RecentItem
            {
                FilePath = filePath,
                OpenedTime = DateTime.Now,
            });
            if (items.Count > MaxItems)
                items.RemoveAt(MaxItems);

            try
            {
                Items = items;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Trace.TraceWarning("최근 파일 목록을 저장할 수 없습니다. {0}", ex.Message);
            }

            ItemUpdated?.Invoke(null, items);
        }
    }
}
