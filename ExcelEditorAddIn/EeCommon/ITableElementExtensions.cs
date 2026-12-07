using JkwExtensions;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace EeCommon
{
    public static class ITableElementExtensions
    {
        /// <summary>
        /// table 데이터를 엑셀 시트에 표시하도록 2차원 배열로 리턴한다.
        /// </summary>
        /// <param name="tableElement"></param>
        /// <param name="propertyNameOrder">
        ///     property 순서를 정해준다. 엑셀 시트의 순서가 객체의 순서와 다를 수 있다.
        ///     없는게 있을 수도 있고.
        /// </param>
        /// <returns></returns>
        public static object[,] GetExcelArray(
            this ITableElement tableElement, IEnumerable<string> propertyNameOrder)
        {
            var columns = GetColumnIndexes(propertyNameOrder);
            var result = new object[tableElement.Length, columns.Count];
            var row = 0;
            foreach (var element in tableElement.Elements)
                WriteRow(result, row++, element, columns);
            return result;
        }

        /// <summary>시트에 바로 기록할 수 있도록 행 순서를 유지한 블록을 반환한다.</summary>
        public static IEnumerable<object[,]> GetExcelArrayBlocks(
            this ITableElement tableElement, IEnumerable<string> propertyNameOrder)
        {
            const int maxCellsPerBlock = 131072;
            var columns = GetColumnIndexes(propertyNameOrder);
            if (columns.Count == 0 || tableElement.Empty)
                yield break;

            var rowsPerBlock = Math.Max(1, maxCellsPerBlock / columns.Count);
            var remaining = tableElement.Length;
            using (var rows = tableElement.Elements.GetEnumerator())
            {
                while (remaining > 0)
                {
                    var rowCount = Math.Min(rowsPerBlock, remaining);
                    var values = new object[rowCount, columns.Count];
                    for (var row = 0; row < rowCount; row++)
                    {
                        if (!rows.MoveNext())
                            throw new InvalidOperationException("표의 행 수가 변경되었습니다.");
                        WriteRow(values, row, rows.Current, columns);
                    }
                    remaining -= rowCount;
                    yield return values;
                }
            }
        }

        private static Dictionary<string, int> GetColumnIndexes(IEnumerable<string> names)
        {
            return names.Select((name, index) => new { name, index })
                .ToDictionary(column => column.name, column => column.index);
        }

        private static void WriteRow(object[,] output, int row, IObjectElement element,
            Dictionary<string, int> columns)
        {
            foreach (var property in element.Properties)
            {
                if (columns.TryGetValue(property.Key, out var column))
                    output[row, column] = property.Value.GetExcelValue();
            }
        }
    }
}
