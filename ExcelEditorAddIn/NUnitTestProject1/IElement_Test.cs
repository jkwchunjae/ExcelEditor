using System;
using System.Linq;
using EeCommon;
using EeJson;
using Newtonsoft.Json.Linq;
using NUnit.Framework;

namespace NUnitTestProject1
{
    public class IElement_Test
    {
        [Test]
        public void MixedValuesShareAColumnAndRetainTheirRowTypes()
        {
            var table = new JsonTableElement(JArray.Parse(@"[{""v"":1},{""v"":[]},{""V"":null}]"));
            var columns = table.Properties.Select(p => p.PropertyName).ToArray();
            CollectionAssert.AreEqual(new[] { "v", "V" }, columns);
            var display = table.GetExcelArray(columns);
            Assert.AreEqual(1, display[0, 0]);
            Assert.AreEqual("[table]", display[1, 0]);

            var rows = table.Elements.ToArray();
            Assert.IsTrue(rows[0].TryGetProperty("v", out var scalar));
            ((IValueElement)scalar).UpdateValue(2, 2);
            Assert.IsFalse(rows[2].TryGetProperty("v", out _));
            Assert.IsTrue(rows[2].TryGetProperty("V", out var explicitNull));
            Assert.AreEqual(EeCommon.ValueType.Null, ((IValueElement)explicitNull).ValueType);
            Assert.IsTrue(JToken.DeepEquals(JArray.Parse(@"[{""v"":2},{""v"":[]},{""V"":null}]"),
                JArray.Parse(table.GetSaveText())));
        }

        [Test]
        public void SparseRowsKeepTheirCoordinatesAcrossBlockBoundaries()
        {
            var columns = Enumerable.Range(0, 100).Select(i => "C" + i).ToArray();
            var data = new JArray();
            for (var i = 0; i < 2000; i++)
                data.Add(new JObject { [columns[i % columns.Length]] = i });

            var table = new JsonTableElement(data);
            var row = 0;
            var blockCount = 0;
            foreach (var block in table.GetExcelArrayBlocks(columns))
            {
                blockCount++;
                Assert.AreEqual(columns.Length, block.GetLength(1));
                for (var local = 0; local < block.GetLength(0); local++, row++)
                {
                    Assert.AreEqual(row, block[local, row % columns.Length]);
                    Assert.IsNull(block[local, (row + 1) % columns.Length]);
                }
            }
            Assert.Greater(blockCount, 1);
            Assert.AreEqual(table.Length, row);
            Assert.IsEmpty(table.GetExcelArrayBlocks(new string[0]));
            Assert.IsEmpty(new JsonTableElement(new JArray()).GetExcelArrayBlocks(columns));
        }
    }
}
