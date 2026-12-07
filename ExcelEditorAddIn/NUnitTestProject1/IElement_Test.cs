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
    }
}
