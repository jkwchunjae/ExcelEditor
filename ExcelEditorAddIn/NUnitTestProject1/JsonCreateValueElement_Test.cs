using EeCommon;
using EeJson;
using NUnit.Framework;
using System.Collections.Generic;
using System.Text;

namespace NUnitTestProject1
{
    public class JsonCreateValueElement_Test
    {
        IElement _e = new JsonBaseElement("1");

        [TestCase(12d, ValueType.Integer, "12")]
        [TestCase(2.75d, ValueType.Float, "2.75")]
        [TestCase(false, ValueType.Boolean, "false")]
        [TestCase("00123", ValueType.String, "\"00123\"")]
        public void ReplacingNullUsesTheEnteredExcelType(object value, ValueType expectedType, string json)
        {
            var field = _e.CreateValueElement(null, null);
            field.UpdateValue(value, value);
            Assert.AreEqual(expectedType, field.ValueType);
            Assert.AreEqual(json, field.GetSaveText());
        }

        [TestCase("2147483648", 2147483648d)]
        [TestCase("-2147483649", -2147483649d)]
        [TestCase("999999999999999", 999999999999999d)]
        public void ExcelDisplaysUpToFifteenDigitsAsANumber(string json, double expected)
        {
            Assert.AreEqual(expected, new JsonBaseElement(json).GetExcelValue());
        }

        [TestCase("1000000000000000")]
        [TestCase("-98765432101234567")]
        [TestCase("123456789012345678901234567890")]
        public void LargeIntegersUseExcelTextAndSaveAllDigits(string json)
        {
            Assert.AreEqual("'" + json, new JsonBaseElement(json).GetExcelValue());
            var edited = _e.CreateValueElement(json, json, ValueType.Integer);
            Assert.AreEqual(json, edited.GetSaveText());
        }

        [Test]
        public void CreateValueElement_int()
        {
            var v = _e.CreateValueElement(123, 123);

            Assert.AreEqual(ValueType.Integer, v.ValueType);
        }

        [Test]
        public void CreateValueElement_int2()
        {
            var v = _e.CreateValueElement(123, 123, ValueType.String);

            Assert.AreEqual(ValueType.String, v.ValueType);
        }

        [Test]
        public void CreateValueElement_throw_RequireNumberException()
        {
            try
            {
                var v = _e.CreateValueElement("text", "text", ValueType.Integer);

                Assert.Fail($"{nameof(RequireNumberException)} 예외가 발생하지 않았습니다.");
            }
            catch (RequireNumberException)
            {
                Assert.Pass($"{nameof(RequireNumberException)} 예외가 정상적으로 발생했습니다.");
            }
        }

        [Test]
        public void CreateValueElement_float()
        {
            var v = _e.CreateValueElement(123.2, 123.2);

            Assert.AreEqual(ValueType.Float, v.ValueType);
        }

        [Test]
        public void CreateValueElement_float2()
        {
            var v = _e.CreateValueElement(123.0, 123.0);

            Assert.AreEqual(ValueType.Integer, v.ValueType);
        }

        [Test]
        public void CreateValueElement_bool1()
        {
            var v = _e.CreateValueElement(true, true);

            Assert.AreEqual(ValueType.Boolean, v.ValueType);
        }

        [Test]
        public void CreateValueElement_bool2()
        {
            var v = _e.CreateValueElement(true, true, ValueType.Boolean);

            Assert.AreEqual(ValueType.Boolean, v.ValueType);
        }

        [Test]
        public void CreateValueElement_bool3()
        {
            var v = _e.CreateValueElement("TRUE", "TRUE", ValueType.Boolean);

            Assert.AreEqual(ValueType.Boolean, v.ValueType);
        }

        [Test]
        public void CreateValueElement_bool4()
        {
            var v = _e.CreateValueElement("false", "false", ValueType.Boolean);

            Assert.AreEqual(ValueType.Boolean, v.ValueType);
        }

        [Test]
        public void CreateValueElement_throw_RequireBooleanException()
        {
            try
            {
                var v = _e.CreateValueElement("text", "text", ValueType.Boolean);

                Assert.Fail($"{nameof(RequireBooleanException)} 예외가 발생하지 않았습니다.");
            }
            catch (RequireBooleanException)
            {
                Assert.Pass($"{nameof(RequireBooleanException)} 예외가 정상적으로 발생했습니다.");
            }
        }
    }
}
