/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/04/2026         EPPlus Software AB           Tests for script/language cache keys
 *************************************************************************************************/
using EPPlus.Fonts.OpenType.TextShaping;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.Tests.TextShaping
{
    [TestClass]
    public class ScriptLanguageKeyTests
    {
        [TestMethod]
        public void NullAndEmptyAreTheSameKey()
        {
            Assert.AreEqual(new ScriptLanguageKey(null, null), new ScriptLanguageKey("", ""));
            Assert.AreEqual(new ScriptLanguageKey("latn", null), new ScriptLanguageKey("latn", ""));
            Assert.AreEqual(new ScriptLanguageKey("latn", null).GetHashCode(), new ScriptLanguageKey("latn", "").GetHashCode());
        }

        [TestMethod]
        public void DifferentPartsAreDifferentKeys()
        {
            var keys = new HashSet<ScriptLanguageKey>
            {
                new ScriptLanguageKey("latn", null),
                new ScriptLanguageKey("latn", "TRK "),
                new ScriptLanguageKey("arab", null),
                new ScriptLanguageKey("liga", "latn", null),
                new ScriptLanguageKey("calt", "latn", null),
                // Concatenated keys could collide on the separator; these must not.
                new ScriptLanguageKey("a|b", "c"),
                new ScriptLanguageKey("a", "b|c"),
            };

            Assert.AreEqual(7, keys.Count);
            Assert.IsTrue(keys.Contains(new ScriptLanguageKey("liga", "latn", "")));
        }
    }
}
