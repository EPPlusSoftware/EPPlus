/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  15/12/2026         EPPlus Software AB           EPPlus 9
 *************************************************************************************************/
using System;

namespace OfficeOpenXml
{
    /// <summary>
    /// Tells if the features that differ between license types are enabled. The state is decided from the license key itself,
    /// verified with its signature, not from <see cref="EPPlusLicense.LicenseType"/>, so setting the license type or another
    /// property with reflection does not change the result.
    /// The verification is done once per key and process. Later calls only compare the key with the verified one.
    /// </summary>
    internal enum RuntimeFeatureLevel
    {
        /// <summary>
        /// No valid commercial license key.
        /// </summary>
        None,
        /// <summary>
        /// A valid trial license key.
        /// </summary>
        Trial,
        /// <summary>
        /// A valid commercial license key that is not a trial.
        /// </summary>
        Full
    }

    internal static class RuntimeFeatureState
    {
        /// <summary>
        /// The last key that was verified, with the result. Replaced as one object, so a reader always sees a key and its own result.
        /// </summary>
        static State _s;

        private sealed class State
        {
            internal State(string key, RuntimeFeatureLevel level)
            {
                Key = key;
                Level = level;
            }
            internal readonly string Key;
            internal readonly RuntimeFeatureLevel Level;
        }

        /// <summary>
        /// True if a valid commercial license key is set, including a trial key.
        /// </summary>
        internal static bool HasFullFeatures()
        {
            return GetLevel() != RuntimeFeatureLevel.None;
        }

        /// <summary>
        /// The level of the license key that is set.
        /// </summary>
        internal static RuntimeFeatureLevel GetLevel()
        {
            var key = ExcelPackage.License.LicenseKey;
            if (string.IsNullOrEmpty(key))
            {
                return RuntimeFeatureLevel.None;
            }

            var s = _s;
            if (s != null && string.Equals(s.Key, key, StringComparison.Ordinal))
            {
                return s.Level;
            }

            RuntimeFeatureLevel level;
            try
            {
                if (LicenseHandler.ValidateLicenseKey(key, ExcelPackage.License.ExtendUnderRenewal, out EPPlusLicenseInfo info, out _))
                {
                    level = (info.LicenseType & EPPlusCommercialLicenseType.Trial) == EPPlusCommercialLicenseType.Trial ? RuntimeFeatureLevel.Trial : RuntimeFeatureLevel.Full;
                }
                else
                {
                    level = RuntimeFeatureLevel.None;
                }
            }
            catch
            {
                level = RuntimeFeatureLevel.None;
            }
            _s = new State(key, level);
            return level;
        }
    }
}
