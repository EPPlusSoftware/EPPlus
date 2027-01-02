/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  12/31/2026         EPPlus Software AB       Initial release
 *************************************************************************************************/
using System;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Helpers
{
    internal static class HypgeomHelper
    {
        internal static double Probability(double x, double sample, double successes, double population)
        {
            if (x < Math.Max(0, sample + successes - population) || x > Math.Min(sample, successes)) return 0d;
            if (sample == 0 || sample == population) return 1d;
            var p = sample / population;
            var q = (population - sample) / population;
            return SaddlePointHelper.Binomial(x, successes, p, q) * SaddlePointHelper.Binomial(sample - x, population - successes, p, q) / SaddlePointHelper.Binomial(sample, population, p, q);
        }

        internal static double CumulativeDistribution(double x, double sample, double successes, double population)
        {
            var min = Math.Max(0, sample + successes - population);
            var max = Math.Min(sample, successes);
            if (x < min) return 0d;
            if (x >= max) return 1d;

            //Sum the tail that doesn't include the mode, as the terms decrease from x.
            var mode = Math.Floor((sample + 1) * (successes + 1) / (population + 2));
            var sum = 0d;
            if (x < mode)
            {
                var p = Probability(x, sample, successes, population);
                for (var k = x; k >= min && p > sum * 1E-17; k--)
                {
                    sum += p;
                    p *= k * (population - successes - sample + k) / ((successes - k + 1) * (sample - k + 1));
                }
                return sum;
            }
            var q = Probability(x + 1, sample, successes, population);
            for (var k = x + 1; k <= max && q > sum * 1E-17; k++)
            {
                sum += q;
                q *= (successes - k) * (sample - k) / ((k + 1) * (population - successes - sample + k + 1));
            }
            return 1d - sum;
        }
    }
}
