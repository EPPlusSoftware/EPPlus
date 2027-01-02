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
    internal static class PoissonHelper
    {
        internal static double Probability(double x, double mean)
        {
            return SaddlePointHelper.Poisson(x, mean);
        }

        internal static double CumulativeDistribution(double x, double mean)
        {
            if (mean == 0d) return 1d;
            if (mean > SaddlePointHelper.MaxVarianceForSum) return SaddlePointHelper.NormalApproximation(x, mean, mean, 1 / Math.Sqrt(mean));

            //Sum the tail that doesn't include the mean, as the terms decrease from x.
            var sum = 0d;
            if (x <= mean)
            {
                var p = Probability(x, mean);
                for (var k = x; k >= 0 && p > sum * 1E-17; k--)
                {
                    sum += p;
                    p *= k / mean;
                }
                return Math.Min(sum, 1d);
            }
            var q = Probability(x + 1, mean);
            for (var k = x + 1; q > sum * 1E-17; k++)
            {
                sum += q;
                q *= mean / (k + 1);
            }
            return 1d - sum;
        }
    }
}
