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
    /// <summary>
    /// Saddle-point expansion of discrete distributions (Loader, "Fast and Accurate Computation of Binomial Probabilities").
    /// Avoids the cancellation between large log-gamma values.
    /// </summary>
    internal static class SaddlePointHelper
    {
        internal static double Poisson(double x, double mean)
        {
            if (mean == 0d) return x == 0 ? 1d : 0d;
            if (x == 0d) return Math.Exp(-mean);
            return Math.Exp(-StirlingError(x) - Deviance(x, mean)) / Math.Sqrt(2 * Math.PI * x);
        }

        internal static double Binomial(double x, double trails, double probS, double probF)
        {
            if (x < 0 || x > trails) return 0d;
            if (probS == 0d) return x == 0 ? 1d : 0d;
            if (probF == 0d) return x == trails ? 1d : 0d;
            if (x == 0d) return Math.Exp(probS < 0.1 ? -Deviance(trails, trails * probF) - trails * probS : trails * Math.Log(probF));
            if (x == trails) return Math.Exp(probF < 0.1 ? -Deviance(trails, trails * probS) - trails * probF : trails * Math.Log(probS));
            var exponent = StirlingError(trails) - StirlingError(x) - StirlingError(trails - x)
                - Deviance(x, trails * probS) - Deviance(trails - x, trails * probF);
            return Math.Exp(exponent) * Math.Sqrt(trails / (2 * Math.PI * x) / (trails - x));
        }

        /// <summary>
        /// Cumulative probability from the normal distribution, corrected for the skewness. Only for a very large variance.
        /// </summary>
        internal static double NormalApproximation(double x, double mean, double variance, double skewness)
        {
            var z = (x - mean + 0.5) / Math.Sqrt(variance);
            var density = Math.Exp(-z * z / 2) / Math.Sqrt(2 * Math.PI);
            return Math.Max(0d, Math.Min(1d, 0.5 * ErfHelper.Erfc(-z / Math.Sqrt(2)) - density * skewness / 6 * (z * z - 1)));
        }

        /// <summary>
        /// The number of terms to sum grows with the standard deviation, so larger variances use <see cref="NormalApproximation"/>.
        /// </summary>
        internal const double MaxVarianceForSum = 1E11;

        //Error of Stirling's formula for log(n!).
        private static double StirlingError(double n)
        {
            if (n <= 15) return GammaHelper.LogGamma(n + 1) - (n + 0.5) * Math.Log(n) + n - 0.5 * Math.Log(2 * Math.PI);
            var n2 = n * n;
            return (1d / 12 - (1d / 360 - (1d / 1260 - (1d / 1680 - 1d / 1188 / n2) / n2) / n2) / n2) / n;
        }

        //x * log(x / mean) + mean - x, without cancellation if x is close to the mean.
        private static double Deviance(double x, double mean)
        {
            if (Math.Abs(x - mean) < 0.1 * (x + mean))
            {
                var v = (x - mean) / (x + mean);
                var sum = (x - mean) * v;
                var term = 2 * x * v;
                for (var i = 3; i < 1000; i += 2)
                {
                    term *= v * v;
                    var next = sum + term / i;
                    if (next == sum) break;
                    sum = next;
                }
                return sum;
            }
            return x * Math.Log(x / mean) + mean - x;
        }
    }
}
