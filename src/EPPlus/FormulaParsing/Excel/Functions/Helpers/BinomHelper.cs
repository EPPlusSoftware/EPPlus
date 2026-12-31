/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/06/2023         EPPlus Software AB       Initial release EPPlus 7
 *************************************************************************************************/
using OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Helpers
{
    internal static class BinomHelper
    {
        /// <summary>
        /// Excel returns #NUM! if the number of trials or the population is this large.
        /// </summary>
        internal const double MaxTrials = int.MaxValue;

        internal static double CumulativeDistrubution(double x, double trails, double probS)
        {
            if (x >= trails || probS == 0d) return 1d;
            if (probS == 1d) return 0d;

            //Sum the tail that doesn't include the mean, as the terms decrease from x.
            var sum = 0d;
            if (x <= trails * probS)
            {
                var p = Probability(x, trails, probS);
                for (var i = x; i >= 0 && p > sum * 1E-17; i--)
                {
                    sum += p;
                    p = PreviousProbability(p, i - 1, trails, probS);
                }
                return Math.Min(sum, 1d);
            }
            var q = Probability(x + 1, trails, probS);
            for (var i = x + 1; i <= trails && q > sum * 1E-17; i++)
            {
                sum += q;
                q = NextProbability(q, i + 1, trails, probS);
            }
            return 1d - sum;
        }

        internal static double InverseCumulativeDistribution(double trails, double probS, double alpha)
        {
            var mean = trails * probS;
            var variance = mean * (1 - probS);
            if (alpha <= 0.5)
            {
                var x = Math.Max(0d, Math.Floor(mean - NegligibleDistance(variance, alpha)));
                var p = Probability(x, trails, probS);
                var sum = p;
                while (sum < alpha && x < trails)
                {
                    x++;
                    p = NextProbability(p, x, trails, probS);
                    sum += p;
                }
                return x;
            }
            else
            {
                //Sum the upper tail, as a sum from the start can't reach an alpha close to 1.
                var x = Math.Min(trails, Math.Ceiling(mean + NegligibleDistance(variance, 1 - alpha)));
                var p = Probability(x, trails, probS);
                var sum = p;
                while (sum <= 1 - alpha && x > 0)
                {
                    x--;
                    p = PreviousProbability(p, x, trails, probS);
                    sum += p;
                }
                return x;
            }
        }

        /// <summary>
        /// Distance from the mean where the rest of the tail is too small to affect a sum of the size <paramref name="tail"/> (Bernstein's inequality).
        /// </summary>
        private static double NegligibleDistance(double variance, double tail)
        {
            var exponent = 40 - Math.Log(tail);
            return exponent / 3 + Math.Sqrt(exponent * exponent / 9 + 2 * exponent * variance);
        }

        internal static double Probability(double x, double trails, double probS)
        {
            if (x < 0 || x > trails) return 0d;
            if (probS == 0d) return x == 0 ? 1d : 0d;
            if (probS == 1d) return x == trails ? 1d : 0d;
            if (trails <= MaxFactorial)
            {
                var successes = Math.Pow(probS, x);
                var failures = Math.Pow(1 - probS, trails - x);
                if (successes > MinPreciseValue && failures > MinPreciseValue)
                {
                    return MathHelper.Factorial(trails, trails - x) / MathHelper.Factorial(x) * successes * failures;
                }
            }
            return Math.Exp(GammaHelper.LogGamma(trails + 1) - GammaHelper.LogGamma(x + 1) - GammaHelper.LogGamma(trails - x + 1)
                + x * Math.Log(probS) + (trails - x) * Math.Log(1 - probS));
        }

        private static double NextProbability(double previous, double x, double trails, double probS)
        {
            if (previous < MinPreciseValue) return Probability(x, trails, probS);
            return previous * (trails - x + 1) / x * (probS / (1 - probS));
        }

        private static double PreviousProbability(double next, double x, double trails, double probS)
        {
            if (next < MinPreciseValue) return Probability(x, trails, probS);
            return next * (x + 1) / (trails - x) * ((1 - probS) / probS);
        }

        private const double MaxFactorial = 170;
        //Smaller values can lose precision, as they are close to the smallest double.
        private const double MinPreciseValue = 1E-280;
    }
}
