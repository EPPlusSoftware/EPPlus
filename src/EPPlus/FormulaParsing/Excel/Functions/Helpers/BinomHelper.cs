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
        internal static double CumulativeDistrubution(double x, double trails, double probS)
        {
            if (x >= trails || probS == 0d) return 1d;
            if (probS == 1d) return 0d;
            var p = Math.Pow(1 - probS, trails);
            var result = p;
            for (var i = 1d; i <= x; i++)
            {
                p = NextProbability(p, i, trails, probS);
                result += p;
            }
            return Math.Min(result, 1d);
        }

        internal static double InverseCumulativeDistribution(double trails, double probS, double alpha)
        {
            var x = 0d;
            var p = Math.Pow(1 - probS, trails);
            var sum = p;
            while (sum < alpha && x < trails)
            {
                x++;
                p = NextProbability(p, x, trails, probS);
                sum += p;
            }
            return x;
        }

        internal static double Probability(double x, double trails, double probS)
        {
            if (trails <= MaxFactorial)
            {
                var combin = MathHelper.Factorial(trails, trails - x) / MathHelper.Factorial(x);
                return combin * Math.Pow(probS, x) * Math.Pow(1 - probS, trails - x);
            }
            if (probS == 0d) return x == 0 ? 1d : 0d;
            if (probS == 1d) return x == trails ? 1d : 0d;
            return Math.Exp(GammaHelper.LogGamma(trails + 1) - GammaHelper.LogGamma(x + 1) - GammaHelper.LogGamma(trails - x + 1)
                + x * Math.Log(probS) + (trails - x) * Math.Log(1 - probS));
        }

        private static double NextProbability(double previous, double x, double trails, double probS)
        {
            //The previous value has lost precision if it is close to the smallest double.
            if (previous < 1E-280) return Probability(x, trails, probS);
            return previous * (trails - x + 1) / x * (probS / (1 - probS));
        }

        private const double MaxFactorial = 170;
    }
}
