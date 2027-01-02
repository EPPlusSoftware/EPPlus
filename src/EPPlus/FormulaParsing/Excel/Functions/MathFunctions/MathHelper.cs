/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  01/27/2020         EPPlus Software AB       Initial release EPPlus 5
 *************************************************************************************************/
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using MathObj = System.Math;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    /// <summary>
    /// Thanks to the guys in this thread: http://stackoverflow.com/questions/2840798/c-sharp-math-class-question
    /// </summary>
    internal static class MathHelper
    {
        // Secant 
        public static double Sec(double x)
        {
            return 1 / MathObj.Cos(x);
        }

        // Cosecant
        public static double Cosec(double x)
        {
            return 1 / MathObj.Sin(x);
        }

        // Cotangent 
        public static double Cotan(double x)
        {
            return 1 / MathObj.Tan(x);
        }

        // Inverse Sine 
        public static double Arcsin(double x)
        {
            return MathObj.Atan(x / MathObj.Sqrt(-x * x + 1));
        }

        // Inverse Cosine 
        public static double Arccos(double x)
        {
            return MathObj.Atan(-x / MathObj.Sqrt(-x * x + 1)) + 2 * MathObj.Atan(1);
        }


        // Inverse Secant 
        public static double Arcsec(double x)
        {
            return 2 * MathObj.Atan(1) - MathObj.Atan(MathObj.Sign(x) / MathObj.Sqrt(x * x - 1));
        }

        // Inverse Cosecant 
        public static double Arccosec(double x)
        {
            return MathObj.Atan(MathObj.Sign(x) / MathObj.Sqrt(x * x - 1));
        }

        // Inverse Cotangent 
        public static double Arccotan(double x)
        {
            return 2 * MathObj.Atan(1) - MathObj.Atan(x);
        }

        // Hyperbolic Sine 
        public static double HSin(double x)
        {
            return (MathObj.Exp(x) - MathObj.Exp(-x)) / 2;
        }

        // Hyperbolic Cosine 
        public static double HCos(double x)
        {
            return (MathObj.Exp(x) + MathObj.Exp(-x)) / 2;
        }

        // Hyperbolic Tangent 
        public static double HTan(double x)
        {
            return (MathObj.Exp(x) - MathObj.Exp(-x)) / (MathObj.Exp(x) + MathObj.Exp(-x));
        }

        // Hyperbolic Secant 
        public static double HSec(double x)
        {
            return 2 / (MathObj.Exp(x) + MathObj.Exp(-x));
        }

        // Hyperbolic Cosecant 
        public static double HCosec(double x)
        {
            return 2 / (MathObj.Exp(x) - MathObj.Exp(-x));
        }

        // Hyperbolic Cotangent 
        public static double HCotan(double x)
        {
            return (MathObj.Exp(x) + MathObj.Exp(-x)) / (MathObj.Exp(x) - MathObj.Exp(-x));
        }

        // Inverse Hyperbolic Sine 
        public static double HArcsin(double x)
        {
            return MathObj.Log(x + MathObj.Sqrt(x * x + 1));
        }

        // Inverse Hyperbolic Cosine 
        public static double HArccos(double x)
        {
            return MathObj.Log(x + MathObj.Sqrt(x * x - 1));
        }

        // Inverse Hyperbolic Tangent 
        public static double HArctan(double x)
        {
            return MathObj.Log((1 + x) / (1 - x)) / 2;
        }

        // Inverse Hyperbolic Secant 
        public static double HArcsec(double x)
        {
            return MathObj.Log((MathObj.Sqrt(-x * x + 1) + 1) / x);
        }

        // Inverse Hyperbolic Cosecant 
        public static double HArccosec(double x)
        {
            return MathObj.Log((MathObj.Sign(x) * MathObj.Sqrt(x * x + 1) + 1) / x);
        }

        // Inverse Hyperbolic Cotangent 
        public static double HArccotan(double x)
        {
            return MathObj.Log((x + 1) / (x - 1)) / 2;
        }

        // Logarithm to base N 
        public static double LogN(double x, double n)
        {
            return MathObj.Log(x) / MathObj.Log(n);
        }

        public static double Factorial(double number)
        {
            return Factorial(number, 1d);
        }

        public static double Factorial(double number, double devisor)
        {
            var result = 1d;
            for (var x = number; x > devisor; x--)
            {
                result *= x;
                if (double.IsInfinity(result)) break;
            }
            return result;
        }

        /// <summary>
        /// Number of combinations of <paramref name="k"/> items from <paramref name="n"/>, calculated as a running product
        /// to avoid overflow in the intermediate factorials.
        /// </summary>
        public static double Combinations(double n, double k)
        {
            if (k > n - k) k = n - k;
            var result = 1d;
            for (var i = 1d; i <= k; i++)
            {
                result = result * (n - k + i) / i;
            }
            return System.Math.Round(result);
        }

        public static double Radians(double angle)
        {
            return (angle / 180) * MathObj.PI;
        }

        /// <summary>
        /// Integers in this range are represented exactly by a double.
        /// </summary>
        internal const long MaxExactInteger = 1L << 53;

        public static long GreatestCommonDevisor(long[] numbers)
        {
            return numbers.Aggregate(GreatestCommonDevisor);
        }

        static long GreatestCommonDevisor(long a, long b)
        {
            while (b != 0)
            {
                var remainder = a % b;
                a = b;
                b = remainder;
            }

            return a;
        }

        /// <summary>
        /// Returns a number larger than <see cref="MaxExactInteger"/> if the result is larger than that number.
        /// </summary>
        public static long LeastCommonMultiple(long[] numbers)
        {
            if (numbers.Contains(0)) return 0;
            return numbers.Aggregate(LeastCommonMultiple);
        }

        static long LeastCommonMultiple(long a, long b)
        {
            var factor = a / GreatestCommonDevisor(a, b);
            return factor > MaxExactInteger / b ? MaxExactInteger + 1 : factor * b;
        }

        public static void AdjustAspectRatio(double width, double height, ref double x1, ref double y1, ref double x2, ref double y2)
        {
            double aspect = width / height;

            if (aspect > 1)
            {
                double cX = (x1 + x2) / 2;
                double bWidth = x2 - x1;
                double nWidth = bWidth / aspect;
                x1 = cX - nWidth / 2;
                x2 = cX + nWidth / 2;
                if (x1 > 0)
                {
                    x2 -= x1;
                    x1 -= x1;
                }
            }
            else if (aspect < 1)
            {
                double cY = (y1 + y2) / 2;
                double bHeight = y2 - y1;
                double nHeight = bHeight * aspect;
                y1 = cY - nHeight / 2;
                y2 = cY + nHeight / 2;
                if (y1 > 0)
                {
                    y2 -= y1;
                    y1 -= y1;
                }
            }
        }

        public static double TruncateDouble(double value)
        {
            return (double)decimal.Truncate((decimal)value);
        }
    }
}
