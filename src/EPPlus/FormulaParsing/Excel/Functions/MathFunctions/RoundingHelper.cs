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

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    internal static class RoundingHelper
    {
        public enum Direction
        {
            Up,
            Down,
            AlwaysDown,
            AlwaysUp,
            Nearest
        }

        public static double Round(double number, double multiple, Direction direction)
        {
            if (multiple == 0d) return 0d;

            var isNegativeNumber = number < 0;
            var isNegativeMultiple = multiple < 0;

            var n = isNegativeNumber ? -number : number;
            var m = isNegativeMultiple ? -multiple : multiple;

            //Excel calculates with 15 significant digits, so a quotient like 1.5/0.1 = 15.000000000000002 means that the number is a multiple.
            var quotient = RoundToSignificantFig(number / multiple, 15);
            if (number % multiple == 0d || quotient == System.Math.Round(quotient))
                return number;

            else if (multiple > -1 && multiple < 1)
            {
                var floor = System.Math.Floor(n);
                var rest = n - floor;
                var nSign = (int)(rest / m) + 1;

                var upperRound = System.Math.Round(nSign * m, 14);
                var lowerRound = System.Math.Round((nSign - 1) * m, 14);

                var positiveResult = ExecuteRounding(n, floor + lowerRound, floor + upperRound, direction, isNegativeNumber, isNegativeMultiple);
                return positiveResult * (isNegativeNumber ? -1 : 1);
            }

            double result;

            if (m == 1)
            {
                if (direction == Direction.Up || direction == Direction.AlwaysUp)
                {
                    result = (direction == Direction.AlwaysUp && isNegativeNumber) ? Math.Floor(n) : Math.Ceiling(n);
                    if(isNegativeNumber && isNegativeMultiple)
                    {
                        result++;
                    }
                }  
                else if (direction == Direction.Nearest)
                {
                    result = Math.Floor(n);
                    if (n % 1 >= 0.5) result++;
                }
                else
                {
                    result = (direction == Direction.AlwaysDown && isNegativeNumber) ? Math.Ceiling(n) : Math.Floor(n);
                    if (isNegativeNumber && isNegativeMultiple)
                    {
                        result--;
                    }
                }   
            }
            else if (m > n)
            {
                var positiveResult = ExecuteRounding(n, 0, m, direction, isNegativeNumber, isNegativeMultiple);
                return positiveResult * (isNegativeNumber ? -1 : 1);
            }
            else if (direction == Direction.Up || direction == Direction.AlwaysUp)
            {
                var mod = n % m;
                mod = RoundToSignificantFig(mod, 15);
                if (mod == 0) return number;

                result = n - mod + m;
                if(isNegativeNumber && !isNegativeMultiple)
                {
                    result -= m;
                }

                if (direction == Direction.AlwaysUp && isNegativeNumber)
                    return -result;

                return result;
            }
            else if (direction == Direction.Nearest)
            {
                var mod = n % m;
                result = mod >= m / 2d ? n + (m - mod) : n - mod;
            }
            else // Down / AlwaysDown
            {
                var mod = n % m;
                result = n - mod;
            }

            return result * (isNegativeNumber ? -1 : 1);
        }

        public static double ExecuteRounding(double number, double lowerRound, double upperRound, Direction direction, bool isNegativeNumber, bool isNegativeMultiple)
        {
            var result = double.NaN;
            if (direction == Direction.Nearest)
            {
                if ((upperRound - number) > (number - lowerRound))
                    result = lowerRound;
                else
                    result = upperRound;
            }
            else if (direction == Direction.AlwaysUp)
            {
                if(isNegativeMultiple)
                {
                    result = isNegativeNumber ? upperRound : lowerRound;
                }
                else
                {
                    result = isNegativeNumber ? lowerRound : upperRound;
                }
                
            }
            else if (direction == Direction.Up)
            {
                if (isNegativeMultiple)
                {
                    result = lowerRound;
                }
                else
                {
                    result = upperRound;
                }

            }
            else if (direction == Direction.AlwaysDown)
            {
                if (isNegativeMultiple)
                {
                    result = isNegativeNumber ? lowerRound : upperRound;
                }
                else
                {
                    result = isNegativeNumber ? upperRound : lowerRound;
                }
            }
            else
            {
                result = lowerRound;
            }
            return result;
        }


        internal static bool IsInvalidNumberAndSign(double number, double sign)
        {
            return (number > 0d && sign < 0);
        }

        internal static double RoundToSignificantFig(double number, double nSignificantFigures)
        {
            return GetSignificantFigures(number, (int)nSignificantFigures);
        }

        internal static double RoundToSignificantFig(double number, double nSignificantFigures, bool awayFromMidpoint)
        {
            var isNegative = false;
            if(number < 0d)
            {
                number *= -1;
                isNegative = true;
            }
            var nFiguresIntPart = GetNumberOfDigitsIntPart(number);
            var nLeadingZeroDecimals = GetNumberOfLeadingZeroDecimals(number);
            var nFiguresDecimalPart = nSignificantFigures - nFiguresIntPart - nLeadingZeroDecimals;
            if (number < 1d)
            {
                nFiguresDecimalPart -= nLeadingZeroDecimals;
            }
            var tmp = number * System.Math.Pow(10, nFiguresDecimalPart + nLeadingZeroDecimals);
            var e = awayFromMidpoint? tmp + 0.5 : tmp;
            if(awayFromMidpoint)
            { 
                if ((float)e == (float)System.Math.Ceiling(tmp))
                {
                    var f = System.Math.Ceiling(tmp);
                    var h = (int)f - 2;
                    if (h % 2 != 0)
                    {
                        e = e - 1;
                    }
                }
            }
            var intVersion = System.Math.Floor(e);
            double divideBy = System.Math.Pow(10, nFiguresDecimalPart + nLeadingZeroDecimals);
            var result = intVersion / divideBy;
            return isNegative ? result * -1 : result;
        }

        private static readonly double[] _powersOf10 =
        {
            1E0, 1E1, 1E2, 1E3, 1E4, 1E5, 1E6, 1E7, 1E8, 1E9, 1E10, 1E11,
            1E12, 1E13, 1E14, 1E15, 1E16, 1E17, 1E18, 1E19, 1E20, 1E21, 1E22
        };

        /// <summary>
        /// Rounds a number to a number of significant figures (max 15). The number is scaled to an integer
        /// and the rounding error of the scaling is calculated, so no conversion to a string is needed.
        /// </summary>
        internal static double GetSignificantFigures(double number, int numberOfSignificantFigures)
        {
            var value = Math.Abs(number);
            // Larger numbers can't be rounded up.
            if (value == 0d || !(value <= 1.79769313486231E+308)) return number;
            var scale = numberOfSignificantFigures - 1 - (int)Math.Floor(Math.Log10(value));

            var error = 0d;
            ScaleByPowerOf10(ref value, ref error, scale);

            // Log10 can be rounded to the next integer.
            var correction = value < _powersOf10[numberOfSignificantFigures - 1] ? 1 : value >= _powersOf10[numberOfSignificantFigures] ? -1 : 0;
            if (correction != 0)
            {
                ScaleByPowerOf10(ref value, ref error, correction);
                scale += correction;
            }

            var result = Math.Floor(value);
            if (value - result + error >= 0.5) result++;

            error = 0d;
            ScaleByPowerOf10(ref result, ref error, -scale);
            result += error;
            return number < 0d ? -result : result;
        }

        /// <summary>
        /// Multiplies a value by a power of 10 and adds the rounding error to <paramref name="error"/>.
        /// </summary>
        private static void ScaleByPowerOf10(ref double value, ref double error, int scale)
        {
            for (var remaining = scale; remaining != 0;)
            {
                var step = Math.Min(Math.Abs(remaining), 22);
                var power = _powersOf10[step];
                if (remaining > 0)
                {
                    var product = value * power;
                    error = error * power + GetProductError(value, power, product);
                    value = product;
                    remaining -= step;
                }
                else
                {
                    var quotient = value / power;
                    var product = quotient * power;
                    error = (value - product - GetProductError(quotient, power, product) + error) / power;
                    value = quotient;
                    remaining += step;
                }
            }
        }

        private static double GetProductError(double x, double y, double product)
        {
            // Avoids overflow
            const double factor = 18446744073709551616d; // 2^64
            if (product > 1E300) return GetProductError(x / factor, y, product / factor) * factor;

            const double split = 134217729d; // 2^27 + 1
            var t = split * x;
            var xHigh = t - (t - x);
            var xLow = x - xHigh;
            t = split * y;
            var yHigh = t - (t - y);
            var yLow = y - yHigh;
            return ((xHigh * yHigh - product) + xHigh * yLow + xLow * yHigh) + xLow * yLow;
        }

        /// <summary>
        /// Compares two numbers with 15 significant figures, as Excel does.
        /// </summary>
        internal static int CompareNumbers(double x, double y)
        {
            if (x == y) return 0;
            if (Math.Abs(x - y) <= Math.Abs(y) * 2E-14)
            {
                x = GetSignificantFigures(x, 15);
                y = GetSignificantFigures(y, 15);
            }
            return x.CompareTo(y);
        }

        /// <summary>
        /// Less accurate than <see cref="RoundToSignificantFig(double, double)"/>. Used by pivot tables only, to keep their results unchanged.
        /// </summary>
        internal static double RoundToSignificantFigLegacy(double number, int numberOfSignificantFigures)
        {
            double wholeNumberPart = Math.Floor(Math.Log10(Math.Abs(number)));
            double adjust = Math.Pow(10, wholeNumberPart);
            if (number == 0.0) return 0.0;
            else
            {
                try
                {
                    double product = adjust * Math.Round(number / adjust, numberOfSignificantFigures, MidpointRounding.AwayFromZero);
                    if ((int)wholeNumberPart >= numberOfSignificantFigures)
                    {
                        return Math.Round(product, 0, MidpointRounding.AwayFromZero);
                    }
                    return (double)Decimal.Round((Decimal)product, Math.Min(numberOfSignificantFigures - (int)wholeNumberPart, 28), MidpointRounding.AwayFromZero);
                }
                catch 
                {
                    return number;
                }
            }
        }

        /// <summary>
        /// Count the number of digits left of the decimal point
        /// </summary>
        /// <param name="n"></param>
        /// <returns></returns>
        internal static double GetNumberOfDigitsIntPart(double n)
        {
            var tmp = n;
            int nFiguresIntPart;
            for (nFiguresIntPart = 0; tmp >= 1; ++nFiguresIntPart)
                tmp = tmp / 10;
            return nFiguresIntPart;
        }

        private static double GetNumberOfLeadingZeroDecimals(double n)
        {
            if (n == 0) return 0;
            var tmp = n;
            var result = 0;
            while (tmp < 1d)
            {
                tmp *= 10;
                result++;
            }
            return result - 1;
        }
    }
}
