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
using System.Globalization;

namespace EPPlus.DrawingRenderer
{
    /// <summary>
    /// Writes the numbers of an svg (coordinates, sizes, transforms) rounded to the number of decimals in
    /// <see cref="Svg.SvgRenderOptions.CoordinateDecimals"/>. The decimals are set for the duration of a render with <see cref="Begin(int)"/>.
    /// </summary>
    internal static class SvgNumberFormat
    {
        internal const int DefaultDecimals = 3;
        internal const int MaxDecimals = 15;

        [ThreadStatic]
        static int? _decimals;

        static readonly string[] _formats = CreateFormats();

        private static string[] CreateFormats()
        {
            var formats = new string[MaxDecimals + 1];
            formats[0] = "0";
            for (int i = 1; i <= MaxDecimals; i++)
            {
                formats[i] = "0." + new string('#', i);
            }
            return formats;
        }

        /// <summary>
        /// The number of decimals used on the current thread. <see cref="DefaultDecimals"/> outside a render.
        /// </summary>
        internal static int Decimals
        {
            get
            {
                return _decimals ?? DefaultDecimals;
            }
        }

        /// <summary>
        /// Sets the number of decimals until the returned object is disposed.
        /// </summary>
        internal static IDisposable Begin(int decimals)
        {
            var scope = new Scope(_decimals);
            _decimals = Math.Max(0, Math.Min(MaxDecimals, decimals));
            return scope;
        }

        /// <summary>
        /// Converts points to pixels and formats the value for svg.
        /// </summary>
        internal static string ToSvgPixels(this double points)
        {
            return ToSvgNumber(points / 72D * 96D);
        }

        /// <summary>
        /// Formats a value for svg, rounded to <see cref="Decimals"/> without trailing zeros.
        /// </summary>
        internal static string ToSvgNumber(this double value)
        {
            if (double.IsNaN(value) || double.IsInfinity(value))
            {
                return value.ToString(CultureInfo.InvariantCulture);
            }
            var decimals = Decimals;
            var rounded = Math.Round(value, decimals, MidpointRounding.AwayFromZero);
            if (rounded == 0D) rounded = 0D; //Avoids "-0".
            return rounded.ToString(_formats[decimals], CultureInfo.InvariantCulture);
        }

        private sealed class Scope : IDisposable
        {
            readonly int? _previous;
            bool _disposed;
            internal Scope(int? previous)
            {
                _previous = previous;
            }
            public void Dispose()
            {
                if (_disposed) return;
                _decimals = _previous;
                _disposed = true;
            }
        }
    }
}
