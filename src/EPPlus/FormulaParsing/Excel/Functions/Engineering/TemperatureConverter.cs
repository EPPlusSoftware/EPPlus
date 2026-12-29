namespace OfficeOpenXml.FormulaParsing.Excel.Functions.Engineering
{
    /// <summary>
    /// Handles the temperature scales where zero isn't absolute zero. The other scales are part of <see cref="Conversions"/>.
    /// </summary>
    internal static class TemperatureConverter
    {
        private const double ZeroCelsiusInKelvin = 273.15;

        public static bool HasOffset(string unit)
        {
            return GetScale(unit) != null;
        }

        public static bool IsSameScale(string unit1, string unit2)
        {
            var scale = GetScale(unit1);
            return scale != null && scale == GetScale(unit2);
        }

        public static double ToCelsius(double number, string unit)
        {
            switch (GetScale(unit))
            {
                case "F":
                    return (number - 32) * 5 / 9;
                case "Reau":
                    return number * 5 / 4;
                default:
                    return number;
            }
        }

        public static double FromCelsius(double celsius, string unit)
        {
            switch (GetScale(unit))
            {
                case "F":
                    return celsius * 9 / 5 + 32;
                case "Reau":
                    return celsius * 4 / 5;
                default:
                    return celsius;
            }
        }

        public static double KelvinToCelsius(double kelvin)
        {
            return kelvin - ZeroCelsiusInKelvin;
        }

        public static double CelsiusToKelvin(double celsius)
        {
            return celsius + ZeroCelsiusInKelvin;
        }

        private static string GetScale(string unit)
        {
            switch (unit)
            {
                case "C":
                case "cel":
                    return "C";
                case "F":
                case "fah":
                    return "F";
                case "Reau":
                    return "Reau";
                default:
                    return null;
            }
        }
    }
}
