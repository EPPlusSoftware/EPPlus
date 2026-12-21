/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  21/12/2026         EPPlus Software AB           Svg output validation for tests
 *************************************************************************************************/
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace EPPlus.DrawingRenderer.Tests
{
    /// <summary>
    /// Checks that hold for every svg the renderer writes, whatever the drawing:
    /// the svg is well-formed xml with an svg root, the viewBox has a positive size,
    /// numeric attributes hold plain numbers (no NaN, Infinity, exponents or decimal commas),
    /// ids are unique and every local reference (url(#id), href="#id") points to an existing id.
    /// </summary>
    public static class SvgAssert
    {
        public static readonly XNamespace SvgNs = "http://www.w3.org/2000/svg";
        static readonly XNamespace XLinkNs = "http://www.w3.org/1999/xlink";

        // A number as the renderer writes it: optional minus, digits with optional decimals. No exponent.
        const string NumberPattern = @"-?(?:\d+(?:\.\d*)?|\.\d+)";
        const string UnitPattern = @"(?:px|pt|pc|in|cm|mm|em|ex|%|vw|vh|vmin|vmax|deg)?";

        static readonly Regex _singleNumber = new Regex("^" + NumberPattern + UnitPattern + "$", RegexOptions.Compiled);
        // One token of a list. Adjacent numbers without a separator ("10-5", "1.5.5") are valid svg.
        static readonly Regex _listToken = new Regex("^(?:" + NumberPattern + ")+" + UnitPattern + "$", RegexOptions.Compiled);
        static readonly Regex _listSeparators = new Regex(@"[\s,()]+", RegexOptions.Compiled);
        static readonly Regex _transformFunctions = new Regex(@"\b(?:matrix|translate|scale|rotate|skewX|skewY)\b", RegexOptions.Compiled);
        static readonly Regex _pathCommands = new Regex(@"[MmLlHhVvCcSsQqTtAaZz]", RegexOptions.Compiled);
        static readonly Regex _nonFinite = new Regex(@"(?<![A-Za-z])(?:NaN|Infinity)|∞", RegexOptions.Compiled);
        // NaN or Infinity in a list attribute, where it can follow a path command letter ("LNaN").
        static readonly Regex _nonFiniteToken = new Regex(@"-?(?:NaN|Infinity)|∞", RegexOptions.Compiled);
        static readonly Regex _number = new Regex(NumberPattern, RegexOptions.Compiled);
        static readonly Regex _urlReference = new Regex(@"url\(\s*['""]?#([^'""\)\s]+)", RegexOptions.Compiled);

        /// <summary>Attributes that hold a single length or number.</summary>
        static readonly HashSet<string> _singleNumberAttributes = new HashSet<string>(StringComparer.Ordinal)
        {
            "x1", "y1", "x2", "y2", "cx", "cy", "r", "rx", "ry", "fx", "fy",
            "width", "height", "stroke-width", "stroke-miterlimit", "stroke-dashoffset",
            "opacity", "fill-opacity", "stroke-opacity", "stop-opacity", "flood-opacity",
            "offset", "textLength", "font-size", "refX", "refY", "markerWidth", "markerHeight"
        };

        /// <summary>Attributes that hold a list of numbers, or numbers mixed with path commands or transform functions.</summary>
        static readonly HashSet<string> _numberListAttributes = new HashSet<string>(StringComparer.Ordinal)
        {
            "x", "y", "dx", "dy", "rotate", "points", "viewBox", "stroke-dasharray", "stdDeviation",
            "d", "transform", "gradientTransform", "patternTransform"
        };

        /// <summary>Keywords allowed instead of a number in a numeric attribute.</summary>
        static readonly HashSet<string> _keywords = new HashSet<string>(StringComparer.Ordinal)
        {
            "none", "auto", "inherit", "normal", "auto-start-reverse"
        };

        /// <summary>
        /// Asserts that the svg passes all checks and returns it parsed.
        /// </summary>
        /// <param name="svg">The svg</param>
        /// <param name="context">A name for the svg, used in the failure messages, for example the drawing name.</param>
        public static XDocument IsValid(string? svg, string? context = null)
        {
            var doc = IsWellFormed(svg, context);
            HasSvgRoot(doc, context);
            HasValidViewBox(doc, context);
            HasValidNumbers(doc, context);
            HasUniqueIds(doc, context);
            HasResolvableReferences(doc, context);
            return doc;
        }

        /// <summary>
        /// Asserts that the svg is well-formed xml and returns it parsed.
        /// </summary>
        public static XDocument IsWellFormed(string? svg, string? context = null)
        {
            Assert.IsFalse(string.IsNullOrWhiteSpace(svg), Prefix(context) + "The svg is empty.");
            try
            {
                return XDocument.Parse(svg!, LoadOptions.SetLineInfo);
            }
            catch (XmlException ex)
            {
                Assert.Fail(Prefix(context) + "The svg is not well-formed xml: " + ex.Message + Environment.NewLine + Excerpt(svg!, ex.LineNumber, ex.LinePosition));
                throw; // Not reached.
            }
        }

        /// <summary>
        /// Asserts that the root element is an svg element in the svg namespace.
        /// </summary>
        public static void HasSvgRoot(XDocument doc, string? context = null)
        {
            Assert.IsNotNull(doc.Root, Prefix(context) + "The svg has no root element.");
            Assert.AreEqual(SvgNs + "svg", doc.Root!.Name, Prefix(context) + "The root element is not an svg element in the svg namespace.");
        }

        /// <summary>
        /// Asserts that the root has a viewBox with four finite numbers and a positive width and height.
        /// </summary>
        public static void HasValidViewBox(XDocument doc, string? context = null)
        {
            var viewBox = GetViewBox(doc, context);
            Assert.IsTrue(viewBox.Width > 0 && viewBox.Height > 0,
                Prefix(context) + $"The viewBox has no area: {viewBox.Width} x {viewBox.Height}.");
        }

        /// <summary>
        /// Returns the viewBox of the root element. Fails if it is missing or malformed.
        /// </summary>
        public static (double X, double Y, double Width, double Height) GetViewBox(XDocument doc, string? context = null)
        {
            var value = (string?)doc.Root?.Attribute("viewBox");
            Assert.IsNotNull(value, Prefix(context) + "The root svg element has no viewBox.");
            var parts = value!.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
            Assert.AreEqual(4, parts.Length, Prefix(context) + $"The viewBox '{value}' does not have four numbers.");
            var numbers = new double[4];
            for (int i = 0; i < 4; i++)
            {
                Assert.IsTrue(_singleNumber.IsMatch(parts[i]) && double.TryParse(parts[i], NumberStyles.Float, CultureInfo.InvariantCulture, out numbers[i]),
                    Prefix(context) + $"The viewBox '{value}' holds an invalid number '{parts[i]}'.");
            }
            return (numbers[0], numbers[1], numbers[2], numbers[3]);
        }

        /// <summary>
        /// Asserts that numeric attributes hold plain numbers, and that no attribute or inline style holds NaN or Infinity.
        /// A decimal comma, as written by a culture such as sv-SE, fails in single number attributes.
        /// In lists the comma is a valid separator, so decimal commas there are only found by rendering under another culture
        /// and comparing the output (see SvgCultureTests).
        /// </summary>
        public static void HasValidNumbers(XDocument doc, string? context = null)
        {
            var errors = new List<string>();
            foreach (var element in doc.Descendants())
            {
                foreach (var attribute in element.Attributes())
                {
                    if (attribute.IsNamespaceDeclaration) continue;
                    var name = attribute.Name.LocalName;
                    var value = attribute.Value.Trim();

                    if (_singleNumberAttributes.Contains(name))
                    {
                        if (value.Length == 0 || _keywords.Contains(value) || _singleNumber.IsMatch(value)) continue;
                        errors.Add(Describe(element, attribute, "is not a number"));
                    }
                    else if (_numberListAttributes.Contains(name))
                    {
                        if (value.Length == 0 || _keywords.Contains(value)) continue;
                        var bad = GetInvalidListTokens(name, value);
                        if (bad.Count > 0) errors.Add(Describe(element, attribute, "holds invalid numbers: " + string.Join(" ", bad)));
                    }
                    else if (name == "style" && _nonFinite.IsMatch(value))
                    {
                        errors.Add(Describe(element, attribute, "holds NaN or Infinity"));
                    }
                }
            }
            if (errors.Count > 0)
            {
                Assert.Fail(Prefix(context) + $"{errors.Count} attribute(s) with invalid numbers:" + Environment.NewLine + Join(errors));
            }
        }

        /// <summary>
        /// Asserts that no two elements have the same id.
        /// </summary>
        public static void HasUniqueIds(XDocument doc, string? context = null)
        {
            var duplicates = doc.Descendants()
                .Select(e => (string?)e.Attribute("id"))
                .OfType<string>()
                .GroupBy(id => id, StringComparer.Ordinal)
                .Where(g => g.Count() > 1)
                .Select(g => $"'{g.Key}' x{g.Count()}")
                .ToList();
            if (duplicates.Count > 0)
            {
                Assert.Fail(Prefix(context) + "Duplicate ids: " + string.Join(", ", duplicates));
            }
        }

        /// <summary>
        /// Asserts that every url(#id) in attributes and style elements, and every href="#id", points to an element in the svg.
        /// </summary>
        public static void HasResolvableReferences(XDocument doc, string? context = null)
        {
            var ids = new HashSet<string>(doc.Descendants().Select(e => (string?)e.Attribute("id")).OfType<string>(), StringComparer.Ordinal);
            var missing = new List<string>();
            foreach (var element in doc.Descendants())
            {
                foreach (var attribute in element.Attributes())
                {
                    if (attribute.IsNamespaceDeclaration) continue;
                    var isHref = attribute.Name.LocalName == "href" && (attribute.Name.Namespace == XNamespace.None || attribute.Name.Namespace == XLinkNs);
                    if (isHref && attribute.Value.StartsWith("#", StringComparison.Ordinal))
                    {
                        var id = attribute.Value.Substring(1);
                        if (!ids.Contains(id)) missing.Add(Describe(element, attribute, $"points to the missing id '{id}'"));
                        continue;
                    }
                    foreach (Match m in _urlReference.Matches(attribute.Value))
                    {
                        if (!ids.Contains(m.Groups[1].Value)) missing.Add(Describe(element, attribute, $"points to the missing id '{m.Groups[1].Value}'"));
                    }
                }
                if (element.Name.LocalName == "style")
                {
                    foreach (Match m in _urlReference.Matches(element.Value))
                    {
                        if (!ids.Contains(m.Groups[1].Value)) missing.Add($"<style> points to the missing id '{m.Groups[1].Value}'");
                    }
                }
            }
            if (missing.Count > 0)
            {
                Assert.Fail(Prefix(context) + "Unresolved references:" + Environment.NewLine + Join(missing));
            }
        }

        /// <summary>
        /// Asserts that every number in the geometry attributes (coordinates, sizes, paths, points, transforms)
        /// is within <paramref name="limit"/> of zero. Catches coordinates that blow up, such as a division by a value near zero.
        /// </summary>
        public static void CoordinatesWithin(XDocument doc, double limit, string? context = null)
        {
            var errors = new List<string>();
            foreach (var element in doc.Descendants())
            {
                foreach (var attribute in element.Attributes())
                {
                    var name = attribute.Name.LocalName;
                    if (!IsGeometryAttribute(name)) continue;
                    foreach (Match m in _number.Matches(attribute.Value))
                    {
                        if (double.TryParse(m.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && Math.Abs(v) > limit)
                        {
                            errors.Add(Describe(element, attribute, $"holds {m.Value}, outside +/-{limit.ToString(CultureInfo.InvariantCulture)}"));
                            break;
                        }
                    }
                }
            }
            if (errors.Count > 0)
            {
                Assert.Fail(Prefix(context) + "Coordinates out of range:" + Environment.NewLine + Join(errors));
            }
        }

        /// <summary>
        /// Asserts that two svgs are identical and reports the first difference with the text around it.
        /// </summary>
        public static void AreIdentical(string expected, string actual, string? context = null)
        {
            if (string.Equals(expected, actual, StringComparison.Ordinal)) return;
            int i = 0;
            int n = Math.Min(expected.Length, actual.Length);
            while (i < n && expected[i] == actual[i]) i++;
            int start = Math.Max(0, i - 60);
            Assert.Fail(Prefix(context) + $"The svgs differ at position {i} (lengths {expected.Length} and {actual.Length})." + Environment.NewLine +
                "Expected: ..." + Slice(expected, start, 140) + "..." + Environment.NewLine +
                "Actual:   ..." + Slice(actual, start, 140) + "...");
        }

        /// <summary>
        /// Elements of the given local name in the svg namespace.
        /// </summary>
        public static IEnumerable<XElement> Elements(XDocument doc, string localName)
        {
            return doc.Descendants(SvgNs + localName);
        }

        // -----------------------------------------------------------------------------------------

        static bool IsGeometryAttribute(string name)
        {
            switch (name)
            {
                case "x": case "y": case "x1": case "y1": case "x2": case "y2":
                case "cx": case "cy": case "r": case "rx": case "ry":
                case "width": case "height": case "d": case "points": case "transform":
                    return true;
                default:
                    return false;
            }
        }

        static List<string> GetInvalidListTokens(string name, string value)
        {
            // Non-finite values first, so the "a" in NaN is not taken for an arc command below.
            var bad = _nonFiniteToken.Matches(value).Cast<Match>().Select(m => m.Value).ToList();
            var s = _nonFiniteToken.Replace(value, " ");
            if (name == "d")
            {
                s = _pathCommands.Replace(s, " ");
            }
            else if (name.EndsWith("ransform", StringComparison.Ordinal))
            {
                s = _transformFunctions.Replace(s, " ");
            }
            foreach (var token in _listSeparators.Split(s))
            {
                if (token.Length == 0 || _keywords.Contains(token)) continue;
                if (!_listToken.IsMatch(token)) bad.Add(token);
            }
            return bad;
        }

        static string Describe(XElement element, XAttribute attribute, string problem)
        {
            var id = (string?)element.Attribute("id");
            var where = ((IXmlLineInfo)element).HasLineInfo() ? $" (line {((IXmlLineInfo)element).LineNumber})" : "";
            var value = attribute.Value.Length > 120 ? attribute.Value.Substring(0, 120) + "..." : attribute.Value;
            return $"<{element.Name.LocalName}{(id != null ? " id='" + id + "'" : "")}>{where} {attribute.Name.LocalName}=\"{value}\" {problem}";
        }

        static string Join(List<string> lines)
        {
            const int max = 20;
            var sb = new StringBuilder();
            foreach (var line in lines.Take(max)) sb.AppendLine("  " + line);
            if (lines.Count > max) sb.AppendLine($"  ... and {lines.Count - max} more");
            return sb.ToString();
        }

        static string Prefix(string? context)
        {
            return string.IsNullOrEmpty(context) ? "" : "[" + context + "] ";
        }

        static string Slice(string s, int start, int length)
        {
            if (start >= s.Length) return "";
            return s.Substring(start, Math.Min(length, s.Length - start));
        }

        static string Excerpt(string svg, int line, int position)
        {
            var lines = svg.Split('\n');
            if (line < 1 || line > lines.Length) return "";
            var text = lines[line - 1];
            int start = Math.Max(0, position - 60);
            return "Near: ..." + Slice(text, start, 120) + "...";
        }
    }
}
