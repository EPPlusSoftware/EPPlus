/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB.
  This software is licensed under PolyForm Noncommercial License 1.0.0
  and may only be used for noncommercial purposes
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  02/10/2023         EPPlus Software AB       Initial release EPPlus 6.2
  12/02/2026         EPPlus Software AB       Parse the ext elements by tag instead of by string offsets, to support namespace prefixes and nested elements
 *************************************************************************************************/
using OfficeOpenXml.Core.Worksheet.XmlWriter;
using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeOpenXml.ExcelXMLWriter
{
    /// <summary>
    /// Keeps the ext elements of the worksheet's extLst element, so EPPlus can insert or replace its own ext elements
    /// and write the other ones back unchanged.
    /// </summary>
    internal class ExtLstHelper
    {
        private static readonly Regex _uriAttribute = new Regex("\\suri\\s*=\\s*(\"([^\"]*)\"|'([^']*)')", RegexOptions.CultureInvariant);

        private readonly List<ExtItem> _exts = new List<ExtItem>();
        private string _startTag = null;
        private string _endTag = null;

        internal int extCount { get { return _exts.Count; } }

        /// <summary>
        /// Reads the ext elements of the worksheet's extLst element.
        /// </summary>
        /// <param name="xml">The worksheet xml</param>
        /// <param name="ws">The worksheet</param>
        public ExtLstHelper(string xml, ExcelWorksheet ws)
        {
            int start = 0, end = 0;
            GetBlock.Pos(xml, "extLst", ref start, ref end);
            ParseExtLst(xml, start, end);
        }

        /// <summary>
        /// Reads the ext elements of the extLst element at the block [<paramref name="start"/>, <paramref name="end"/>) in the xml.
        /// Use the position located by the worksheet writer, so the extLst of the worksheet is used and not one further down in the tree.
        /// </summary>
        /// <param name="xml">The worksheet xml</param>
        /// <param name="start">The start position of the extLst element, or -1 if there is none.</param>
        /// <param name="end">The position after the end of the extLst element</param>
        internal ExtLstHelper(string xml, int start, int end)
        {
            ParseExtLst(xml, start, end);
        }

        private void ParseExtLst(string xml, int start, int end)
        {
            if (start < 0 || end <= start)
            {
                return;
            }

            var pos = start;
            if (!GetBlock.TryReadTag(xml, ref pos, out var extLstTag) || extLstTag.IsEndTag)
            {
                return;
            }

            var qualifiedName = xml.Substring(extLstTag.NameStart, extLstTag.NameEnd - extLstTag.NameStart);
            if (extLstTag.IsSelfClosing)
            {
                //Keep any attributes, for example namespace declarations, but turn <x:extLst .../> into <x:extLst ...>.
                var tag = xml.Substring(extLstTag.Start, extLstTag.End - extLstTag.Start);
                _startTag = tag.Substring(0, tag.Length - 2).TrimEnd() + ">";
                _endTag = $"</{qualifiedName}>";
                return;
            }

            _startTag = xml.Substring(extLstTag.Start, extLstTag.End - extLstTag.Start);
            _endTag = $"</{qualifiedName}>";

            foreach (var child in GetBlock.GetChildElements(xml, start, end))
            {
                //Only ext elements are valid in an extLst. Anything else is kept as it is, without a uri.
                var uri = child.LocalName == "ext" ? GetUri(child.StartTag) : null;
                _exts.Add(new ExtItem(uri, child.Xml));
            }
        }

        private static string GetUri(string startTag)
        {
            var m = _uriAttribute.Match(startTag);
            if (!m.Success) return null;
            return m.Groups[2].Success ? m.Groups[2].Value : m.Groups[3].Value;
        }

        /// <summary>
        /// Inserts an ext element. If an ext with the same uri already exists, it is replaced in place.
        /// </summary>
        /// <param name="uri">The uri of the ext element</param>
        /// <param name="content">The ext element xml. Nothing is inserted if empty.</param>
        /// <param name="uriOfNodeBefore">The uri of the ext element to insert after. If blank, the content is inserted as the first ext.
        /// If the uri does not exist, the content is added last.</param>
        internal void InsertExt(string uri, string content, string uriOfNodeBefore)
        {
            if (string.IsNullOrEmpty(content))
            {
                return;
            }

            var existingIndex = IndexOf(uri);
            if (existingIndex >= 0)
            {
                _exts[existingIndex] = new ExtItem(uri, content);
                return;
            }

            int insertAt;
            if (string.IsNullOrEmpty(uriOfNodeBefore))
            {
                insertAt = 0;
            }
            else
            {
                var indexOfNodeBefore = IndexOf(uriOfNodeBefore);
                insertAt = indexOfNodeBefore < 0 ? _exts.Count : indexOfNodeBefore + 1;
            }
            _exts.Insert(insertAt, new ExtItem(uri, content));
        }

        private int IndexOf(string uri)
        {
            if (string.IsNullOrEmpty(uri)) return -1;
            for (var i = 0; i < _exts.Count; i++)
            {
                if (string.Equals(_exts[i].Uri, uri, StringComparison.OrdinalIgnoreCase))
                {
                    return i;
                }
            }
            return -1;
        }

        /// <summary>
        /// Returns the whole extLst element.
        /// </summary>
        /// <param name="prefix">The namespace prefix of the main schema, including the colon. Used when the worksheet had no extLst element.</param>
        internal string GetWholeExtLst(string prefix)
        {
            var sb = new StringBuilder();
            sb.Append(_startTag ?? $"<{prefix}extLst>");
            foreach (var ext in _exts)
            {
                sb.Append(ext.Xml);
            }
            sb.Append(_endTag ?? $"</{prefix}extLst>");
            return sb.ToString();
        }

        private class ExtItem
        {
            internal ExtItem(string uri, string xml)
            {
                Uri = uri;
                Xml = xml;
            }
            internal string Uri { get; }
            internal string Xml { get; }
        }
    }
}
