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
  12/02/2026         EPPlus Software AB       Match elements by name and depth instead of by substring
 *************************************************************************************************/
using System;
using System.Collections.Generic;
using System.IO;

namespace OfficeOpenXml.Core.Worksheet.XmlWriter
{
    /// <summary>
    /// Locates elements in the serialized worksheet xml.
    /// The xml is scanned tag by tag, so element names are matched exactly (with any namespace prefix)
    /// and text inside attribute values, comments and CDATA sections is never matched.
    /// </summary>
    internal static class GetBlock
    {
        /// <summary>
        /// Finds the first child element of the root element with the local name <paramref name="tag"/>,
        /// that starts at or after <paramref name="start"/>.
        /// Elements with the same name further down in the tree, for example the extLst of a sheetView, are ignored.
        /// </summary>
        /// <param name="xml">The xml</param>
        /// <param name="tag">The local name of the element, without prefix</param>
        /// <param name="start">In: The position to start searching from. Out: The start position of the element, or -1 if not found.</param>
        /// <param name="end">Out: The position after the end of the element, or -1 if not found.</param>
        internal static void Pos(string xml, string tag, ref int start, ref int end)
        {
            var searchFrom = start < 0 ? 0 : start;
            var depth = 0;          //0 = outside the root element, 1 = children of the root element.
            var blockStart = -1;
            var blockDepth = 0;
            var i = 0;
            while (TryReadTag(xml, ref i, out var tagInfo))
            {
                if (tagInfo.IsEndTag)
                {
                    depth--;
                    if (blockStart >= 0 && depth == blockDepth && LocalNameEquals(xml, tagInfo, tag))
                    {
                        start = blockStart;
                        end = tagInfo.End;
                        return;
                    }
                }
                else
                {
                    if (blockStart < 0 && depth == 1 && tagInfo.Start >= searchFrom && LocalNameEquals(xml, tagInfo, tag))
                    {
                        if (tagInfo.IsSelfClosing)
                        {
                            start = tagInfo.Start;
                            end = tagInfo.End;
                            return;
                        }
                        blockStart = tagInfo.Start;
                        blockDepth = depth;
                    }
                    if (!tagInfo.IsSelfClosing) depth++;
                }
            }

            if (blockStart >= 0)
            {
                throw new InvalidDataException($"The end tag of the {tag} element was not found in the worksheet xml.");
            }
            start = -1;
            end = -1;
        }

        /// <summary>
        /// Returns the direct child elements of the element in the block [<paramref name="start"/>, <paramref name="end"/>).
        /// </summary>
        /// <param name="xml">The xml</param>
        /// <param name="start">The start position of the parent element</param>
        /// <param name="end">The position after the end of the parent element</param>
        /// <returns>The child elements in document order</returns>
        internal static List<XmlElementBlock> GetChildElements(string xml, int start, int end)
        {
            var children = new List<XmlElementBlock>();
            var i = start;
            if (!TryReadTag(xml, ref i, out var parent) || parent.IsEndTag || parent.IsSelfClosing)
            {
                return children;
            }

            var depth = 0;
            var childStart = -1;
            XmlTagInfo childTag = default;
            while (i < end && TryReadTag(xml, ref i, out var tagInfo))
            {
                if (tagInfo.IsEndTag)
                {
                    if (depth == 0) break; //The end tag of the parent.
                    depth--;
                    if (depth == 0)
                    {
                        children.Add(new XmlElementBlock(xml, childTag, childStart, tagInfo.End));
                    }
                }
                else
                {
                    if (depth == 0)
                    {
                        if (tagInfo.IsSelfClosing)
                        {
                            children.Add(new XmlElementBlock(xml, tagInfo, tagInfo.Start, tagInfo.End));
                            continue;
                        }
                        childStart = tagInfo.Start;
                        childTag = tagInfo;
                    }
                    if (!tagInfo.IsSelfClosing) depth++;
                }
            }
            return children;
        }

        /// <summary>
        /// Reads the next element tag from position <paramref name="pos"/>.
        /// Comments, CDATA sections, processing instructions and declarations are skipped.
        /// </summary>
        internal static bool TryReadTag(string xml, ref int pos, out XmlTagInfo tagInfo)
        {
            tagInfo = default;
            while (pos < xml.Length)
            {
                var lt = xml.IndexOf('<', pos);
                if (lt < 0 || lt + 1 >= xml.Length)
                {
                    pos = xml.Length;
                    return false;
                }

                if (string.CompareOrdinal(xml, lt, "<!--", 0, 4) == 0)
                {
                    pos = SkipPast(xml, lt + 4, "-->");
                    continue;
                }
                if (string.CompareOrdinal(xml, lt, "<![CDATA[", 0, 9) == 0)
                {
                    pos = SkipPast(xml, lt + 9, "]]>");
                    continue;
                }
                if (xml[lt + 1] == '?')
                {
                    pos = SkipPast(xml, lt + 2, "?>");
                    continue;
                }
                if (xml[lt + 1] == '!')
                {
                    pos = SkipPast(xml, lt + 2, ">");
                    continue;
                }

                var isEndTag = xml[lt + 1] == '/';
                var nameStart = isEndTag ? lt + 2 : lt + 1;
                var nameEnd = nameStart;
                while (nameEnd < xml.Length && !IsNameTerminator(xml[nameEnd]))
                {
                    nameEnd++;
                }

                var gt = FindTagEnd(xml, nameEnd);
                if (gt < 0)
                {
                    throw new InvalidDataException($"Unterminated tag at position {lt} in the worksheet xml.");
                }

                var isSelfClosing = !isEndTag && xml[gt - 1] == '/';
                tagInfo = new XmlTagInfo(lt, gt + 1, nameStart, nameEnd, isEndTag, isSelfClosing);
                pos = gt + 1;
                return true;
            }
            return false;
        }

        private static bool IsNameTerminator(char c)
        {
            return c == '>' || c == '/' || char.IsWhiteSpace(c);
        }

        /// <summary>
        /// Returns the position of the '>' that closes the tag. '>' is allowed unescaped inside attribute values, so quotes are respected.
        /// </summary>
        private static int FindTagEnd(string xml, int pos)
        {
            char quote = '\0';
            for (var i = pos; i < xml.Length; i++)
            {
                var c = xml[i];
                if (quote != '\0')
                {
                    if (c == quote) quote = '\0';
                }
                else if (c == '"' || c == '\'')
                {
                    quote = c;
                }
                else if (c == '>')
                {
                    return i;
                }
            }
            return -1;
        }

        private static int SkipPast(string xml, int pos, string terminator)
        {
            var ix = xml.IndexOf(terminator, pos, StringComparison.Ordinal);
            return ix < 0 ? xml.Length : ix + terminator.Length;
        }

        private static bool LocalNameEquals(string xml, XmlTagInfo tagInfo, string localName)
        {
            var colon = xml.IndexOf(':', tagInfo.NameStart, tagInfo.NameEnd - tagInfo.NameStart);
            var localStart = colon < 0 ? tagInfo.NameStart : colon + 1;
            var length = tagInfo.NameEnd - localStart;
            return length == localName.Length && string.CompareOrdinal(xml, localStart, localName, 0, length) == 0;
        }

        internal struct XmlTagInfo
        {
            internal XmlTagInfo(int start, int end, int nameStart, int nameEnd, bool isEndTag, bool isSelfClosing)
            {
                Start = start;
                End = end;
                NameStart = nameStart;
                NameEnd = nameEnd;
                IsEndTag = isEndTag;
                IsSelfClosing = isSelfClosing;
            }
            /// <summary>Position of the '&lt;'</summary>
            internal int Start { get; }
            /// <summary>Position after the '&gt;'</summary>
            internal int End { get; }
            internal int NameStart { get; }
            internal int NameEnd { get; }
            internal bool IsEndTag { get; }
            internal bool IsSelfClosing { get; }
        }

        internal class XmlElementBlock
        {
            internal XmlElementBlock(string xml, XmlTagInfo startTag, int start, int end)
            {
                var name = xml.Substring(startTag.NameStart, startTag.NameEnd - startTag.NameStart);
                var colon = name.IndexOf(':');
                QualifiedName = name;
                LocalName = colon < 0 ? name : name.Substring(colon + 1);
                StartTag = xml.Substring(startTag.Start, startTag.End - startTag.Start);
                Xml = xml.Substring(start, end - start);
                IsSelfClosing = startTag.IsSelfClosing;
            }
            internal string QualifiedName { get; }
            internal string LocalName { get; }
            /// <summary>The start tag including attributes</summary>
            internal string StartTag { get; }
            /// <summary>The whole element</summary>
            internal string Xml { get; }
            internal bool IsSelfClosing { get; }
        }
    }
}
