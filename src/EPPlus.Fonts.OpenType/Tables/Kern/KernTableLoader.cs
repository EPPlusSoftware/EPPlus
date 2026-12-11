/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  10/07/2025         EPPlus Software AB           EPPlus.Fonts.OpenType 1.0
 *************************************************************************************************/
using System;
using System.Collections.Generic;

namespace EPPlus.Fonts.OpenType.Tables.Kern
{
    internal class KernTableLoader : TableLoader<KernTable>
    {
        public KernTableLoader(TableLoaderSettings settings) : base(settings, TableNames.Kern)
        {
            _settings = settings;
        }

        private readonly TableLoaderSettings _settings;

        protected override KernTable LoadInternal()
        {
            // The legacy kern table is optional: if it exceeds the read budget it is ignored with a warning.
            return LoadWithReadBudget(LoadKernTable, _settings);
        }

        private KernTable LoadKernTable()
        {
            var v = _reader.ReadUInt16BigEndian();
            var nt = _reader.ReadUInt16BigEndian();
            var table = new KernTable
            {
                version = v,
                numberOfFormat0Tables = Convert.ToUInt16(nt)
            };
            var subTables = new List<KernSubTable>();
            var nextTablePos = _reader.BaseStream.Position;
            ushort nPairs = 0;
            for (var x = 0; x < table.numberOfFormat0Tables; x++)
            {
                var subTable = new KernSubTable
                {
                    version = _reader.ReadUInt16BigEndian(),
                    length = _reader.ReadUInt16BigEndian(),
                    coverage = new KernCoverage(_reader)
                };
                nextTablePos += subTable.length;
                if(subTable.coverage.Format == 0)
                {
                    var format0Table = new KernSubTableFormat0(_reader);
                    if (format0Table.nPairs > 0)
                    {
                        var pairs = new KerningPair[format0Table.nPairs];
                        for(var pIx = 0; pIx < format0Table.nPairs; pIx++)
                        {
                            pairs[pIx] = new KerningPair(_reader);
                            nPairs++;
                        }
                        format0Table.Pairs = pairs;
                    }
                    subTable.Format0Subtable = format0Table;
                    subTables.Add(subTable);
                }
                _reader.BaseStream.Position = nextTablePos;
            }
            table.SubTables = subTables;
            table.numberOfFormat0Tables = nPairs;
            return table;
        }
    }
}
