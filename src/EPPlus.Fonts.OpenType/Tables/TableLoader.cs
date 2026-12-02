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
  01/07/2026         EPPlus Software AB           Fixed threading with shared loaders
 *************************************************************************************************/
using System.Collections.Generic;
using System;
using System.IO;
using System.Threading;

namespace EPPlus.Fonts.OpenType.Tables
{
    internal abstract class TableLoader<T>
     where T : FontTableBase
    {
        public TableLoader(TableLoaderSettings tblSettings, string tableName)
        {
            _reader = tblSettings.TableReaderFactory.CreateReader();
            if (tblSettings._tableRecordsRef.ContainsKey(tableName))
            {
                _offset = tblSettings._tableRecordsRef[tableName].Offset;
                _length = tblSettings._tableRecordsRef[tableName].Length;
            }
            _tables = tblSettings._tableRecordsRef;
            _tableName = tableName;
            tableCache = tblSettings._tblCacheRef;
            _fontLock = tblSettings._loaderCacheRef.SyncLock;  // <-- Add this
        }

        protected FontsBinaryReader _reader;
        private readonly string _tableName;
        protected readonly uint _offset;
        protected readonly uint _length;
        protected Dictionary<string, TableRecord> _tables;
        internal TableCache tableCache;
        private readonly object _fontLock;  // <-- Add this

        protected abstract T LoadInternal();

        /// <summary>Number of bytes the last call to LoadInternal read (for diagnostics and tests).</summary>
        internal long LastLoadBytesRead { get; private set; }

        /// <summary>Length of the table according to the table directory.</summary>
        internal uint TableLength => _length;

        /// <summary>
        /// Read budget for tables parsed with <see cref="LoadWithReadBudget"/> (GSUB, GPOS, cmap, kern
        /// and name): at most this many times the table length. Shared offsets make real fonts read
        /// parts of these tables more than once; the highest ratios measured on real fonts were
        /// 10.4 for GSUB/GPOS (785 tables), 1.03 for cmap, 1.97 for name (598 each) and 1.0 for kern (242).
        /// </summary>
        internal const int LayoutReadBudgetFactor = 16;

        /// <summary>Lower bound of the layout read budget, so small tables are never limited.</summary>
        internal const long LayoutReadBudgetMinimum = 256 * 1024;

        /// <summary>
        /// Runs <paramref name="load"/> with a read budget of
        /// max(<see cref="LayoutReadBudgetMinimum"/>, <see cref="LayoutReadBudgetFactor"/> × table length).
        /// If the budget is exceeded the table is treated as missing (null) and a load warning is
        /// recorded on the font, so a malformed table cannot make parsing read the same data over and over.
        /// If <paramref name="tableIsRequired"/> is true the font cannot be used without the table, so
        /// an <see cref="InvalidDataException"/> is thrown instead.
        /// </summary>
        protected T LoadWithReadBudget(Func<T> load, TableLoaderSettings settings, bool tableIsRequired = false)
        {
            long budget = Math.Max(LayoutReadBudgetMinimum, LayoutReadBudgetFactor * (long)_length);
            _reader.SetReadBudget(budget);
            try
            {
                return load();
            }
            catch (FontReadBudgetExceededException ex)
            {
                // A font cannot be used without this table (cmap, name): reject the font instead of ignoring the table.
                if (tableIsRequired)
                    throw new InvalidDataException(string.Format(
                        "The font is malformed: parsing the {0} table exceeded the read budget of {1} bytes ({2} x table length {3}).",
                        _tableName, budget, LayoutReadBudgetFactor, _length), ex);

                settings.AddLoadWarning(string.Format(
                    "The {0} table was ignored: parsing it exceeded the read budget of {1} bytes ({2} x table length {3}). " +
                    "The font may be malformed; it is used without {0}.",
                    _tableName, budget, LayoutReadBudgetFactor, _length));
                return null;
            }
            finally
            {
                _reader.ClearReadBudget();
            }
        }

        private readonly object _instanceLock = new object();
        private bool _isLoading;
        private bool _isLoaded;

        public T Load(bool useCache = true)
        {
            // First: Check cache with instance lock (fast path)
            lock (_instanceLock)
            {
                object cached;
                if (_isLoaded && tableCache != null && tableCache.TryGet(_tableName, out cached) && useCache)
                {
                    return cached as T;  // ✅ Atomisk operation!
                }

                while (_isLoading && !_isLoaded)
                {
                    Monitor.Wait(_instanceLock);
                }

                if (_isLoaded && tableCache != null && tableCache.TryGet(_tableName, out cached) && useCache)
                {
                    return cached as T;  // ✅ Atomisk operation!
                }

                _isLoading = true;
            }

            T t;

            // Second: Load table with font-level lock (protects ALL reader access for this font)
            lock (_fontLock)
            {
                // ✅ FIX: Triple-check med TryGet
                object cached;
                if (tableCache != null && tableCache.TryGet(_tableName, out cached) && useCache)
                {
                    lock (_instanceLock)
                    {
                        _isLoaded = true;
                        _isLoading = false;
                        Monitor.PulseAll(_instanceLock);
                    }
                    return cached as T;  // ✅ Atomisk operation!
                }

                // Now safe to read - no other thread can access this font's reader
                _reader.BaseStream.Position = _offset;
                long bytesBefore = _reader.TotalBytesRead;
                try
                {
                    t = LoadInternal();
                }
                catch
                {
                    // Loading failed. Clear the in-progress flag and wake waiting threads, otherwise every
                    // later Load() on this loader would wait in Monitor.Wait forever. They will retry the
                    // load (and get the same exception) instead.
                    lock (_instanceLock)
                    {
                        _isLoading = false;
                        Monitor.PulseAll(_instanceLock);
                    }
                    throw;
                }
                LastLoadBytesRead = _reader.TotalBytesRead - bytesBefore;
            }

            // Third: Update cache
            lock (_instanceLock)
            {
                if (tableCache != null && !tableCache.Contains(_tableName))
                {
                    tableCache.Add(_tableName, t);
                }

                _isLoaded = true;
                _isLoading = false;
                Monitor.PulseAll(_instanceLock);
            }

            return t;
        }

        public void SetTable(string tableName, T value)
        {
            tableCache.AddOrReplace(tableName, value);
        }
    }
}