/*************************************************************************************************
  Required Notice: Copyright (C) EPPlus Software AB. 
  This software is licensed under PolyForm Noncommercial License 1.0.0 
  and may only be used for noncommercial purposes 
  https://polyformproject.org/licenses/noncommercial/1.0.0/

  A commercial license to use this software can be purchased at https://epplussoftware.com
 *************************************************************************************************
  Date               Author                       Change
 *************************************************************************************************
  02/09/2026         EPPlus Software AB       RangeCriteria performance optimization
 *************************************************************************************************/
using System.Collections.Generic;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;

namespace OfficeOpenXml.FormulaParsing.Excel.Functions.MathFunctions
{
    /// <summary>
    /// Cache for RangeCriteria functions (SumIfs, AverageIfs, CountIfs) to improve performance
    /// during calculation by avoiding repeated expensive operations.
    /// Uses FIFO eviction policy to limit memory usage and integer keys for efficient lookups.
    /// </summary>
    internal class RangeCriteriaCache
    {
        internal const int DEFAULT_MAX_FLATTENED_RANGES = 100;
        internal const int DEFAULT_MAX_MATCH_INDEXES = 1000;

        private readonly ExcelPackage _package;
        private readonly ExcelCalculationCacheSettings _settings;

        private Dictionary<int, List<object>> _flattenedRanges;
        private Dictionary<int, List<int>> _matchIndexes;
        private HashSet<int> _rangesWithFormulas;
        private Dictionary<string, int> _lastPositions;

        private Queue<int> _flattenedRangesOrder;
        private Queue<int> _matchIndexesOrder;

        private Dictionary<string, int> _keyToId;
        private int _nextId = 1;

        /// <summary>
        /// Creates a new RangeCriteriaCache with specified limits
        /// </summary>
        /// <param name="package">The ExcelPackage where the cache operates.</param>
        public RangeCriteriaCache(ExcelPackage package)
        {
            _package = package;
            if(package != null)
            {
                _settings = package.Settings.CalculationCacheSettings;
            }
            else
            {
                _settings = ExcelCalculationCacheSettings.Default;
            }
        }

        /// <summary>
        /// Gets a flattened range from cache, or null if not cached
        /// </summary>
        public List<object> GetFlattenedRange(FormulaRangeAddress address)
        {
            if (_flattenedRanges == null || address == null) return null;

            var key = CreateRangeKey(address);
            if (_keyToId != null && _keyToId.TryGetValue(key, out var id))
            {
                if (_flattenedRanges.TryGetValue(id, out var cached))
                {
                    return cached;
                }
            }
            return null;
        }

        /// <summary>
        /// Stores a flattened range in cache with FIFO eviction if cache is full
        /// </summary>
        public void SetFlattenedRange(FormulaRangeAddress address, List<object> flattenedRange)
        {
            if (address == null || flattenedRange == null) return;

            // Guard against disabled caching
            var maxCapacity = _settings?.MaxFlattenedRanges ?? DEFAULT_MAX_FLATTENED_RANGES;
            if (maxCapacity <= 0) return;

            if (_flattenedRanges == null)
            {
                _flattenedRanges = new Dictionary<int, List<object>>();
                _flattenedRangesOrder = new Queue<int>();
                _keyToId = new Dictionary<string, int>();
            }

            var key = CreateRangeKey(address);

            if (!_keyToId.TryGetValue(key, out var id))
            {
                id = _nextId++;
                _keyToId[key] = id;

                // Evict entries until we're under the limit
                // This handles both: cache full + capacity reduced scenarios
                while (_flattenedRanges.Count >= maxCapacity)
                {
                    var oldestId = _flattenedRangesOrder.Dequeue();
                    _flattenedRanges.Remove(oldestId);
                }

                _flattenedRangesOrder.Enqueue(id);
            }

            _flattenedRanges[id] = flattenedRange;
        }

        /// <summary>
        /// Gets cached match indexes for a range+criteria combination.
        /// Returns null if the range contains formulas (which might change during calculation).
        /// </summary>
        public List<int> GetMatchIndexes(FormulaRangeAddress rangeAddress, object criteriaValue)
        {
            if (_matchIndexes == null || rangeAddress == null || criteriaValue == null) return null;

            var rangeKey = CreateRangeKey(rangeAddress);
            if (_keyToId != null && _keyToId.TryGetValue(rangeKey, out var rangeId))
            {
                // Don't use cache if this range contains formulas that might change
                if (_rangesWithFormulas != null && _rangesWithFormulas.Contains(rangeId))
                {
                    return null;
                }
            }

            var key = CreateMatchIndexKey(rangeAddress, criteriaValue);
            if (_keyToId != null && _keyToId.TryGetValue(key, out var id))
            {
                if (_matchIndexes.TryGetValue(id, out var cached))
                {
                    return cached;
                }
            }
            return null;
        }

        /// <summary>
        /// Stores match indexes for a range+criteria combination with FIFO eviction if cache is full
        /// </summary>
        /// <summary>
        /// Stores match indexes for a range+criteria combination with FIFO eviction if cache is full
        /// </summary>
        public void SetMatchIndexes(FormulaRangeAddress rangeAddress, object criteriaValue, List<int> matchIndexes)
        {
            if (rangeAddress == null || criteriaValue == null || matchIndexes == null) return;

            // Guard against disabled caching
            var maxCapacity = _settings?.MaxMatchIndexes ?? DEFAULT_MAX_MATCH_INDEXES;
            if (maxCapacity <= 0) return;

            if (_keyToId == null)
            {
                _keyToId = new Dictionary<string, int>();
            }

            // Track if this range has formulas
            var rangeKey = CreateRangeKey(rangeAddress);
            if (rangeAddress.HasFormulas(_package))
            {
                if (!_keyToId.TryGetValue(rangeKey, out var rangeId))
                {
                    rangeId = _nextId++;
                    _keyToId[rangeKey] = rangeId;
                }

                if (_rangesWithFormulas == null)
                {
                    _rangesWithFormulas = new HashSet<int>();
                }
                _rangesWithFormulas.Add(rangeId);
                // Don't cache matchIndexes for ranges with formulas
                return;
            }

            if (_matchIndexes == null)
            {
                _matchIndexes = new Dictionary<int, List<int>>();
                _matchIndexesOrder = new Queue<int>();
            }

            var key = CreateMatchIndexKey(rangeAddress, criteriaValue);

            // Get or create ID for this key
            if (!_keyToId.TryGetValue(key, out var id))
            {
                id = _nextId++;
                _keyToId[key] = id;

                // Evict entries until we're under the limit
                // This handles both: cache full + capacity reduced scenarios
                while (_matchIndexes.Count >= maxCapacity)
                {
                    var oldestId = _matchIndexesOrder.Dequeue();
                    _matchIndexes.Remove(oldestId);
                    // Note: we keep the key in _keyToId to avoid ID reuse within same calculation
                }

                _matchIndexesOrder.Enqueue(id);
            }

            _matchIndexes[id] = matchIndexes;
        }

        /// <summary>
        /// Gets the position in the range after which there are no values of the supplied type, or null if not cached.
        /// Used by the approximate match in the lookup functions.
        /// </summary>
        public int? GetLastPosition(FormulaRangeAddress address, int valueType)
        {
            if (_lastPositions == null) return null;
            return _lastPositions.TryGetValue(CreateLastPositionKey(address, valueType), out var position) ? position : (int?)null;
        }

        /// <summary>
        /// Stores the position in the range after which there are no values of the supplied type.
        /// Ranges with formulas are not cached, since their values might change during the calculation.
        /// </summary>
        public void SetLastPosition(FormulaRangeAddress address, int valueType, int position)
        {
            var maxCapacity = _settings?.MaxMatchIndexes ?? DEFAULT_MAX_MATCH_INDEXES;
            if (maxCapacity <= 0 || address.HasFormulas(_package)) return;

            if (_lastPositions == null)
            {
                _lastPositions = new Dictionary<string, int>();
            }
            else if (_lastPositions.Count >= maxCapacity)
            {
                _lastPositions.Clear();
            }
            _lastPositions[CreateLastPositionKey(address, valueType)] = position;
        }

        private string CreateLastPositionKey(FormulaRangeAddress address, int valueType)
        {
            return CreateRangeKey(address) + "|" + valueType;
        }

        /// <summary>
        /// Clears all cached data. Should be called after calculation completes.
        /// </summary>
        public void Clear()
        {
            _flattenedRanges?.Clear();
            _matchIndexes?.Clear();
            _rangesWithFormulas?.Clear();
            _lastPositions?.Clear();
            _flattenedRangesOrder?.Clear();
            _matchIndexesOrder?.Clear();
            _keyToId?.Clear();
            _nextId = 1;
        }

        private string CreateRangeKey(FormulaRangeAddress address)
        {
            // Create a unique key for the range address
            return $"{address.WorksheetIx}:{address.FromRow}:{address.FromCol}:{address.ToRow}:{address.ToCol}";
        }

        private string CreateMatchIndexKey(FormulaRangeAddress rangeAddress, object criteriaValue)
        {
            // Create a unique key combining range address and criteria value
            var rangeKey = CreateRangeKey(rangeAddress);
            var cv = criteriaValue;
            if(criteriaValue is RangeOrValue rov)
            {
                cv = rov.Value != null ? rov.Value : rov?.Range?.Address.ToString() ?? "null";
            }
            var criteriaKey = cv?.ToString() ?? "null";
            return $"{rangeKey}|{criteriaKey}";
        }
    }
}