using OfficeOpenXml.Core.CellStore;
using OfficeOpenXml.Core.RangeQuadTree;
using OfficeOpenXml.FormulaParsing.FormulaExpressions;
using OfficeOpenXml.FormulaParsing.FormulaExpressions.FunctionCompilers;
using OfficeOpenXml.FormulaParsing.LexicalAnalysis;
using System;
using System.Collections.Generic;

namespace OfficeOpenXml.FormulaParsing
{
    internal class RpnOptimizedDependencyChain
    {
        //internal List<RpnFormula> _formulas = new List<RpnFormula>();
        internal List<ulong> DependencyChain { get; set; } = new List<ulong>();
        internal Dictionary<int, QuadTree<ulong>> FormulaRangeReferences { get; set; } = new Dictionary<int, QuadTree<ulong>>();
        internal Stack<RpnFormula> _formulaStack=new Stack<RpnFormula>();
        internal Dictionary<int, RangeHashset> accessedRanges = new Dictionary<int, RangeHashset>();
        internal HashSet<ulong> processedCells = new HashSet<ulong>();
        internal HashSet<CircularReference> _circularReferences = new HashSet<CircularReference>();
        internal ISourceCodeTokenizer _tokenizer;
        internal FormulaExecutor _formulaExecutor;
        internal ParsingContext _parsingContext;
        internal List<int> _startOfChain = new List<int>();
        internal bool HasDynamicArrayFormula=false;
        internal Dictionary<int, Dictionary<string, CompileResult>> expressionCache = new Dictionary<int, Dictionary<string, CompileResult>>();
        internal readonly Dictionary<ulong, int> _recalculateDirtyCellsIterations = new Dictionary<ulong, int>();
        internal int _recalculateDirtyCellsPosition = -1;
        internal bool _recalculateDirtyCellsNewPosition = false;
        internal bool HasAnyArrayFormula { get; set; } = false;
        public RpnOptimizedDependencyChain(ExcelWorkbook wb, ExcelCalculationOption options)
        {
            _tokenizer = SourceCodeTokenizer.Default;
            _parsingContext = wb.FormulaParser.ParsingContext;
            _parsingContext.DependencyChain = this;
            _parsingContext.CalcOption = options;
            _formulaExecutor = new FormulaExecutor(_parsingContext);
            var parser = wb.FormulaParser;
            var filterInfo = new FilterInfo(wb);
            parser.InitNewCalc(filterInfo);

            wb.FormulaParser.Configure(config =>
            {
                config.AllowCircularReferences = options.AllowCircularReferences;
                config.CacheExpressions = options.CacheExpressions;
                config.PrecisionAndRoundingStrategy = options.PrecisionAndRoundingStrategy;
                config.AlwaysRefreshImageFunction = options.AlwaysRefreshImageFunction;
                config.DisableImageFunctionDownloads = options.DisableImageFunctionDownloads;
                config.EnableUnicodeAwareStringOperations = options.EnableUnicodeAwareStringOperations;
            });

        }

        internal void AddFormulaToChain(RpnFormula f, FormulaRangeAddress[] addresses)
        {
            QuadTree<ulong> qr;
            foreach (var address in addresses)
            {
                if(address.ExternalReferenceIx > 0)
                {
                    return;
                }
                var ix = address.WorksheetIx;
                if (FormulaRangeReferences.TryGetValue(ix, out qr) == false)
                {
                    if (ix < 0)
                    {
                        qr = new QuadTree<ulong>(Math.Min(_parsingContext.Package.Workbook.Names.Count, QuadRange.MinSize), 1);
                    }
                    else
                    {
                        var ws = _parsingContext.Package.Workbook.GetWorksheetByIndexInList(ix);
                        if (ws.Dimension == null)
                        {
                            qr = new QuadTree<ulong>(QuadRange.MinSize, QuadRange.MinSize);
                        }
                        else
                        {
                            qr = new QuadTree<ulong>(ws.Dimension);
                        }
                    }
                    FormulaRangeReferences.Add(ix, qr);
                }
                qr.Add(new QuadRange(address), f.CellId);
            }
        }

        internal RpnOptimizedDependencyChain Execute()
        {
            return RpnFormulaExecution.Execute(_parsingContext.Package.Workbook, new ExcelCalculationOption());
        }
        internal RpnOptimizedDependencyChain Execute(ExcelWorksheet ws)
        {
            return RpnFormulaExecution.Execute(ws, new ExcelCalculationOption());
        }
        internal RpnOptimizedDependencyChain Execute(ExcelWorksheet ws, ExcelCalculationOption options)
        {
            return RpnFormulaExecution.Execute(ws, options);
        }

        internal Dictionary<string, CompileResult> GetCache(ExcelWorksheet ws)
        {
            var ix = ws == null ? -1 : ws.IndexInList;

            if(!expressionCache.TryGetValue(ix, out Dictionary<string, CompileResult> cache))
            {
                cache = new Dictionary<string, CompileResult>();
                expressionCache.Add(ix, cache);
            }
            return cache;
        }

        internal void StartOfChain()
        {
            _startOfChain.Add(DependencyChain.Count);
        }
    }
}
