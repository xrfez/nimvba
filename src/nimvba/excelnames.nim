## nimvba/excelnames — the names of Excel's own worksheet functions, and the Excel 4.0 macro
## function names Excel refuses in a cell.
##
## `{.vbaFormula.}` and `{.vbaMap.}` refuse them: in a cell Excel would use its own function
## of that name. The list is Microsoft's alphabetical list of Excel functions as read in
## December 2026, without the names that hold a dot or parentheses, which no Nim proc can
## have; a function a later Excel adds is refused only once the list is updated.

import std/[algorithm, strutils]

const excelFunctionNames = # lower-cased and sorted
  [
    "abs", "accrint", "accrintm", "acos", "acosh", "acot", "acoth", "address",
    "aggregate", "amordegrc", "amorlinc", "and", "arabic", "areas", "arraytotext",
    "asc", "asin", "asinh", "atan", "atan2", "atanh", "avedev", "average", "averagea",
    "averageif", "averageifs", "bahttext", "base", "besseli", "besselj", "besselk",
    "bessely", "betadist", "betainv", "bin2dec", "bin2hex", "bin2oct", "binomdist",
    "bitand", "bitlshift", "bitor", "bitrshift", "bitxor", "bycol", "byrow", "call",
    "ceiling", "cell", "char", "chidist", "chiinv", "chitest", "choose", "choosecols",
    "chooserows", "clean", "code", "column", "columns", "combin", "combina", "complex",
    "concat", "concatenate", "confidence", "convert", "correl", "cos", "cosh", "cot",
    "coth", "count", "counta", "countblank", "countif", "countifs", "coupdaybs",
    "coupdays", "coupdaysnc", "coupncd", "coupnum", "couppcd", "covar", "critbinom",
    "csc", "csch", "cubekpimember", "cubemember", "cubememberproperty",
    "cuberankedmember", "cubeset", "cubesetcount", "cubevalue", "cumipmt", "cumprinc",
    "date", "datedif", "datevalue", "daverage", "day", "days", "days360", "db", "dbcs",
    "dcount", "dcounta", "ddb", "dec2bin", "dec2hex", "dec2oct", "decimal", "degrees",
    "delta", "detectlanguage", "devsq", "dget", "disc", "dmax", "dmin", "dollar",
    "dollarde", "dollarfr", "dproduct", "drop", "dstdev", "dstdevp", "dsum", "duration",
    "dvar", "dvarp", "edate", "effect", "encodeurl", "entity", "eomonth", "erf", "erfc",
    "euroconvert", "even", "exact", "exp", "expand", "expondist", "fact", "factdouble",
    "false", "fdist", "fieldvalue", "filter", "filterxml", "find", "findb", "finv",
    "fisher", "fisherinv", "fixed", "floor", "forecast", "formatnumber", "formulatext",
    "frequency", "ftest", "fv", "fvschedule", "gamma", "gammadist", "gammainv",
    "gammaln", "gauss", "gcd", "geomean", "gestep", "getpivotdata", "groupby", "growth",
    "harmean", "hex2bin", "hex2dec", "hex2oct", "hlookup", "hour", "hstack",
    "hyperlink", "hypgeomdist", "if", "iferror", "ifna", "ifs", "imabs", "image",
    "imaginary", "imargument", "imconjugate", "imcos", "imcosh", "imcot", "imcsc",
    "imcsch", "imdiv", "imexp", "imln", "imlog10", "imlog2", "impower", "improduct",
    "imreal", "imsec", "imsech", "imsin", "imsinh", "imsqrt", "imsub", "imsum", "imtan",
    "index", "indirect", "info", "int", "intercept", "intrate", "ipmt", "irr",
    "isblank", "iserr", "iserror", "iseven", "isformula", "islogical", "isna",
    "isnontext", "isnumber", "isodd", "isomitted", "isoweeknum", "ispmt", "isref",
    "istext", "jis", "kurt", "lambda", "large", "lcm", "left", "leftb", "len", "lenb",
    "let", "linest", "ln", "log", "log10", "logest", "loginv", "lognormdist", "lookup",
    "lower", "makearray", "map", "match", "max", "maxa", "maxifs", "mdeterm",
    "mduration", "median", "mid", "midb", "min", "mina", "minifs", "minute", "minverse",
    "mirr", "mmult", "mod", "mode", "month", "mround", "multinomial", "munit", "n",
    "na", "negbinomdist", "networkdays", "nominal", "normdist", "norminv", "normsdist",
    "normsinv", "not", "now", "nper", "npv", "numbervalue", "oct2bin", "oct2dec",
    "oct2hex", "odd", "oddfprice", "oddfyield", "oddlprice", "oddlyield", "offset",
    "or", "pduration", "pearson", "percentile", "percentof", "percentrank", "permut",
    "permutationa", "phi", "phonetic", "pi", "pivotby", "pmt", "poisson", "power",
    "ppmt", "price", "pricedisc", "pricemat", "prob", "product", "proper", "pv",
    "quartile", "quotient", "radians", "rand", "randarray", "randbetween", "rank",
    "rate", "received", "reduce", "regexextract", "regexreplace", "regextest",
    "replace", "replaceb", "rept", "right", "rightb", "roman", "round", "rounddown",
    "roundup", "row", "rows", "rri", "rsq", "rtd", "scan", "search", "searchb", "sec",
    "sech", "second", "sequence", "seriessum", "sheet", "sheets", "sign", "sin", "sinh",
    "skew", "sln", "slope", "small", "sort", "sortby", "sqrt", "sqrtpi", "standardize",
    "stdev", "stdeva", "stdevp", "stdevpa", "steyx", "stockhistory", "substitute",
    "subtotal", "sum", "sumif", "sumifs", "sumproduct", "sumsq", "sumx2my2", "sumx2py2",
    "sumxmy2", "switch", "syd", "t", "take", "tan", "tanh", "tbilleq", "tbillprice",
    "tbillyield", "tdist", "text", "textafter", "textbefore", "textjoin", "textsplit",
    "time", "timevalue", "tinv", "tocol", "today", "torow", "translate", "transpose",
    "trend", "trim", "trimmean", "trimrange", "true", "trunc", "ttest", "type",
    "unichar", "unicode", "unique", "upper", "value", "valuetotext", "var", "vara",
    "varp", "varpa", "vdb", "vlookup", "vstack", "webservice", "weekday", "weeknum",
    "weibull", "workday", "wrapcols", "wraprows", "xirr", "xlookup", "xmatch", "xnpv",
    "xor", "year", "yearfrac", "yield", "yielddisc", "yieldmat", "ztest",
  ]

func isExcelFunction*(name: string): bool =
  ## Whether `name`, case ignored, is the name of one of Excel's worksheet functions.
  binarySearch(excelFunctionNames, name.toLowerAscii) >= 0

const refusedMacroNames = # lower-cased and sorted
  [
    "absref", "activate", "alert", "alignment", "argument", "attributes", "axes",
    "beep", "border", "break", "calculation", "caller", "clear", "combination",
    "consolidate", "copy", "cut", "demote", "deref", "directory", "display",
    "documents", "duplicate", "echo", "error", "evaluate", "exec", "execute", "extract",
    "fclose", "files", "font", "fopen", "formula", "fpos", "fread", "freadln", "fsize",
    "full", "fwrite", "fwriteln", "gridlines", "group", "halt", "help", "hide", "hline",
    "hpage", "hscroll", "initiate", "insert", "justify", "legend", "links", "message",
    "move", "names", "note", "outline", "overlay", "parse", "paste", "patterns",
    "pause", "placement", "poke", "precision", "preferred", "promote", "quit",
    "reftext", "register", "relref", "request", "restart", "result", "run", "sample",
    "save", "selection", "series", "share", "size", "spelling", "split", "step",
    "style", "table", "terminate", "textref", "undo", "ungroup", "unhide", "unregister",
    "vline", "volatile", "vpage", "vscroll", "wait", "windows", "workgroup",
    "workspace", "zoom",
  ]
  # The 103 Excel 4.0 macro function names that desktop Excel refused, in December 2026,
  # when written as `=name()` in a cell; of 123 tried, the other 20 showed #NAME?. `sample`
  # is listed although its write failed with another error code, because the kit defines a
  # function of that name and the two causes cannot be told apart.

func isRefusedMacroName*(name: string): bool =
  ## Whether `name`, case ignored, is one of the Excel 4.0 macro function names Excel refuses
  ## in a cell formula. `{.vbaFormula.}` and `{.vbaMap.}` refuse a proc of such a name.
  binarySearch(refusedMacroNames, name.toLowerAscii) >= 0
