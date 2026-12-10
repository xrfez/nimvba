/*
 * Standalone Windows x64 check for NimWorksheet.dll. See tests/native/README.md.
 * Controls: wrong cell placement, truncated or shared BSTRs, and raw Excel
 * error numbers in place of native SCODEs must fail. On late rejection,
 * replacing the source with Empty cells, widening either axis, or redirecting
 * the last ByRef cell to an equal Double must fail.
 */
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <oleauto.h>

#include <stdbool.h>
#include <stdarg.h>
#include <stddef.h>
#include <stdio.h>
#include <stdlib.h>

#if !defined(_WIN64) || !(defined(_M_X64) || defined(__x86_64__))
#error Build the worksheet ABI caller for Windows x64.
#endif
_Static_assert(sizeof(VARIANT) == 24 && offsetof(VARIANT, dblVal) == 8,
               "Windows x64 VARIANT layout differs");

typedef void (WINAPI *Lifecycle)(void);
typedef VARIANT (WINAPI *DoubleCells)(VARIANT *);

#define XL_ERR_VALUE ((SCODE)0x800A07DFu)
#define XL_ERR_NA ((SCODE)0x800A07FAu)
#define XL_ERR_DIV0 ((SCODE)0x800A07D7u)

typedef struct {
    VARTYPE tag;
    union {
        double number;
        VARIANT_BOOL boolean;
        SCODE error;
        struct {
            const OLECHAR *units;
            UINT length;
        } text;
    } value;
} Cell;

#define NUMBER(x) {VT_R8, {.number = (x)}}
#define BOOLEAN(x) {VT_BOOL, {.boolean = (x)}}
#define ERROR_CELL(x) {VT_ERROR, {.error = (x)}}
#define TEXT_CELL(x) {VT_BSTR, {.text = {(x), sizeof(x) / sizeof((x)[0])}}}

typedef struct {
    LONG row, column;
    ULONG rows, columns;
    const Cell *cells; /* Logical row-major order. */
} Grid;

/* Snow, embedded NUL, rocket (surrogate pair), e-acute. */
static const OLECHAR unicode[] = {0x96EA, 0, 0xD83D, 0xDE80, 0x00E9};
static const Cell mixed[] = {
    NUMBER(1.25), TEXT_CELL(unicode), BOOLEAN(VARIANT_FALSE),
    {VT_EMPTY, {0}}, ERROR_CELL(XL_ERR_NA), NUMBER(-4.5),
};
static const Grid mixedGrid = {-2, 4, 2, 3, mixed};
static const Grid oneBasedMixedGrid = {1, 1, 2, 3, mixed};

_Noreturn static void fail(const char *label, const char *format, ...)
{
    va_list args;
    fprintf(stderr, "%s: ", label);
    va_start(args, format);
    vfprintf(stderr, format, args);
    va_end(args);
    fputc('\n', stderr);
    exit(EXIT_FAILURE);
}

static void expectLong(const char *label, LONG expected, LONG actual)
{
    if (actual != expected)
        fail(label, "expected %ld, got %ld", expected, actual);
}

static void expectHex(const char *label, ULONG expected, ULONG actual)
{
    if (actual != expected)
        fail(label, "expected 0x%08lX, got 0x%08lX", expected, actual);
}

static void expectDouble(const char *label, double expected, double actual)
{
    if (actual != expected)
        fail(label, "expected %.17g, got %.17g", expected, actual);
}

static VARIANT makeCell(const Cell *cell)
{
    VARIANT value;
    VariantInit(&value);
    V_VT(&value) = cell->tag;
    switch (cell->tag) {
    case VT_R8:
        V_R8(&value) = cell->value.number;
        break;
    case VT_BOOL:
        V_BOOL(&value) = cell->value.boolean;
        break;
    case VT_ERROR:
        V_ERROR(&value) = cell->value.error;
        break;
    case VT_BSTR:
        V_BSTR(&value) = SysAllocStringLen(cell->value.text.units, cell->value.text.length);
        if (!V_BSTR(&value))
            fail("SysAllocStringLen", "expected an allocated BSTR, got NULL");
        break;
    }
    return value;
}

static void expectCell(const char *label, const Cell *expected, const VARIANT *actual,
                       double factor)
{
    expectHex(label, expected->tag, V_VT(actual));
    switch (expected->tag) {
    case VT_R8:
        expectDouble(label, factor * expected->value.number, V_R8(actual));
        break;
    case VT_BOOL:
        expectLong(label, expected->value.boolean, V_BOOL(actual));
        break;
    case VT_ERROR:
        expectHex(label, (ULONG)expected->value.error, (ULONG)V_ERROR(actual));
        break;
    case VT_BSTR: {
        BSTR text = V_BSTR(actual);
        UINT length = expected->value.text.length;
        UINT actualLength = SysStringLen(text);
        if (actualLength != length)
            fail(label, "expected %u UTF-16 units, got %u", length, actualLength);
        for (UINT i = 0; i < length; ++i) {
            if (text[i] != expected->value.text.units[i])
                fail(label, "UTF-16 unit %u expected 0x%04X, got 0x%04X", i,
                     (unsigned)expected->value.text.units[i], (unsigned)text[i]);
        }
        break;
    }
    }
}

static VARIANT *at(SAFEARRAY *array, LONG row, LONG column)
{
    LONG indices[] = {row, column};
    void *element = NULL;
    expectHex("SafeArrayPtrOfIndex", S_OK,
              (ULONG)SafeArrayPtrOfIndex(array, indices, &element));
    return element;
}

static void lock(SAFEARRAY *array)
{
    expectHex("SafeArrayLock", S_OK, (ULONG)SafeArrayLock(array));
}

static void unlock(SAFEARRAY *array)
{
    expectHex("SafeArrayUnlock", S_OK, (ULONG)SafeArrayUnlock(array));
}

static void clear(VARIANT *value)
{
    expectHex("VariantClear", S_OK, (ULONG)VariantClear(value));
}

static VARIANT makeGrid(const Grid *grid)
{
    SAFEARRAYBOUND bounds[] = {{grid->rows, grid->row}, {grid->columns, grid->column}};
    SAFEARRAY *array = SafeArrayCreate(VT_VARIANT, 2, bounds);
    if (!array)
        fail("SafeArrayCreate", "expected a rank-two Variant array, got NULL");

    lock(array);
    for (ULONG r = 0; r < grid->rows; ++r) {
        for (ULONG c = 0; c < grid->columns; ++c) {
            /* The slots are initially Empty. Transfer the newly owned value. */
            *at(array, grid->row + (LONG)r, grid->column + (LONG)c) =
                makeCell(&grid->cells[r * grid->columns + c]);
        }
    }
    unlock(array);

    VARIANT value;
    VariantInit(&value);
    V_VT(&value) = VT_ARRAY | VT_VARIANT;
    V_ARRAY(&value) = array;
    return value;
}

static void expectBounds(const char *label, SAFEARRAY *array, UINT dimension,
                         LONG first, ULONG count)
{
    LONG low, high;
    expectHex("SafeArrayGetLBound", S_OK, (ULONG)SafeArrayGetLBound(array, dimension, &low));
    expectHex("SafeArrayGetUBound", S_OK, (ULONG)SafeArrayGetUBound(array, dimension, &high));
    LONG last = first + (LONG)count - 1;
    if (low != first || high != last)
        fail(label, "dimension %u expected bounds %ld..%ld, got %ld..%ld",
             dimension, first, last, low, high);
}

static SAFEARRAY *expectGridShape(const char *label, VARIANT *value, const Grid *grid)
{
    expectHex(label, VT_ARRAY | VT_VARIANT, V_VT(value));
    SAFEARRAY *array = V_ARRAY(value);
    expectLong(label, 2, array ? (LONG)SafeArrayGetDim(array) : 0);
    VARTYPE elementType;
    expectHex("SafeArrayGetVartype", S_OK, (ULONG)SafeArrayGetVartype(array, &elementType));
    expectHex(label, VT_VARIANT, elementType);
    expectBounds(label, array, 1, grid->row, grid->rows);
    expectBounds(label, array, 2, grid->column, grid->columns);
    return array;
}

static void expectGrid(const char *label, VARIANT *value, const Grid *grid, double factor)
{
    SAFEARRAY *array = expectGridShape(label, value, grid);
    lock(array);
    for (ULONG r = 0; r < grid->rows; ++r) {
        for (ULONG c = 0; c < grid->columns; ++c) {
            LONG row = grid->row + (LONG)r, column = grid->column + (LONG)c;
            char coordinate[96];
            snprintf(coordinate, sizeof(coordinate), "%s (%ld,%ld)", label, row, column);
            expectCell(coordinate, &grid->cells[r * grid->columns + c],
                       at(array, row, column), factor);
        }
    }
    unlock(array);
}

static void expectIndependentText(VARIANT *source, VARIANT *result, const Cell *text)
{
    /* Editing the result detects sharing; the reverse edit would be redundant. */
    BSTR resultText = V_BSTR(result);
    resultText[0] = 'R';
    expectCell("source after result BSTR edit", text, source, 1);
    resultText[0] = text->value.text.units[0];
}

static void testScalars(DoubleCells call)
{
    static const struct {
        const char *label;
        Cell cell;
    } cases[] = {
        {"negative Double", NUMBER(-3.25)},
        {"fractional Double", NUMBER(1.125)},
        {"Unicode BSTR", TEXT_CELL(unicode)},
        {"#N/A error", ERROR_CELL(XL_ERR_NA)},
        {"#DIV/0! error", ERROR_CELL(XL_ERR_DIV0)},
        {"Boolean True", BOOLEAN(VARIANT_TRUE)},
        {"Boolean False", BOOLEAN(VARIANT_FALSE)},
        {"Empty", {VT_EMPTY, {0}}},
    };
    for (size_t i = 0; i < sizeof(cases) / sizeof(cases[0]); ++i) {
        const Cell *cell = &cases[i].cell;
        VARIANT source = makeCell(cell), result = call(&source);
        expectCell(cases[i].label, cell, &result, 2);
        expectCell("scalar source after call", cell, &source, 1);
        if (cell->tag == VT_BSTR)
            expectIndependentText(&source, &result, cell);
        clear(&result);
        clear(&source);
    }
}

static void testMixed(DoubleCells call, bool clearSourceFirst)
{
    VARIANT source = makeGrid(&mixedGrid), result = call(&source);
    Grid output = mixedGrid;
    output.row = output.column = 1;
    expectGrid("mixed source after call", &source, &mixedGrid, 1);
    expectGrid("mixed result", &result, &output, 2);

    SAFEARRAY *sourceArray = V_ARRAY(&source), *resultArray = V_ARRAY(&result);
    lock(sourceArray);
    lock(resultArray);
    expectIndependentText(at(sourceArray, mixedGrid.row, mixedGrid.column + 1),
                          at(resultArray, 1, 2), &mixed[1]);
    unlock(resultArray);
    unlock(sourceArray);
    if (clearSourceFirst) {
        clear(&source);
        expectGrid("mixed result after source clear", &result, &output, 2);
        clear(&result);
    } else {
        clear(&result);
        expectGrid("mixed source after result clear", &source, &mixedGrid, 1);
        clear(&source);
    }
}

static void testSingletonAxes(DoubleCells call)
{
    static const Cell cells[] = {NUMBER(0.5), NUMBER(-7), NUMBER(11)};
    static const Grid grids[] = {{3, -4, 1, 3, cells}, {-6, 5, 3, 1, cells}, {0, -7, 1, 1, cells}};
    static const char *const labels[] = {"single row", "single column", "1x1 rectangle"};
    for (size_t i = 0; i < sizeof(grids) / sizeof(grids[0]); ++i) {
        VARIANT source = makeGrid(&grids[i]), result = call(&source);
        Grid output = grids[i];
        output.row = output.column = 1;
        expectGrid(labels[i], &result, &output, 2);
        expectGrid("singleton source after call", &source, &grids[i], 1);
        clear(&result);
        clear(&source);
    }
}

static void testUnsupported(DoubleCells call)
{
    double referent = 17.5;
    VARIANT source;
    VariantInit(&source);
    V_VT(&source) = VT_BYREF | VT_R8;
    V_R8REF(&source) = &referent;

    VARIANT result = call(&source);
    const Cell rejected = ERROR_CELL(XL_ERR_VALUE);
    expectCell("VT_BYREF | VT_R8 rejection (#VALUE!)", &rejected, &result, 1);
    expectHex("rejected source tag", VT_BYREF | VT_R8, V_VT(&source));
    if (V_R8REF(&source) != &referent)
        fail("rejected source referent", "expected %p, got %p",
             (void *)&referent, (void *)V_R8REF(&source));
    expectDouble("rejected source value", 17.5, referent);
    clear(&result);
}

static void testLateUnsupported(DoubleCells call)
{
    VARIANT source = makeGrid(&oneBasedMixedGrid);
    lock(V_ARRAY(&source));
    VARIANT *last = at(V_ARRAY(&source), 2, 3);
    VariantInit(last);
    V_VT(last) = VT_BYREF | VT_R8;
    double referent = 29.25;
    V_R8REF(last) = &referent;
    unlock(V_ARRAY(&source));

    VARIANT result = call(&source);
    expectHex("late unsupported whole-call tag", VT_ERROR, V_VT(&result));
    expectHex("late unsupported whole-call SCODE", (ULONG)XL_ERR_VALUE,
              (ULONG)V_ERROR(&result));
    SAFEARRAY *array = expectGridShape("late unsupported source", &source, &oneBasedMixedGrid);
    lock(array);
    for (ULONG i = 0; i < 5; ++i) {
        char coordinate[64];
        snprintf(coordinate, sizeof(coordinate), "late unsupported source cell %lu", i);
        expectCell(coordinate, &mixed[i], at(array, 1 + (LONG)(i / 3),
                                            1 + (LONG)(i % 3)), 1);
    }
    last = at(array, 2, 3);
    expectHex("late unsupported source last tag", VT_BYREF | VT_R8, V_VT(last));
    if (V_R8REF(last) != &referent)
        fail("late unsupported source referent", "expected %p, got %p",
             (void *)&referent, (void *)V_R8REF(last));
    expectDouble("late unsupported referent", 29.25, referent);
    unlock(array);
    clear(&result);
    clear(&source);
}

static FARPROC loadExport(HMODULE module, const char *name)
{
    FARPROC symbol = GetProcAddress(module, name);
    if (!symbol)
        fail(name, "expected a DLL export, got Win32 error %lu", GetLastError());
    return symbol;
}

int wmain(int argc, wchar_t **argv)
{
    if (argc != 2)
        fail("usage", "worksheet_abi.exe <path-to-NimWorksheet.dll>");

    DWORD pathLength = GetFullPathNameW(argv[1], 0, NULL, NULL);
    if (pathLength == 0)
        fail("GetFullPathNameW", "expected an absolute DLL path, got Win32 error %lu",
             GetLastError());
    wchar_t *absolutePath = malloc((size_t)pathLength * sizeof(*absolutePath));
    if (!absolutePath)
        fail("GetFullPathNameW", "could not allocate the absolute DLL path");
    DWORD written = GetFullPathNameW(argv[1], pathLength, absolutePath, NULL);
    if (written == 0 || written >= pathLength)
        fail("GetFullPathNameW", "expected a complete absolute DLL path, got Win32 error %lu",
             GetLastError());

    HMODULE module = LoadLibraryW(absolutePath);
    if (!module)
        fail("LoadLibraryW", "expected the DLL at \"%ls\", got Win32 error %lu",
             absolutePath, GetLastError());
    free(absolutePath);

    Lifecycle init = (Lifecycle)loadExport(module, "nimvbaInit");
    Lifecycle deinit = (Lifecycle)loadExport(module, "nimvbaDeinit");
    DoubleCells call = (DoubleCells)loadExport(module, "nimDoubleWorksheetCells");

    init();
    init(); /* a repeat call is harmless */
    testScalars(call);
    testMixed(call, true);
    testMixed(call, false);
    VARIANT oneBasedSource = makeGrid(&oneBasedMixedGrid);
    VARIANT oneBasedResult = call(&oneBasedSource);
    Grid oneBasedOutput = oneBasedMixedGrid;
    oneBasedOutput.row = oneBasedOutput.column = 1;
    expectGrid("one-based mixed source", &oneBasedSource, &oneBasedMixedGrid, 1);
    expectGrid("one-based mixed result", &oneBasedResult, &oneBasedOutput, 2);
    clear(&oneBasedResult);
    clear(&oneBasedSource);
    testSingletonAxes(call);
    testUnsupported(call);
    testLateUnsupported(call);
    deinit();
    testScalars(call); /* calls keep working after cleanup */
    init();            /* and after initialising again */
    testScalars(call);
    deinit();

    expectLong("FreeLibrary", TRUE, !!FreeLibrary(module));
    puts("Worksheet ABI checks passed.");
    return EXIT_SUCCESS;
}
