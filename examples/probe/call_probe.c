#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <oleauto.h>
#include <stdint.h>
#include <stdio.h>
#include <string.h>
#include <math.h>

typedef int32_t (WINAPI *PingFn)(VARIANT *);
typedef int32_t (WINAPI *TextFn)(uint16_t *, VARIANT *);
typedef int32_t (WINAPI *VariantFn)(VARIANT *, VARIANT *);
typedef int32_t (WINAPI *ScaleFn)(double, VARIANT *);
typedef int32_t (WINAPI *GridFn)(int32_t, int32_t, VARIANT *);
typedef int32_t (WINAPI *SpecialFn)(int32_t, VARIANT *);

static int fails;

static void fail(const char *name, const char *detail) {
  printf("FAIL %s %s\n", name, detail ? detail : "");
  fails++;
}

static void ascii_bstr(BSTR s, char *buf, int n) {
  int i = 0;
  UINT len;
  if (!s) {
    snprintf(buf, (size_t)n, "<null>");
    return;
  }
  len = SysStringLen(s);
  for (; i < (int)len && i < n - 1; i++) {
    wchar_t c = s[i];
    buf[i] = (c >= 32 && c < 127) ? (char)c : '?';
  }
  buf[i] = 0;
}

static int32_t prefix_bytes(BSTR s) {
  return ((int32_t *)s)[-1];
}

static int contains(const char *text, const char *part) {
  return text && part && strstr(text, part) != NULL;
}

static void expect_status(const char *name, int32_t got, int32_t want, VARIANT *slot) {
  char msg[512];
  if (got == want) return;
  msg[0] = 0;
  if (slot && slot->vt == VT_BSTR) ascii_bstr(slot->bstrVal, msg, (int)sizeof msg);
  printf("FAIL %s status=%ld want=%ld msg=%s\n", name, (long)got, (long)want, msg);
  fails++;
}

static void expect_text(const char *name, VARIANT *slot, const char *part) {
  char msg[1024];
  if (!slot || slot->vt != VT_BSTR) {
    fail(name, "result is not VT_BSTR");
    return;
  }
  ascii_bstr(slot->bstrVal, msg, (int)sizeof msg);
  if (!contains(msg, part)) {
    printf("FAIL %s missing '%s' in '%s'\n", name, part, msg);
    fails++;
  }
}

static int load_sym(HMODULE lib, const char *name, void **out) {
  *out = (void *)GetProcAddress(lib, name);
  if (!*out) {
    fail(name, "missing export");
    return 0;
  }
  return 1;
}

static void check_grid(const char *name, SAFEARRAY *sa, int32_t rows, int32_t cols) {
  LONG idx[2];
  double *cell;
  int32_t r, c;
  if (!sa) {
    fail(name, "null array");
    return;
  }
  for (r = 1; r <= rows; r++) {
    for (c = 1; c <= cols; c++) {
      double want = (double)r * 1000.0 + (double)c;
      idx[0] = r;
      idx[1] = c;
      cell = NULL;
      if (SafeArrayPtrOfIndex(sa, idx, (void **)&cell) < 0 || !cell || *cell != want) {
        printf("FAIL %s cell %ld,%ld\n", name, (long)r, (long)c);
        fails++;
        return;
      }
    }
  }
}

int main(int argc, char **argv) {
  HMODULE lib;
  PingFn probePing, probeTextOut, probeInt64, probeFail;
  TextFn probeText;
  VariantFn probeVariant, probeEchoDoubles;
  ScaleFn probeScale;
  GridFn probeDoubleGrid, probeVariantGrid;
  SpecialFn probeSpecial;
  VARIANT slot, value, inner;
  SAFEARRAYBOUND bounds[2];
  SAFEARRAY *sa;
  BSTR hello, empty, nulled, jorg, rocket;
  uint16_t rocketUnits[2];
  static const uint16_t textOut[] = {
    0x004A, 0x00F6, 0x0072, 0x0067, 0x0000, 0xD83D, 0xDE80, 0x0058
  };
  int32_t status;
  char msg[256];

  setvbuf(stdout, NULL, _IONBF, 0);
  if (argc < 2) {
    fprintf(stderr, "usage: call_probe.exe <NimProbe.dll>\n");
    return 2;
  }
  OleInitialize(NULL);
  lib = LoadLibraryA(argv[1]);
  if (!lib) {
    printf("FAIL load %s err=%lu\n", argv[1], GetLastError());
    return 1;
  }
  if (!load_sym(lib, "probePing", (void **)&probePing)) return 1;
  if (!load_sym(lib, "probeText", (void **)&probeText)) return 1;
  if (!load_sym(lib, "probeTextOut", (void **)&probeTextOut)) return 1;
  if (!load_sym(lib, "probeVariant", (void **)&probeVariant)) return 1;
  if (!load_sym(lib, "probeScale", (void **)&probeScale)) return 1;
  if (!load_sym(lib, "probeDoubleGrid", (void **)&probeDoubleGrid)) return 1;
  if (!load_sym(lib, "probeVariantGrid", (void **)&probeVariantGrid)) return 1;
  if (!load_sym(lib, "probeInt64", (void **)&probeInt64)) return 1;
  if (!load_sym(lib, "probeSpecial", (void **)&probeSpecial)) return 1;
  if (!load_sym(lib, "probeEchoDoubles", (void **)&probeEchoDoubles)) return 1;
  if (!load_sym(lib, "probeFail", (void **)&probeFail)) return 1;
  if (GetProcAddress(lib, "probeMissingExport") != NULL)
    fail("probeMissingExport", "must stay absent");

  VariantInit(&slot);
  status = probePing(&slot);
  expect_status("probePing", status, 0, &slot);
  /* The whole text: "pong-next" would otherwise pass for "pong". */
  {
    const char *want = argc > 2 ? argv[2] : "pong";
    char got[64] = "";
    if (slot.vt == VT_BSTR) ascii_bstr(slot.bstrVal, got, sizeof got);
    if (strcmp(got, want) != 0) fail("probePing text", got);
  }
  VariantClear(&slot);

  status = probePing(NULL);
  expect_status("probePing-nil", status, 1, NULL);

  hello = SysAllocStringLen(L"hello world", 11);
  VariantInit(&slot);
  status = probeText((uint16_t *)hello, &slot);
  expect_status("probeText-hello", status, 0, &slot);
  expect_text("probeText-hello", &slot, "prefixBytes=22");
  expect_text("probeText-hello", &slot, "prefixChars=11");
  expect_text("probeText-hello", &slot, "0068 0065 006C 006C 006F");
  VariantClear(&slot);
  SysFreeString(hello);

  empty = SysAllocStringLen(L"", 0);
  VariantInit(&slot);
  status = probeText((uint16_t *)empty, &slot);
  expect_status("probeText-empty", status, 0, &slot);
  expect_text("probeText-empty", &slot, "null=no");
  expect_text("probeText-empty", &slot, "prefixBytes=0");
  expect_text("probeText-empty", &slot, "prefixChars=0");
  VariantClear(&slot);
  SysFreeString(empty);

  {
    wchar_t raw[4] = {L'a', L'b', 0, L'c'};
    nulled = SysAllocStringLen(raw, 4);
  }
  VariantInit(&slot);
  status = probeText((uint16_t *)nulled, &slot);
  expect_status("probeText-nul", status, 0, &slot);
  expect_text("probeText-nul", &slot, "prefixBytes=8");
  expect_text("probeText-nul", &slot, "prefixChars=4");
  expect_text("probeText-nul", &slot, "sysLen=4");
  VariantClear(&slot);
  SysFreeString(nulled);

  {
    wchar_t raw[4] = {0x004A, 0x00F6, 0x0072, 0x0067};
    jorg = SysAllocStringLen(raw, 4);
  }
  VariantInit(&slot);
  status = probeText((uint16_t *)jorg, &slot);
  expect_status("probeText-jorg", status, 0, &slot);
  expect_text("probeText-jorg", &slot, "004A 00F6 0072 0067");
  VariantClear(&slot);
  SysFreeString(jorg);

  rocketUnits[0] = 0xD83D;
  rocketUnits[1] = 0xDE80;
  rocket = SysAllocStringLen((const OLECHAR *)rocketUnits, 2);
  VariantInit(&slot);
  status = probeText((uint16_t *)rocket, &slot);
  expect_status("probeText-rocket", status, 0, &slot);
  expect_text("probeText-rocket", &slot, "D83D DE80");
  VariantClear(&slot);
  SysFreeString(rocket);

  VariantInit(&slot);
  status = probeText(NULL, &slot);
  expect_status("probeText-nil", status, 0, &slot);
  expect_text("probeText-nil", &slot, "null=yes");
  VariantClear(&slot);

  VariantInit(&slot);
  status = probeTextOut(&slot);
  expect_status("probeTextOut", status, 0, &slot);
  if (slot.vt != VT_BSTR || !slot.bstrVal) fail("probeTextOut", "not a bstr");
  else if (prefix_bytes(slot.bstrVal) != 16 ||
      memcmp(slot.bstrVal, textOut, sizeof textOut) != 0)
    fail("probeTextOut", "units mismatch");
  VariantClear(&slot);

  VariantInit(&slot);
  status = probeVariant(NULL, &slot);
  expect_status("probeVariant-nil", status, 0, &slot);
  expect_text("probeVariant-nil", &slot, "ptr=null");
  VariantClear(&slot);

  VariantInit(&value);
  VariantInit(&slot);
  value.vt = VT_R8;
  value.dblVal = 1.5;
  status = probeVariant(&value, &slot);
  expect_status("probeVariant-r8", status, 0, &slot);
  expect_text("probeVariant-r8", &slot, "vt=0x0005");
  expect_text("probeVariant-r8", &slot, "value=1.5");
  VariantClear(&slot);
  VariantClear(&value);

  /* A Currency between -1 and 0 keeps its sign; the smallest one does not
     overflow. Seen to fail with the sign taken from the whole part. */
  {
    struct { long long raw; const char *text; } cases[] = {
      { -5000, "scaled=-0.5000" },
      { 123400, "scaled=12.3400" },
      { -123400, "scaled=-12.3400" },
      { -9223372036854775807LL - 1, "scaled=-922337203685477.5808" },
    };
    int i;
    for (i = 0; i < 4; i++) {
      VariantInit(&value);
      VariantInit(&slot);
      value.vt = VT_CY;
      value.cyVal.int64 = cases[i].raw;
      status = probeVariant(&value, &slot);
      expect_status("probeVariant-cy", status, 0, &slot);
      expect_text("probeVariant-cy", &slot, cases[i].text);
      VariantClear(&slot);
    }
  }

  bounds[0].cElements = 2;
  bounds[0].lLbound = 1;
  bounds[1].cElements = 3;
  bounds[1].lLbound = 1;
  sa = SafeArrayCreate(VT_R8, 2, bounds);
  if (!sa) fail("setup", "SafeArrayCreate");
  else {
    LONG idx[2] = {1, 1};
    double *cell = NULL;
    SafeArrayPtrOfIndex(sa, idx, (void **)&cell);
    *cell = 9.0;
    VariantInit(&value);
    value.vt = VT_ARRAY | VT_R8;
    value.parray = sa;
    VariantInit(&slot);
    status = probeVariant(&value, &slot);
    expect_status("probeVariant-grid", status, 0, &slot);
    expect_text("probeVariant-grid", &slot, "dims=2");
    expect_text("probeVariant-grid", &slot, "dim1=1..2");
    expect_text("probeVariant-grid", &slot, "dim2=1..3");
    expect_text("probeVariant-grid", &slot, "elem=VT_R8");
    VariantClear(&slot);

    VariantInit(&inner);
    inner.vt = VT_BYREF | VT_VARIANT;
    inner.pvarVal = &value;
    VariantInit(&slot);
    status = probeVariant(&inner, &slot);
    expect_status("probeVariant-byref", status, 0, &slot);
    expect_text("probeVariant-byref", &slot, "VT_BYREF");
    expect_text("probeVariant-byref", &slot, "dim1=1..2");
    VariantClear(&slot);
    VariantClear(&inner);
    VariantClear(&value);
  }

  VariantInit(&slot);
  status = probeScale(21.25, &slot);
  expect_status("probeScale", status, 0, &slot);
  if (slot.vt != VT_R8 || slot.dblVal != 42.5) {
    snprintf(msg, sizeof msg, "vt=%u value=%g", slot.vt, slot.dblVal);
    fail("probeScale", msg);
  }
  VariantClear(&slot);

  VariantInit(&slot);
  status = probeDoubleGrid(2, 3, &slot);
  expect_status("probeDoubleGrid", status, 0, &slot);
  if (slot.vt != (VT_ARRAY | VT_R8)) fail("probeDoubleGrid", "not a double array");
  else check_grid("probeDoubleGrid", slot.parray, 2, 3);
  VariantClear(&slot);

  VariantInit(&slot);
  status = probeVariantGrid(2, 2, &slot);
  expect_status("probeVariantGrid", status, 0, &slot);
  if (slot.vt != (VT_ARRAY | VT_VARIANT)) fail("probeVariantGrid", "not a variant array");
  else {
    LONG idx[2] = {1, 1};
    VARIANT *cell = NULL;
    SafeArrayPtrOfIndex(slot.parray, idx, (void **)&cell);
    if (!cell || cell->vt != VT_R8 || cell->dblVal != 1.5) fail("probeVariantGrid", "(1,1)");
    idx[1] = 2;
    SafeArrayPtrOfIndex(slot.parray, idx, (void **)&cell);
    if (!cell || cell->vt != VT_BSTR || !cell->bstrVal ||
        wcscmp(cell->bstrVal, L"abc") != 0)
      fail("probeVariantGrid", "(1,2)");
    idx[0] = 2;
    idx[1] = 1;
    SafeArrayPtrOfIndex(slot.parray, idx, (void **)&cell);
    if (!cell || cell->vt != VT_EMPTY) fail("probeVariantGrid", "(2,1)");
    idx[1] = 2;
    SafeArrayPtrOfIndex(slot.parray, idx, (void **)&cell);
    if (!cell || cell->vt != VT_BOOL || cell->boolVal != VARIANT_TRUE)
      fail("probeVariantGrid", "(2,2)");
  }
  VariantClear(&slot);

  VariantInit(&slot);
  status = probeInt64(&slot);
  expect_status("probeInt64", status, 0, &slot);
  if (slot.vt != VT_I8 || slot.llVal != 9223372036854775807LL) fail("probeInt64", "value");
  VariantClear(&slot);

  VariantInit(&slot);
  status = probeSpecial(1, &slot);
  expect_status("probeSpecial-nan", status, 0, &slot);
  if (slot.vt != VT_R8 || !isnan(slot.dblVal)) fail("probeSpecial-nan", "not nan");
  VariantClear(&slot);
  VariantInit(&slot);
  status = probeSpecial(2, &slot);
  expect_status("probeSpecial-pinf", status, 0, &slot);
  if (slot.vt != VT_R8 || !isinf(slot.dblVal) || slot.dblVal < 0) fail("probeSpecial-pinf", "not +inf");
  VariantClear(&slot);
  VariantInit(&slot);
  status = probeSpecial(3, &slot);
  expect_status("probeSpecial-ninf", status, 0, &slot);
  if (slot.vt != VT_R8 || !isinf(slot.dblVal) || slot.dblVal > 0) fail("probeSpecial-ninf", "not -inf");
  VariantClear(&slot);
  VariantInit(&slot);
  status = probeSpecial(4, &slot);
  expect_status("probeSpecial-empty", status, 0, &slot);
  if (slot.vt != (VT_ARRAY | VT_R8) || !slot.parray) fail("probeSpecial-empty", "not array");
  else {
    LONG lo = 0, hi = 0;
    SafeArrayGetLBound(slot.parray, 1, &lo);
    SafeArrayGetUBound(slot.parray, 1, &hi);
    if (lo != 1 || hi != 0) fail("probeSpecial-empty", "dim1 not empty");
    SafeArrayGetLBound(slot.parray, 2, &lo);
    SafeArrayGetUBound(slot.parray, 2, &hi);
    if (lo != 1 || hi != 2) fail("probeSpecial-empty", "dim2 not 1..2");
  }
  VariantClear(&slot);

  VariantInit(&slot);
  status = probeSpecial(9, &slot);
  expect_status("probeSpecial-bad", status, 1, &slot);
  expect_text("probeSpecial-bad", &slot, "kind must be 1..4");
  VariantClear(&slot);

  bounds[0].cElements = 2;
  bounds[0].lLbound = 1;
  bounds[1].cElements = 2;
  bounds[1].lLbound = 0;
  sa = SafeArrayCreate(VT_R8, 2, bounds);
  if (!sa) fail("echo-setup", "SafeArrayCreate");
  else {
    LONG idx[2] = {1, 0};
    double *cell = NULL;
    SafeArrayPtrOfIndex(sa, idx, (void **)&cell);
    *cell = 3.5;
    idx[1] = 1;
    SafeArrayPtrOfIndex(sa, idx, (void **)&cell);
    *cell = 4.5;
    VariantInit(&value);
    value.vt = VT_ARRAY | VT_R8;
    value.parray = sa;
    VariantInit(&slot);
    status = probeEchoDoubles(&value, &slot);
    expect_status("probeEchoDoubles", status, 0, &slot);
    if (slot.vt != (VT_ARRAY | VT_R8)) fail("probeEchoDoubles", "not VT_R8 array");
    else {
      LONG lo = 0, hi = 0;
      SafeArrayGetLBound(slot.parray, 2, &lo);
      SafeArrayGetUBound(slot.parray, 2, &hi);
      if (lo != 0 || hi != 1) fail("probeEchoDoubles", "bounds not copied");
      idx[0] = 1;
      idx[1] = 0;
      cell = NULL;
      SafeArrayPtrOfIndex(slot.parray, idx, (void **)&cell);
      if (!cell || *cell != 3.5) fail("probeEchoDoubles", "value not copied");
    }
    VariantClear(&slot);
    VariantClear(&value);
  }

  VariantInit(&value);
  VariantInit(&slot);
  value.vt = VT_R8;
  value.dblVal = 1.0;
  status = probeEchoDoubles(&value, &slot);
  expect_status("probeEchoDoubles-scalar", status, 1, &slot);
  expect_text("probeEchoDoubles-scalar", &slot, "expected a 1-D or 2-D");
  VariantClear(&slot);
  VariantClear(&value);

  VariantInit(&slot);
  status = probeFail(&slot);
  expect_status("probeFail", status, 2, &slot);
  expect_text("probeFail", &slot, "deliberate status 2");
  VariantClear(&slot);

  if (fails) {
    printf("FAILED %d\n", fails);
    return 1;
  }
  printf("ok\n");
  return 0;
}
