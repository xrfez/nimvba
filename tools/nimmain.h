/* Match the exported definition Nim emits when compiling a Windows DLL.
   Clang requires dllexport on the declaration that precedes the first call. */
__declspec(dllexport) void __cdecl NimMain(void);
