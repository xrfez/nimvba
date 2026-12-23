## The PE headers of a file: is it a 64-bit Windows DLL? Read before any load, so a 32-bit
## or non-PE file is refused in words instead of by the loader's error code.

import std/[options, strutils]

const
  machineX64 = 0x8664'u16
  machineX86 = 0x014c'u16
  machineArm64 = 0xaa64'u16
  magicPe32Plus = 0x20b'u16
  fileDll = 0x2000'u16 ## IMAGE_FILE_DLL in the COFF characteristics

func u16(b: openArray[char], at: int): uint16 =
  uint16(ord(b[at])) or (uint16(ord(b[at + 1])) shl 8)

func u32(b: openArray[char], at: int): uint32 =
  uint32(u16(b, at)) or (uint32(u16(b, at + 2)) shl 16)

func machineName(m: uint16): string =
  case m
  of machineX86: "a 32-bit x86"
  of machineArm64: "an ARM64"
  of machineX64: "an x64"
  else: "a non-x64"

func dllProblem*(bytes: openArray[char]): Option[string] =
  ## Why `bytes` is not a 64-bit (x64, PE32+) Windows DLL, or none when it is one. The
  ## text completes "<file> is ...".
  const machineAt = 4 # offsets from the PE signature
  const characteristicsAt = 22
  const magicAt = 24
  if bytes.len < 64 or bytes[0] != 'M' or bytes[1] != 'Z':
    return some("not a Windows DLL: it does not start with the MZ header")
  let pe = int(u32(bytes, 0x3c))
  if pe < 64 or pe > bytes.len - magicAt - 2 or bytes[pe] != 'P' or bytes[pe + 1] != 'E' or
      bytes[pe + 2] != '\0' or bytes[pe + 3] != '\0':
    return some("not a Windows DLL: it has no PE header (an MZ file without one)")
  let machine = u16(bytes, pe + machineAt)
  if machine != machineX64:
    return some(
      machineName(machine) & " PE file (machine 0x" & toHex(machine, 4).toLowerAscii &
        "); expected a 64-bit x64 DLL (machine 0x8664) for " & "64-bit Excel"
    )
  if u16(bytes, pe + magicAt) != magicPe32Plus:
    return some("an x64 PE file without a PE32+ optional header; expected a 64-bit DLL")
  if (u16(bytes, pe + characteristicsAt) and fileDll) == 0:
    return some("a 64-bit Windows program, not a DLL (IMAGE_FILE_DLL is not set)")
  none(string)
