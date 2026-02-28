# AGENTS.md

## Cursor Cloud specific instructions

### Project overview

This is **Common.Utility** — a C# utility/helper class library targeting .NET Framework 4.0. It is a DLL (`DotNet.Utilities.dll`), **not** a runnable application or web service. The "build" step _is_ the primary development action.

- Solution: `Utility基础类大全/Common.Utility.sln`
- Project: `Utility基础类大全/Common.Utility.csproj`
- Output: `Utility基础类大全/bin/Debug/DotNet.Utilities.dll`

### Build toolchain (Linux)

- **Mono 6.8** is used on Linux (installed via `apt-get install mono-complete`).
- Use `xbuild` (deprecated but functional) to build: `xbuild /p:Configuration=Debug Common.Utility.sln`
- The `msbuild` command is **not** available in the Ubuntu 24.04 mono-complete package; use `xbuild` instead.

### Source file encoding gotcha

Many `.cs` files are encoded in **GBK** (Chinese Windows encoding), not UTF-8. The Mono compiler defaults to UTF-8, causing build errors like `CS1012: Too many characters in character literal`. Before building, convert GBK files to UTF-8:

```bash
cd "Utility基础类大全"
find . -name "*.cs" -exec file {} \; | grep -v "UTF-8\|ASCII\|empty" | while IFS=: read -r filepath rest; do
  iconv -f GBK -t UTF-8 "$filepath" -o "$filepath.tmp" && mv "$filepath.tmp" "$filepath"
done
```

### Missing DLL references

Some vendored DLLs need to be copied to `bin/Debug/` before building:

```bash
cd "Utility基础类大全"
mkdir -p bin/Debug
cp Lib/itextsharp.dll Lib/Microsoft.Office.Interop.Owc11.dll Lib/OWC10Chart.dll Lib/Excel.dll bin/Debug/
```

The `ADODB.dll` reference has a broken HintPath and is unavailable on Linux (Windows COM interop). This results in a build warning but does not block compilation of most code.

### Known pre-existing code issues

- `配置文件操作类/ConfigHelper.cs` has **duplicate method definitions** (`GetConfigString`, `GetConfigBool`, `GetConfigDecimal`, `GetConfigInt` each appear twice). This causes `CS0111` errors and prevents a full solution build. This is a code bug, not an environment issue.
- NuGet packages are fully vendored in `Utility基础类大全/packages/` — no NuGet restore is needed.

### No tests or runnable service

There are no unit tests in this repository. The project is a class library; individual utility classes are meant to be copied into consuming projects. To verify the environment, compile a subset of the library with `mcs` and test with `mono`.
