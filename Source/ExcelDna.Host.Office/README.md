# An Excel-DNA add-in as an Office Add-in

`ExcelDna.AddIn.Browser.targets` publishes an add-in with its .NET runtime as WebAssembly. `make-office-addin.mjs` puts
an Office Add-in around that package, so the add-in's functions run in Excel on the web, and in the Excel for Windows and
Mac that take Office Add-ins with a shared runtime. It needs Node 20 or later and nothing else.

    dotnet build -c Release
    node make-office-addin.mjs obj/Release/net10.0/browser/package https://example.org/myaddin/ out

`out` is then served at that https address, as plain files. `.wasm` files need the type `application/wasm`. In Excel on
the web: Home > Add-ins > More Add-ins > My Add-ins > Upload My Add-in, and choose `out/manifest.xml`. The functions are
`=MYADDIN.MYFUNCTION(...)`: Excel puts every custom function in the add-in's name space.

What is the same as in an .xll: values, arrays, errors, `Task` functions, `CancellationToken` parameters (never signalled),
descriptions, omitted arguments, volatile functions, and any library that needs no Windows.

What is not there:

- Calls back into Excel while a function runs: `XlCall.Excel` for a worksheet function, `ExcelReference`, `xlfCaller`. Excel's
  JavaScript interface has no synchronous call, so `XlCall.Excel` throws. Arguments with `AllowReference` get values.
- Commands, ribbons, RTD, `ExcelAsyncUtil.Run` and `Observe`.
- Threads, blocking on a `Task`, COM, the registry and P/Invoke, as in every browser build.

An empty cell can arrive as an empty text or 0 where an .xll gets `ExcelEmpty`. That is Excel's doing, and it still has to be
seen in Excel itself.

`check-in-chrome.mjs` opens the made add-in in Chrome with a stand-in for Excel's side and compares its answers with a list.

To try it without a web server, `serve.mjs` serves `out` to this computer alone at `https://localhost:8443/`. Its first lines say
how to make the certificate with `dotnet dev-certs`. A browser can ask whether Excel's page may reach this computer.
