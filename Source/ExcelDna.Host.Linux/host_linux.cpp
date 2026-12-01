//  Excel-DNA native loader for Linux (DNA Calc dc-viod1).
//  Replaces ExcelDna.Host (Windows: LoadLibrary, resources, MessageBox, x64 asm export table) with an ELF shared
//  object that hosts CoreCLR through hostfxr and gives the managed loader (ExcelDna.ManagedHost) the same
//  XlAddInExportInfo it gets on Windows. It is built against the portable xlcall.h; the host application binds its
//  Excel12 callback through DnaCalcBindMdCallBack12 before xlAutoOpen, as for any add-in built from the portable header.
//  Not built on Windows. Strings passed to managed code are UTF-8 here, UTF-16 in the Windows host.
#include "xlcall.h"
#include <dlfcn.h>
#include <dirent.h>
#include <stdlib.h>
#include <string.h>
#include <stdio.h>
#include <unistd.h>
#include <sys/stat.h>
#include <string>
#include <vector>
#include <algorithm>

// ---- hostfxr (the subset of hostfxr.h / coreclr_delegates.h used; stable C ABI) ----
typedef void* hostfxr_handle;
typedef int (*hostfxr_initialize_for_runtime_config_fn)(const char* runtime_config_path, const void* parameters, hostfxr_handle* host_context_handle);
typedef int (*hostfxr_get_runtime_delegate_fn)(hostfxr_handle host_context_handle, int type, void** delegate);
typedef int (*hostfxr_close_fn)(hostfxr_handle host_context_handle);
typedef int (*load_assembly_and_get_function_pointer_fn)(const char* assembly_path, const char* type_name, const char* method_name,
	const char* delegate_type_name, void* reserved, void** delegate);
static const int hdt_load_assembly_and_get_function_pointer = 5;
#define UNMANAGEDCALLERSONLY_METHOD ((const char*)-1)

// ---- the export table shared with the managed loader (layout of ExcelDna.Host.Shared/exports.h, LP64) ----
typedef void (*PFN)();
struct XlAddInExportInfo
{
	int ExportInfoVersion;
	unsigned int AppDomainId;
	short (*pXlAutoOpen)();
	short (*pXlAutoClose)();
	short (*pXlAutoRemove)();
	void (*pXlAutoFree12)(void*);
	void (*pSetExcel12EntryPt)(void*);
	int (*pDllRegisterServer)();
	int (*pDllUnregisterServer)();
	int (*pDllGetClassObject)(const void*, const void*, void**);
	int (*pDllCanUnloadNow)();
	void (*pSyncMacro)(double);
	void* (*pRegistrationInfo)(void*);
	void (*pCalculationCanceled)();
	void (*pCalculationEnded)();
	long (*pLPenHelper)(int, void*);
	int ThunkTableLength;
	PFN* ThunkTable;
};
static const int EXPORT_COUNT = 10000;
extern "C" { __attribute__((visibility("hidden"))) PFN thunks[EXPORT_COUNT]; }

static XlAddInExportInfo* pExportInfo = nullptr;
static DnaCalcMdCallBack12 hostCallback = nullptr;
static bool removed = false;
static bool autoOpened = false;
static std::string xllPath;
static std::string lastError;

static void ShowHostError(const std::string& message)
{
	lastError = message;
	fprintf(stderr, "ExcelDna.Host: %s\n", message.c_str());
}

static bool fileExists(const std::string& p) { struct stat st; return stat(p.c_str(), &st) == 0 && S_ISREG(st.st_mode); }
static bool dirExists(const std::string& p) { struct stat st; return stat(p.c_str(), &st) == 0 && S_ISDIR(st.st_mode); }

static std::string ownPath()
{
	Dl_info info;
	if (dladdr((void*)&ownPath, &info) && info.dli_fname)
	{
		char* real = realpath(info.dli_fname, nullptr);
		std::string s = real ? real : info.dli_fname;
		free(real);
		return s;
	}
	return std::string();
}

static std::string dirOf(const std::string& p) { size_t i = p.find_last_of('/'); return i == std::string::npos ? "." : p.substr(0, i); }
static std::string stemOf(const std::string& p)
{
	std::string f = p.substr(p.find_last_of('/') == std::string::npos ? 0 : p.find_last_of('/') + 1);
	size_t i = f.find_last_of('.');
	return i == std::string::npos ? f : f.substr(0, i);
}

// Version-sort the numeric directories under <root>/host/fxr and return the newest libhostfxr.so.
static std::string hostfxrUnder(const std::string& root)
{
	std::string fxr = root + "/host/fxr";
	DIR* d = opendir(fxr.c_str());
	if (!d) return "";
	std::vector<std::string> versions;
	while (dirent* e = readdir(d))
		if (e->d_name[0] >= '0' && e->d_name[0] <= '9') versions.push_back(e->d_name);
	closedir(d);
	auto key = [](const std::string& v) { int a = 0, b = 0, c = 0; sscanf(v.c_str(), "%d.%d.%d", &a, &b, &c); return std::vector<int>{a, b, c, v.find('-') == std::string::npos}; };
	std::sort(versions.begin(), versions.end(), [&](const std::string& x, const std::string& y) { return key(x) > key(y); });
	for (auto& v : versions)
	{
		std::string lib = fxr + "/" + v + "/libhostfxr.so";
		if (fileExists(lib)) return lib;
	}
	return "";
}

// The nethost lookup (get_hostfxr_path) without the nethost library: DOTNET_ROOT, then the machine's install_location, then the usual places.
static std::string findHostfxr()
{
	std::vector<std::string> roots;
	if (const char* r = getenv("DOTNET_ROOT")) roots.push_back(r);
	if (FILE* f = fopen("/etc/dotnet/install_location", "r"))
	{
		char line[1024];
		if (fgets(line, sizeof line, f)) { std::string s = line; while (!s.empty() && (s.back() == '\n' || s.back() == '\r')) s.pop_back(); if (!s.empty()) roots.push_back(s); }
		fclose(f);
	}
	if (const char* h = getenv("HOME")) roots.push_back(std::string(h) + "/.dotnet");
	for (const char* r : { "/usr/lib/dotnet", "/usr/share/dotnet", "/usr/lib64/dotnet", "/opt/dotnet" }) roots.push_back(r);
	for (auto& r : roots)
	{
		std::string lib = hostfxrUnder(r);
		if (!lib.empty()) return lib;
	}
	return "";
}

static std::string tempDir;
static const std::string& TempDirPath()
{
	if (tempDir.empty())
	{
		const char* base = getenv("TMPDIR");
		std::string tmpl = std::string(base && *base ? base : "/tmp") + "/ExcelDna.Host.XXXXXX";
		std::vector<char> buf(tmpl.begin(), tmpl.end());
		buf.push_back(0);
		tempDir = mkdtemp(buf.data()) ? buf.data() : "/tmp";
	}
	return tempDir;
}

// Load CoreCLR and return the managed load_assembly_and_get_function_pointer.
static load_assembly_and_get_function_pointer_fn getLoadAssembly()
{
	std::string fxr = findHostfxr();
	if (fxr.empty()) { ShowHostError(".NET runtime not found: install .NET 6 or later or set DOTNET_ROOT."); return nullptr; }
	void* lib = dlopen(fxr.c_str(), RTLD_NOW | RTLD_LOCAL);
	if (!lib) { ShowHostError(std::string("Loading ") + fxr + " failed: " + dlerror()); return nullptr; }
	auto init = (hostfxr_initialize_for_runtime_config_fn)dlsym(lib, "hostfxr_initialize_for_runtime_config");
	auto getDelegate = (hostfxr_get_runtime_delegate_fn)dlsym(lib, "hostfxr_get_runtime_delegate");
	auto close = (hostfxr_close_fn)dlsym(lib, "hostfxr_close");
	if (!init || !getDelegate || !close) { ShowHostError("hostfxr is missing an export."); return nullptr; }

	// <add-in>.runtimeconfig.json beside the .xll wins; otherwise Microsoft.NETCore.App rolled forward to the newest installed major.
	std::string config = dirOf(xllPath) + "/" + stemOf(xllPath) + ".runtimeconfig.json";
	if (!fileExists(config))
	{
		config = TempDirPath() + "/ExcelDna.Host.runtimeconfig.json";
		FILE* f = fopen(config.c_str(), "w");
		if (!f) { ShowHostError("Saving ExcelDna.Host.runtimeconfig.json failed."); return nullptr; }
		const char* text = "{\n  \"runtimeOptions\": {\n    \"tfm\": \"net6.0\",\n    \"rollForward\": \"LatestMajor\",\n"
			"    \"framework\": { \"name\": \"Microsoft.NETCore.App\", \"version\": \"6.0.0\" }\n  }\n}\n";
		fputs(text, f);
		fclose(f);
	}
	hostfxr_handle cxt = nullptr;
	int rc = init(config.c_str(), nullptr, &cxt);
	if (rc < 0 || !cxt)
	{
		char msg[160];
		snprintf(msg, sizeof msg, ".NET runtime initialization failed: 0x%x (see host-error-codes.md in dotnet/runtime).", (unsigned)rc);
		ShowHostError(msg);
		if (cxt) close(cxt);
		return nullptr;
	}
	void* fn = nullptr;
	rc = getDelegate(cxt, hdt_load_assembly_and_get_function_pointer, &fn);
	close(cxt);
	if (rc != 0 || !fn) { char msg[96]; snprintf(msg, sizeof msg, "Get .NET runtime delegate failed: 0x%x", (unsigned)rc); ShowHostError(msg); return nullptr; }
	return (load_assembly_and_get_function_pointer_fn)fn;
}

static bool loadAndRun(XlAddInExportInfo* info)
{
	auto load = getLoadAssembly();
	if (!load) return false;
	std::string managed = dirOf(xllPath) + "/ExcelDna.ManagedHost.dll";
	if (!fileExists(managed)) { ShowHostError("ExcelDna.ManagedHost.dll is not beside " + xllPath); return false; }
	typedef short (*initialize_fn)(void*, void*, void*, unsigned char, void*);
	initialize_fn initialize = nullptr;
	int rc = load(managed.c_str(), "ExcelDna.ManagedHost.AddInInitialize, ExcelDna.ManagedHost", "Initialize",
		UNMANAGEDCALLERSONLY_METHOD, nullptr, (void**)&initialize);
	if (rc != 0 || !initialize)
	{
		char msg[96]; snprintf(msg, sizeof msg, "Loading ExcelDna.ManagedHost failed: 0x%x", (unsigned)rc);
		ShowHostError(msg);
		return false;
	}
	std::string temp = TempDirPath();
	// The module handle has no meaning off Windows (it addresses PE resources); managed code reads add-in files from disk.
	return initialize(info, nullptr, (void*)xllPath.c_str(), 1, (void*)temp.c_str()) != 0;
}

// LPenHelper reaches XLCALL32.DLL for formula-info (xlfFormulaInfo) on Windows; there is none here, so it reports failure.
static long LPenHelperUnavailable(int, void*) { return 0; }

static XlAddInExportInfo* CreateExportInfo()
{
	auto* info = new XlAddInExportInfo();
	memset(info, 0, sizeof *info);
	info->ExportInfoVersion = 10;
	info->pLPenHelper = LPenHelperUnavailable;
	info->ThunkTableLength = EXPORT_COUNT;
	info->ThunkTable = thunks;
	return info;
}

static bool EnsureInitialized()
{
	if (pExportInfo) return true;
	if (xllPath.empty()) xllPath = ownPath();
	XlAddInExportInfo* info = CreateExportInfo();
	if (!loadAndRun(info)) { delete info; return false; }
	pExportInfo = info;
	// The managed side reaches Excel12v through this entry (on Windows it finds MdCallBack12 in the process).
	if (hostCallback && info->pSetExcel12EntryPt) info->pSetExcel12EntryPt((void*)hostCallback);
	return true;
}

extern "C" {

EXPORT void DnaCalcBindMdCallBack12(DnaCalcMdCallBack12 callback)
{
	hostCallback = callback;
	if (pExportInfo && pExportInfo->pSetExcel12EntryPt) pExportInfo->pSetExcel12EntryPt((void*)callback);
}

short xlAutoRemove();
short xlAutoClose();

EXPORT short xlAutoOpen()
{
	short result = 0;
	if (autoOpened) { xlAutoRemove(); xlAutoClose(); }
	if (EnsureInitialized() && pExportInfo->pXlAutoOpen)
	{
		result = pExportInfo->pXlAutoOpen();
		removed = false;
		autoOpened = true;
	}
	return result;
}

EXPORT short xlAutoClose()
{
	short result = 0;
	if (EnsureInitialized() && pExportInfo->pXlAutoClose)
	{
		result = pExportInfo->pXlAutoClose();
		// CoreCLR cannot be unloaded and the library is linked -z nodelete: the add-in stays resident, as in the Windows host.
		if (removed) autoOpened = false;
	}
	return result;
}

EXPORT short xlAutoRemove()
{
	short result = 0;
	if (EnsureInitialized() && pExportInfo->pXlAutoRemove)
	{
		result = pExportInfo->pXlAutoRemove();
		removed = true;
	}
	return result;
}

EXPORT void xlAutoFree12(void* pXloper12)
{
	if (pExportInfo && pExportInfo->pXlAutoFree12) pExportInfo->pXlAutoFree12(pXloper12);
}

EXPORT LPXLOPER12 xlAddInManagerInfo12(LPXLOPER12 pXloper)
{
	static XLOPER12 result;
	static char16_t name[256];
	memset(&result, 0, sizeof result);
	result.xltype = xltypeErr;
	result.val.err = xlerrValue;
	if (pXloper && pXloper->xltype == xltypeNum && pXloper->val.num == 1.0)
	{
		if (xllPath.empty()) xllPath = ownPath();
		std::string stem = stemOf(xllPath);   // The Windows host reads the .dna Name attribute; the file name stands in.
		size_t length = std::min<size_t>(stem.size(), 254);
		name[0] = (char16_t)length;
		for (size_t i = 0; i < length; i++) name[1 + i] = (unsigned char)stem[i];
		result.xltype = xltypeStr;
		result.val.str = (XCHAR*)name;
	}
	return &result;
}

EXPORT void SetExcel12EntryPt(void* pexcel12New)
{
	if (EnsureInitialized() && pExportInfo->pSetExcel12EntryPt) pExportInfo->pSetExcel12EntryPt(pexcel12New);
}

EXPORT void SyncMacro(double param)
{
	if (EnsureInitialized() && pExportInfo->pSyncMacro) pExportInfo->pSyncMacro(param);
}

EXPORT LPXLOPER12 RegistrationInfo(LPXLOPER12 param)
{
	if (EnsureInitialized() && pExportInfo->pRegistrationInfo) return (LPXLOPER12)pExportInfo->pRegistrationInfo(param);
	return nullptr;
}

EXPORT void CalculationCanceled() { if (EnsureInitialized() && pExportInfo->pCalculationCanceled) pExportInfo->pCalculationCanceled(); }
EXPORT void CalculationEnded() { if (EnsureInitialized() && pExportInfo->pCalculationEnded) pExportInfo->pCalculationEnded(); }

} // extern "C"
