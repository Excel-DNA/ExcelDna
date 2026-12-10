//  Excel-DNA native loader for Linux (DNA Calc dc-viod1).
//  Replaces ExcelDna.Host (Windows: LoadLibrary, resources, MessageBox, x64 asm export table) with an ELF shared
//  object that hosts CoreCLR through hostfxr and gives the managed loader (ExcelDna.ManagedHost) the same
//  XlAddInExportInfo it gets on Windows. It is built against the portable xlcall.h; the host application binds its
//  Excel12 callback through DnaCalcBindMdCallBack12 before xlAutoOpen, as for any add-in built from the portable header.
//  Not built on Windows. Strings passed to managed code are UTF-8 here, UTF-16 in the Windows host.
#include "xlcall.h"
#include <ctype.h>
#include <dlfcn.h>
#include <dirent.h>
#include <stdint.h>
#include <stdlib.h>
#include <string.h>
#include <strings.h>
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
// The host's doorbell for queued macros (dc-f3f0p): callable from any thread; the host runs the macro on its own thread.
static void (*hostPostMacro)(const char16_t*) = nullptr;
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


static void InitPaths();

// ---- the .dna file beside the .xll (the Windows host's dnainfo.cpp: root tag attributes only) ----
struct DnaHeader
{
	std::string name, runtimeVersion, rollForward, runtimeFrameworkVersion, customRuntimeConfiguration, disableAssemblyContextUnload;
	bool found = false;
};

// Value of attribute `name` in `tag` (single or double quoted); the character before the name must be white space,
// which the Windows reader does not check (it would match XXXName="..." for Name).
static bool attributeValue(const std::string& tag, const std::string& name, std::string& value)
{
	size_t at = 0;
	while ((at = tag.find(name + "=", at)) != std::string::npos)
	{
		if (at > 0 && !isspace((unsigned char)tag[at - 1])) { at += name.size(); continue; }
		size_t q = at + name.size() + 1;
		if (q >= tag.size() || (tag[q] != '"' && tag[q] != '\'')) return false;
		size_t end = tag.find(tag[q], q + 1);
		if (end == std::string::npos) return false;
		value = tag.substr(q + 1, end - q - 1);
		return true;
	}
	return false;
}

static const DnaHeader& dnaHeader()
{
	static DnaHeader header;
	static bool read = false;
	if (read) return header;
	read = true;
	InitPaths();
	std::string path = dirOf(xllPath) + "/" + stemOf(xllPath) + ".dna";
	FILE* f = fopen(path.c_str(), "rb");
	if (!f) return header;
	std::string text;
	char buf[4096];
	size_t n;
	while ((n = fread(buf, 1, sizeof buf, f)) > 0) text.append(buf, n);
	fclose(f);
	size_t start = text.find("<DnaLibrary");
	size_t end = start == std::string::npos ? start : text.find('>', start);
	if (end == std::string::npos) return header;
	std::string root = text.substr(start, end - start + 1);
	header.found = true;
	attributeValue(root, "Name", header.name);
	attributeValue(root, "RuntimeVersion", header.runtimeVersion);
	attributeValue(root, "RollForward", header.rollForward);
	attributeValue(root, "RuntimeFrameworkVersion", header.runtimeFrameworkVersion);
	attributeValue(root, "CustomRuntimeConfiguration", header.customRuntimeConfiguration);
	attributeValue(root, "DisableAssemblyContextUnload", header.disableAssemblyContextUnload);
	return header;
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


// ---- a packed add-in (exceldna-pack-linux): the assemblies and the .dna are appended to this very file ----
// Unpacked into the temp directory; xllPath then names a .xll there, so everything the host and the managed loader
// find "beside the .xll" is found.
static void UnpackIfPacked(const std::string& self)
{
	FILE* f = fopen(self.c_str(), "rb");
	if (!f) return;
	char trailer[8 + 8 + 17];
	if (fseek(f, -(long)sizeof trailer, SEEK_END) != 0 || fread(trailer, 1, sizeof trailer, f) != sizeof trailer ||
		memcmp(trailer + 16, "EXCELDNAPACK-LNX", 17) != 0) { fclose(f); return; }
	uint64_t offset, length;
	memcpy(&offset, trailer, 8);
	memcpy(&length, trailer + 8, 8);
	std::string dir = TempDirPath();
	fseek(f, (long)offset, SEEK_SET);
	uint64_t consumed = 0;
	while (consumed < length)
	{
		uint32_t nameLength;
		uint64_t size;
		if (fread(&nameLength, 4, 1, f) != 1 || nameLength > 255) break;
		std::string name(nameLength, '\0');
		if (fread(&name[0], 1, nameLength, f) != nameLength || fread(&size, 8, 1, f) != 1) break;
		std::vector<char> data(size);
		if (size && fread(data.data(), 1, size, f) != size) break;
		consumed += 4 + nameLength + 8 + size;
		if (name.find('/') != std::string::npos || name == "..") continue;
		if (FILE* o = fopen((dir + "/" + name).c_str(), "wb")) { fwrite(data.data(), 1, size, o); fclose(o); }
	}
	fclose(f);
	// The managed loader finds the add-in's files beside this path and registers functions against it: a link to the
	// real file in the unpacked directory serves both (the C API dispatcher resolves the module by file identity).
	std::string link = dir + "/" + stemOf(self) + ".xll";
	if (symlink(self.c_str(), link.c_str()) == 0) xllPath = link;
}

static bool pathsReady = false;
static void InitPaths()
{
	if (pathsReady) return;
	pathsReady = true;
	if (xllPath.empty()) xllPath = ownPath();
	UnpackIfPacked(xllPath);
}

// Load CoreCLR and return the managed load_assembly_and_get_function_pointer.
static load_assembly_and_get_function_pointer_fn loadAssembly = nullptr;
static load_assembly_and_get_function_pointer_fn getLoadAssemblyOnce();
// The runtime is started once per process; a reload reuses its delegate.
static load_assembly_and_get_function_pointer_fn getLoadAssembly()
{
	if (!loadAssembly) loadAssembly = getLoadAssemblyOnce();
	return loadAssembly;
}

static load_assembly_and_get_function_pointer_fn getLoadAssemblyOnce()
{
	std::string fxr = findHostfxr();
	if (fxr.empty()) { ShowHostError(".NET runtime not found: install .NET 6 or later or set DOTNET_ROOT."); return nullptr; }
	void* lib = dlopen(fxr.c_str(), RTLD_NOW | RTLD_LOCAL);
	if (!lib) { ShowHostError(std::string("Loading ") + fxr + " failed: " + dlerror()); return nullptr; }
	auto init = (hostfxr_initialize_for_runtime_config_fn)dlsym(lib, "hostfxr_initialize_for_runtime_config");
	auto getDelegate = (hostfxr_get_runtime_delegate_fn)dlsym(lib, "hostfxr_get_runtime_delegate");
	auto close = (hostfxr_close_fn)dlsym(lib, "hostfxr_close");
	if (!init || !getDelegate || !close) { ShowHostError("hostfxr is missing an export."); return nullptr; }

	// The .dna options, as the Windows host applies them: CustomRuntimeConfiguration names a runtimeconfig.json beside the .xll;
	// otherwise one is written from RuntimeVersion (major, default 6), RuntimeFrameworkVersion and RollForward.
	// Without a RollForward the Linux default is LatestMajor (the Windows host leaves hostfxr's default, Minor).
	// Next to the .xll, <add-in>.runtimeconfig.json is used when the .dna names nothing.
	const DnaHeader& dna = dnaHeader();
	std::string config;
	if (!dna.customRuntimeConfiguration.empty() && fileExists(dirOf(xllPath) + "/" + dna.customRuntimeConfiguration))
		config = dirOf(xllPath) + "/" + dna.customRuntimeConfiguration;
	else if (dna.customRuntimeConfiguration.empty() && fileExists(dirOf(xllPath) + "/" + stemOf(xllPath) + ".runtimeconfig.json"))
		config = dirOf(xllPath) + "/" + stemOf(xllPath) + ".runtimeconfig.json";
	else
	{
		int major = 6;
		if (dna.runtimeVersion.size() > 1 && dna.runtimeVersion[0] == 'v' && isdigit((unsigned char)dna.runtimeVersion[1]))
			major = atoi(dna.runtimeVersion.c_str() + 1);
		if (major < 6) major = 6;   // v4.0 names the .NET Framework: not hostable here, so the .NET 6 floor applies
		std::string version = !dna.runtimeFrameworkVersion.empty() ? dna.runtimeFrameworkVersion : std::to_string(major) + ".0.0";
		std::string roll = !dna.rollForward.empty() ? dna.rollForward : "LatestMajor";
		config = TempDirPath() + "/ExcelDna.Host.runtimeconfig.json";
		FILE* f = fopen(config.c_str(), "w");
		if (!f) { ShowHostError("Saving ExcelDna.Host.runtimeconfig.json failed."); return nullptr; }
		fprintf(f, "{\n  \"runtimeOptions\": {\n    \"tfm\": \"net%d.0\",\n    \"rollForward\": \"%s\",\n"
			"    \"framework\": { \"name\": \"Microsoft.NETCore.App\", \"version\": \"%s\" }\n  }\n}\n", major, roll.c_str(), version.c_str());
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
	// As the Windows host: the add-in's load context is collectible unless the .dna says DisableAssemblyContextUnload="true",
	// so a reload (Add-in Manager off and on) releases the previous one (DNA Calc dc-v6uj1).
	const std::string& disable = dnaHeader().disableAssemblyContextUnload;
	unsigned char keep = strcasecmp(disable.c_str(), "true") == 0 ? 1 : 0;
	return initialize(info, nullptr, (void*)xllPath.c_str(), keep, (void*)temp.c_str()) != 0;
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

// After the add-in is removed and closed its managed side has unloaded: the export table's delegates are gone. Forget
// them, as the Windows host's Uninitialize does, so the next xlAutoOpen loads the managed side afresh (DNA Calc dc-v6uj1).
extern "C" { static void ForgetRtdManaged(); }

static void Uninitialize()
{
	delete pExportInfo;
	pExportInfo = nullptr;
	for (int i = 0; i < EXPORT_COUNT; i++) thunks[i] = nullptr;
}

static bool EnsureInitialized()
{
	if (pExportInfo) return true;
	InitPaths();
	XlAddInExportInfo* info = CreateExportInfo();
	if (!loadAndRun(info)) { delete info; return false; }
	pExportInfo = info;
	// The managed side reaches Excel12v through this entry (on Windows it finds MdCallBack12 in the process).
	if (hostCallback && info->pSetExcel12EntryPt) info->pSetExcel12EntryPt((void*)hostCallback);
	return true;
}

extern "C" {

EXPORT void DnaCalcBindPostMacro(void (*post)(const char16_t*)) { hostPostMacro = post; }

// The managed side finds this export in the .xll and rings it (SynchronizationManager.QueueAsMacro): returns 0 when the host has no doorbell.
EXPORT int DnaCalcPostMacro(const char16_t* macroName)
{
	if (!hostPostMacro) return 0;
	hostPostMacro(macroName);
	return 1;
}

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
		// CoreCLR cannot be unloaded and the library is linked -z nodelete: the runtime stays resident, as in the Windows host,
		// while the add-in's managed side is released and loaded again by the next xlAutoOpen.
		if (removed)
		{
			// The managed RTD table belongs to the released side too.
			ForgetRtdManaged();
			Uninitialize();
			autoOpened = false;
		}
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
		InitPaths();
		std::string stem = dnaHeader().name.empty() ? stemOf(xllPath) : dnaHeader().name;   // the .dna Name, else the file name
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

// ---- RTD servers without COM (DNA Calc dc-5rwgm) ----
// The host drives the add-in's RTD servers through these exports (calc_xll_host::rtd documents the ABI): it creates the
// server for a ProgID, then calls it as Excel calls an IRtdServer, and hands it the update callbacks at ServerStart. The
// managed side (ExcelDna.Integration LinuxRtd) fills the table at xlAutoOpen; until then nothing is served.
struct DnaCalcRtdValue { int32_t vt; int32_t reserved; double number; const char16_t* text; int32_t length; int32_t reserved2; };
typedef int32_t (*DnaCalcRtdSink)(void* context, int32_t status, int32_t topic, const DnaCalcRtdValue* value);
struct DnaCalcRtdEvents;
struct DnaCalcRtdManaged
{
	int64_t (*create)(const char16_t* progId);
	int32_t (*serverStart)(int64_t server, const DnaCalcRtdEvents* events, int32_t* started);
	int32_t (*connectData)(int64_t server, int32_t topic, const char16_t* const* strings, int32_t count, DnaCalcRtdSink sink, void* context);
	int32_t (*refreshData)(int64_t server, DnaCalcRtdSink sink, void* context, int32_t* count);
	int32_t (*disconnectData)(int64_t server, int32_t topic);
	int32_t (*heartbeat)(int64_t server, int32_t* alive);
	int32_t (*serverTerminate)(int64_t server);
};
static DnaCalcRtdManaged rtdManaged = {};
static void ForgetRtdManaged() { rtdManaged = {}; }
static int32_t rtdHostVersion = 0;
static const int32_t RTD_E_UNEXPECTED = (int32_t)0x8000FFFF;

// The host serves RTD through the exports below (version 1); called before xlAutoOpen.
EXPORT void DnaCalcBindRtd(int32_t version) { rtdHostVersion = version; }
// The managed side asks whether the host drives RTD, and gives its table.
EXPORT int32_t DnaCalcRtdHostVersion() { return rtdHostVersion; }
EXPORT void DnaCalcSetRtdManaged(const DnaCalcRtdManaged* table) { rtdManaged = table ? *table : DnaCalcRtdManaged{}; }

EXPORT int64_t DnaCalcRtdCreate(const char16_t* progId) { return rtdManaged.create ? rtdManaged.create(progId) : 0; }
EXPORT int32_t DnaCalcRtdServerStart(int64_t server, const DnaCalcRtdEvents* events, int32_t* started)
{ return rtdManaged.serverStart ? rtdManaged.serverStart(server, events, started) : RTD_E_UNEXPECTED; }
EXPORT int32_t DnaCalcRtdConnectData(int64_t server, int32_t topic, const char16_t* const* strings, int32_t count, DnaCalcRtdSink sink, void* context)
{ return rtdManaged.connectData ? rtdManaged.connectData(server, topic, strings, count, sink, context) : RTD_E_UNEXPECTED; }
EXPORT int32_t DnaCalcRtdRefreshData(int64_t server, DnaCalcRtdSink sink, void* context, int32_t* count)
{ return rtdManaged.refreshData ? rtdManaged.refreshData(server, sink, context, count) : RTD_E_UNEXPECTED; }
EXPORT int32_t DnaCalcRtdDisconnectData(int64_t server, int32_t topic)
{ return rtdManaged.disconnectData ? rtdManaged.disconnectData(server, topic) : RTD_E_UNEXPECTED; }
EXPORT int32_t DnaCalcRtdHeartbeat(int64_t server, int32_t* alive)
{ return rtdManaged.heartbeat ? rtdManaged.heartbeat(server, alive) : RTD_E_UNEXPECTED; }
EXPORT int32_t DnaCalcRtdServerTerminate(int64_t server)
{ return rtdManaged.serverTerminate ? rtdManaged.serverTerminate(server) : RTD_E_UNEXPECTED; }

} // extern "C"
