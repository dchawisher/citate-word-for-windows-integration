// Standalone Windows test: actual MFC wrappers with a fake IDispatch, never Word.
#include "zoteroWinWordIntegration.h"
#include <cassert>
#include <fstream>
#include <sstream>
#include <string>

class FakeDispatch : public IDispatch {
public:
	bool fail = false;
	bool sawBoolean = false;
	ULONG references = 1;
	HRESULT __stdcall QueryInterface(REFIID iid, void** result) override {
		if (iid != IID_IUnknown && iid != IID_IDispatch) return E_NOINTERFACE;
		*result = this; AddRef(); return S_OK;
	}
	ULONG __stdcall AddRef() override { return ++references; }
	ULONG __stdcall Release() override { return --references; }
	HRESULT __stdcall GetTypeInfoCount(UINT* count) override { *count = 0; return S_OK; }
	HRESULT __stdcall GetTypeInfo(UINT, LCID, ITypeInfo**) override { return E_NOTIMPL; }
	HRESULT __stdcall GetIDsOfNames(REFIID, LPOLESTR*, UINT, LCID, DISPID*) override { return E_NOTIMPL; }
	HRESULT __stdcall Invoke(DISPID id, REFIID, LCID, WORD flags, DISPPARAMS* args,
		VARIANT* result, EXCEPINFO*, UINT*) override {
		if (fail) return E_FAIL;
		if (id == 1 && flags == DISPATCH_PROPERTYGET) {
			result->vt = VT_I4; result->lVal = 35; return S_OK;
		}
		if (id == 2 && flags == DISPATCH_PROPERTYPUT) {
			assert(args->cArgs == 1 && args->rgvarg[0].vt == VT_BOOL);
			assert(args->rgvarg[0].boolVal == VARIANT_TRUE);
			sawBoolean = true; return S_OK;
		}
		return DISP_E_MEMBERNOTFOUND;
	}
};

std::string readFile(const std::wstring& path) {
	std::ifstream stream(path, std::ios::binary);
	std::ostringstream contents;
	contents << stream.rdbuf();
	return contents.str();
}

int wmain(int argc, wchar_t** argv) {
	assert(argc >= 2);
	const std::wstring path = argv[1];
	if (argc == 3) {
		assert(setDebugLogPath(path.c_str()) == ERROR_SUCCESS);
		WordCallTrace unfinished("test::interrupted-call");
		ExitProcess(0); // No destructor/flush: verify the BEGIN survives outside this process.
	}
	assert(AfxWinInit(GetModuleHandleW(NULL), NULL, GetCommandLineW(), 0));
	FakeDispatch dispatch;
	CField field(&dispatch);
	assert(field.get_Type() == 35);
	assert(GetFileAttributesW(path.c_str()) == INVALID_FILE_ATTRIBUTES);
	assert(setDebugLogPath(path.c_str()) == ERROR_SUCCESS);
	assert(field.get_Type() == 35);
	field.put_Locked(TRUE);
	assert(dispatch.sawBoolean);
	std::string output = readFile(path);
	assert(output.find("BEGIN CField::get_Type") != std::string::npos);
	assert(output.find("RETURN CField::get_Type") != std::string::npos);
	assert(output.find("RETURN CField::put_Locked") != std::string::npos);
	dispatch.fail = true;
	bool caught = false;
	try { field.get_Type(); }
	catch (CException* error) { caught = true; error->Delete(); }
	assert(caught);
	assert(readFile(path).find("THROW CField::get_Type") != std::string::npos);
	assert(traceWordHRESULT("test::HRESULT", []() { return E_FAIL; }) == E_FAIL);
	assert(readFile(path).find("hr=0x80004005") != std::string::npos);
	assert(setDebugLogPath(L"") == ERROR_SUCCESS);
	output = readFile(path);
	dispatch.fail = false;
	assert(field.get_Type() == 35);
	assert(readFile(path) == output);
	{
		std::ofstream seed(path, std::ios::binary | std::ios::app);
		seed << std::string(10 * 1024 * 1024, 'x');
	}
	assert(setDebugLogPath(path.c_str()) == ERROR_SUCCESS);
	assert(field.get_Type() == 35);
	assert(readFile(path).size() < 1024);
	assert(readFile(path + L".1").find(output) == 0);
	assert(setDebugLogPath(L"") == ERROR_SUCCESS);
	assert(setDebugLogPath((path + L"\\missing\\log").c_str()) != ERROR_SUCCESS);
	assert(field.get_Type() == 35); // A bad log path cannot change COM behavior.
	assert(setDebugLogPath(path.c_str()) == ERROR_SUCCESS);
	assert(field.get_Type() == 35);
	assert(setDebugLogPath(L"") == ERROR_SUCCESS);
	puts("PASS native disabled/enabled, actual MFC marshalling, exception, HRESULT, rotation, and failed path");
	return 0;
}
