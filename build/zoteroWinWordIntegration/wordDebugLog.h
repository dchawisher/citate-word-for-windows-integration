#pragma once

// Logging never calls back into JavaScript or Word. In particular, do not
// inspect COM objects/arguments while diagnosing a failing Word call.
extern "C" __declspec(dllexport) DWORD __stdcall setDebugLogPath(const wchar_t* path) noexcept;

class WordCallTrace {
public:
	WordCallTrace(const char* name) noexcept;
	~WordCallTrace() noexcept;
	void failed() noexcept { outcome = "THROW"; }
	void result(HRESULT value) noexcept { hr = value; hasResult = true; }
	WordCallTrace(const WordCallTrace&) = delete;
	WordCallTrace& operator=(const WordCallTrace&) = delete;
private:
	const char* name;
	const char* outcome = "RETURN";
	LONGLONG id = 0;
	ULONGLONG started = 0;
	HRESULT hr = S_OK;
	bool hasResult = false;
};

template<typename Call>
HRESULT traceWordHRESULT(const char* name, Call call) {
	WordCallTrace trace(name);
	try {
		HRESULT hr = call();
		trace.result(hr);
		return hr;
	}
	catch (...) {
		trace.failed();
		throw;
	}
}
