#include <windows.h>
#include "wordDebugLog.h"
#include <cstdio>
#include <string>

namespace {
	SRWLOCK logLock = SRWLOCK_INIT;
	HANDLE logFile = INVALID_HANDLE_VALUE;
	std::wstring logPath;
	volatile LONG enabled = 0;
	alignas(8) volatile LONGLONG sequence = 0;
	const LONGLONG logLimit = 10 * 1024 * 1024;

	class LogLock {
	public:
		LogLock() noexcept { AcquireSRWLockExclusive(&logLock); }
		~LogLock() noexcept { ReleaseSRWLockExclusive(&logLock); }
	};

	void closeLog() noexcept {
		InterlockedExchange(&enabled, 0);
		if (logFile != INVALID_HANDLE_VALUE) CloseHandle(logFile);
		logFile = INVALID_HANDLE_VALUE;
	}

	void openLog() noexcept {
		logFile = CreateFileW(logPath.c_str(), FILE_APPEND_DATA | FILE_READ_ATTRIBUTES, FILE_SHARE_READ,
			NULL, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
		InterlockedExchange(&enabled, logFile != INVALID_HANDLE_VALUE);
	}

	void writeLog(const char* event, const char* name, LONGLONG id,
		ULONGLONG elapsed, bool hasResult = false, HRESULT hr = S_OK) noexcept {
		if (!InterlockedCompareExchange(&enabled, 0, 0)) return;
		LogLock lock;
		try {
			if (logFile == INVALID_HANDLE_VALUE) return;
			LARGE_INTEGER size;
			if (!GetFileSizeEx(logFile, &size)) { closeLog(); return; }
			if (size.QuadPart >= logLimit) {
				std::wstring previous = logPath + L".1";
				closeLog();
				if (!MoveFileExW(logPath.c_str(), previous.c_str(), MOVEFILE_REPLACE_EXISTING)) return;
				openLog();
				if (logFile == INVALID_HANDLE_VALUE) return;
			}
			SYSTEMTIME time;
			GetSystemTime(&time);
			char result[32] = "";
			if (hasResult) sprintf_s(result, " hr=0x%08lX", static_cast<unsigned long>(hr));
			char line[1024];
			int length = sprintf_s(line,
				"%04u-%02u-%02uT%02u:%02u:%02u.%03uZ pid=%lu tid=%lu #%lld %s %s elapsed=%llums%s\r\n",
				time.wYear, time.wMonth, time.wDay, time.wHour, time.wMinute, time.wSecond,
				time.wMilliseconds, GetCurrentProcessId(), GetCurrentThreadId(), id,
				event, name, elapsed, result);
			if (length <= 0) { closeLog(); return; }
			DWORD written;
			// WriteFile is synchronous and unbuffered by this process. Records are in
			// the OS before the COM call starts; no background queue or JS callbacks.
			if (!WriteFile(logFile, line, length, &written, NULL) || written != length) closeLog();
		}
		catch (...) {
			closeLog();
		}
	}
}

DWORD __stdcall setDebugLogPath(const wchar_t* path) noexcept {
	LogLock lock;
	try {
		if (path && logPath == path && logFile != INVALID_HANDLE_VALUE) return ERROR_SUCCESS;
		closeLog();
		logPath = path ? path : L"";
		if (logPath.empty()) return ERROR_SUCCESS;
		openLog();
		return logFile == INVALID_HANDLE_VALUE ? GetLastError() : ERROR_SUCCESS;
	}
	catch (...) {
		closeLog();
		return ERROR_NOT_ENOUGH_MEMORY;
	}
}

WordCallTrace::WordCallTrace(const char* name) noexcept : name(name) {
	if (!InterlockedCompareExchange(&enabled, 0, 0)) return;
	id = InterlockedIncrement64(&sequence);
	started = GetTickCount64();
	writeLog("BEGIN", name, id, 0);
}

WordCallTrace::~WordCallTrace() noexcept {
	if (id) writeLog(outcome, name, id, GetTickCount64() - started, hasResult, hr);
}
