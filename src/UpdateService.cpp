#include "UpdateService.h"

#include <windows.h>
#include <bcrypt.h>
#include <winhttp.h>

#include <algorithm>
#include <cwctype>
#include <sstream>
#include <vector>

namespace {
constexpr wchar_t kGitHubHost[] = L"github.com";
constexpr wchar_t kLatestReleasePath[] = L"/Laynholt/FileRenamer/releases/latest";
constexpr wchar_t kReleaseDownloadPrefix[] = L"/Laynholt/FileRenamer/releases/download/";
constexpr wchar_t kReleaseExeName[] = L"FileRenamer.exe";
constexpr wchar_t kReleaseChecksumName[] = L"SHA256SUMS.txt";
constexpr wchar_t kUserAgent[] = L"FileRenamer-Updater/1.2";
constexpr size_t kMaxChecksumAssetBytes = 64 * 1024;
constexpr DWORD kDownloadChunkBytes = 32 * 1024;

bool IsCanceled(const std::atomic_bool* cancelFlag) {
    return cancelFlag && cancelFlag->load(std::memory_order_relaxed);
}

std::wstring LowerAscii(const std::wstring& value) {
    std::wstring out;
    out.reserve(value.size());
    for (wchar_t ch : value) {
        out.push_back(static_cast<wchar_t>(towlower(ch)));
    }
    return out;
}

bool IsHexChar(char ch) {
    return (ch >= '0' && ch <= '9') || (ch >= 'a' && ch <= 'f') || (ch >= 'A' && ch <= 'F');
}

char LowerHexChar(char ch) {
    return (ch >= 'A' && ch <= 'F') ? static_cast<char>(ch - 'A' + 'a') : ch;
}

std::string TrimAscii(const std::string& value) {
    size_t start = 0;
    while (start < value.size() && (value[start] == ' ' || value[start] == '\t' || value[start] == '\r' || value[start] == '\n')) {
        ++start;
    }
    size_t end = value.size();
    while (end > start && (value[end - 1] == ' ' || value[end - 1] == '\t' || value[end - 1] == '\r' || value[end - 1] == '\n')) {
        --end;
    }
    return value.substr(start, end - start);
}

bool HasValidPeHeader(const std::wstring& filePath) {
    HANDLE file = CreateFileW(
        filePath.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr,
        OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr
    );
    if (file == INVALID_HANDLE_VALUE) {
        return false;
    }

    LARGE_INTEGER fileSize = {};
    BYTE header[2] = {};
    DWORD bytesRead = 0;
    const bool ok = GetFileSizeEx(file, &fileSize) &&
                    fileSize.QuadPart >= 64 &&
                    ReadFile(file, header, sizeof(header), &bytesRead, nullptr) &&
                    bytesRead == 2 &&
                    header[0] == 'M' &&
                    header[1] == 'Z';
    CloseHandle(file);
    return ok;
}

std::uint64_t QueryContentLength(HINTERNET request) {
    wchar_t buffer[64] = {};
    DWORD bytes = sizeof(buffer);
    if (!WinHttpQueryHeaders(
            request,
            WINHTTP_QUERY_CONTENT_LENGTH,
            WINHTTP_HEADER_NAME_BY_INDEX,
            buffer,
            &bytes,
            WINHTTP_NO_HEADER_INDEX)) {
        return 0;
    }
    return _wcstoui64(buffer, nullptr, 10);
}

class WinHttpHandle {
public:
    explicit WinHttpHandle(HINTERNET handle = nullptr)
        : m_handle(handle) {
    }

    ~WinHttpHandle() {
        if (m_handle) {
            WinHttpCloseHandle(m_handle);
            m_handle = nullptr;
        }
    }

    WinHttpHandle(const WinHttpHandle&) = delete;
    WinHttpHandle& operator=(const WinHttpHandle&) = delete;

    WinHttpHandle(WinHttpHandle&& other) noexcept
        : m_handle(other.m_handle) {
        other.m_handle = nullptr;
    }

    WinHttpHandle& operator=(WinHttpHandle&& other) noexcept {
        if (this == &other) {
            return *this;
        }
        if (m_handle) {
            WinHttpCloseHandle(m_handle);
        }
        m_handle = other.m_handle;
        other.m_handle = nullptr;
        return *this;
    }

    HINTERNET get() const {
        return m_handle;
    }

    explicit operator bool() const {
        return m_handle != nullptr;
    }

private:
    HINTERNET m_handle;
};

std::wstring FormatWin32Error(DWORD errorCode) {
    wchar_t* buffer = nullptr;
    const DWORD chars = FormatMessageW(
        FORMAT_MESSAGE_ALLOCATE_BUFFER | FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS,
        nullptr,
        errorCode,
        MAKELANGID(LANG_NEUTRAL, SUBLANG_DEFAULT),
        reinterpret_cast<LPWSTR>(&buffer),
        0,
        nullptr
    );

    if (chars == 0 || !buffer) {
        std::wstringstream stream;
        stream << L"Код ошибки: " << errorCode;
        return stream.str();
    }

    std::wstring message(buffer, chars);
    LocalFree(buffer);

    while (!message.empty() && (message.back() == L'\r' || message.back() == L'\n' || message.back() == L' ')) {
        message.pop_back();
    }
    return message;
}

bool QueryRequestOptionString(HINTERNET request, DWORD option, std::wstring& value) {
    DWORD bytes = 0;
    if (!WinHttpQueryOption(request, option, WINHTTP_NO_OUTPUT_BUFFER, &bytes)) {
        if (GetLastError() != ERROR_INSUFFICIENT_BUFFER) {
            return false;
        }
    }

    if (bytes == 0) {
        return false;
    }

    std::wstring buffer(bytes / sizeof(wchar_t), L'\0');
    if (!WinHttpQueryOption(request, option, buffer.data(), &bytes)) {
        return false;
    }

    value.assign(buffer.c_str());
    return !value.empty();
}

bool QueryLocationHeader(HINTERNET request, std::wstring& location) {
    DWORD bytes = 0;
    if (!WinHttpQueryHeaders(
            request,
            WINHTTP_QUERY_LOCATION,
            WINHTTP_HEADER_NAME_BY_INDEX,
            WINHTTP_NO_OUTPUT_BUFFER,
            &bytes,
            WINHTTP_NO_HEADER_INDEX)) {
        if (GetLastError() != ERROR_INSUFFICIENT_BUFFER) {
            return false;
        }
    }

    if (bytes == 0) {
        return false;
    }

    std::wstring buffer(bytes / sizeof(wchar_t), L'\0');
    if (!WinHttpQueryHeaders(
            request,
            WINHTTP_QUERY_LOCATION,
            WINHTTP_HEADER_NAME_BY_INDEX,
            buffer.data(),
            &bytes,
            WINHTTP_NO_HEADER_INDEX)) {
        return false;
    }

    location.assign(buffer.c_str());
    return !location.empty();
}

std::wstring ExtractTagFromUrl(const std::wstring& url) {
    const std::wstring token = L"/releases/tag/";
    const size_t tagStart = url.find(token);
    if (tagStart == std::wstring::npos) {
        return L"";
    }

    size_t valueStart = tagStart + token.size();
    size_t valueEnd = url.find_first_of(L"?#", valueStart);
    if (valueEnd == std::wstring::npos) {
        valueEnd = url.size();
    }
    if (valueEnd <= valueStart) {
        return L"";
    }

    std::wstring tag = url.substr(valueStart, valueEnd - valueStart);
    while (!tag.empty() && tag.back() == L'/') {
        tag.pop_back();
    }
    return tag;
}

std::vector<int> ParseVersionParts(const std::wstring& version) {
    std::vector<int> parts;
    int current = -1;

    for (wchar_t ch : version) {
        if (iswdigit(ch)) {
            if (current < 0) {
                current = 0;
            }
            current = (current * 10) + static_cast<int>(ch - L'0');
            continue;
        }

        if (current >= 0) {
            parts.push_back(current);
            current = -1;
        }

        if (ch != L'.') {
            break;
        }
    }

    if (current >= 0) {
        parts.push_back(current);
    }

    return parts;
}

std::wstring EscapePowerShellSingleQuoted(const std::wstring& value) {
    std::wstring escaped;
    escaped.reserve(value.size());

    for (wchar_t ch : value) {
        if (ch == L'\'') {
            escaped += L"''";
        } else {
            escaped.push_back(ch);
        }
    }

    return escaped;
}

std::wstring GetWindowsPowerShellPath() {
    wchar_t systemDirectory[MAX_PATH] = {};
    const UINT length = GetSystemDirectoryW(systemDirectory, MAX_PATH);
    if (length == 0 || length >= MAX_PATH) {
        return L"";
    }

    std::wstring path = systemDirectory;
    if (!path.empty() && path.back() != L'\\') {
        path.push_back(L'\\');
    }
    path += L"WindowsPowerShell\\v1.0\\powershell.exe";
    return path;
}
} // namespace

UpdateCheckResult UpdateService::CheckForUpdates(const std::wstring& currentVersion) const {
    UpdateCheckResult result = {};

    std::wstring latestTag;
    if (!ResolveLatestReleaseTag(latestTag, result.errorMessage)) {
        result.success = false;
        return result;
    }

    const std::wstring latestVersion = NormalizeVersionFromTag(latestTag);
    const int compareResult = CompareVersions(currentVersion, latestVersion);

    result.success = true;
    result.updateAvailable = (compareResult < 0);
    result.latestTag = latestTag;
    result.latestVersion = latestVersion;
    return result;
}

bool UpdateService::DownloadReleaseExecutable(const std::wstring& tag,
                                              const std::wstring& destinationPath,
                                              std::wstring& errorMessage,
                                              const ProgressCallback& onProgress,
                                              const std::atomic_bool* cancelFlag,
                                              int attempt,
                                              int maxAttempts) const {
    if (tag.empty() || destinationPath.empty()) {
        errorMessage = L"Неверные параметры загрузки обновления";
        return false;
    }

    if (IsCanceled(cancelFlag)) {
        errorMessage = L"Загрузка отменена";
        return false;
    }

    const std::wstring requestPath = std::wstring(kReleaseDownloadPrefix) + tag + L"/" + kReleaseExeName;

    WinHttpHandle session(WinHttpOpen(
        kUserAgent,
        WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
        WINHTTP_NO_PROXY_NAME,
        WINHTTP_NO_PROXY_BYPASS,
        0
    ));
    if (!session) {
        errorMessage = L"Не удалось инициализировать WinHTTP: " + FormatWin32Error(GetLastError());
        return false;
    }
    WinHttpSetTimeouts(session.get(), 10000, 10000, 15000, 30000);

    WinHttpHandle connection(WinHttpConnect(session.get(), kGitHubHost, INTERNET_DEFAULT_HTTPS_PORT, 0));
    if (!connection) {
        errorMessage = L"Не удалось подключиться к GitHub: " + FormatWin32Error(GetLastError());
        return false;
    }

    WinHttpHandle request(WinHttpOpenRequest(
        connection.get(),
        L"GET",
        requestPath.c_str(),
        nullptr,
        WINHTTP_NO_REFERER,
        WINHTTP_DEFAULT_ACCEPT_TYPES,
        WINHTTP_FLAG_SECURE
    ));
    if (!request) {
        errorMessage = L"Не удалось создать HTTP-запрос: " + FormatWin32Error(GetLastError());
        return false;
    }

    if (!WinHttpSendRequest(
            request.get(),
            WINHTTP_NO_ADDITIONAL_HEADERS,
            0,
            WINHTTP_NO_REQUEST_DATA,
            0,
            0,
            0)) {
        errorMessage = L"Не удалось отправить запрос на загрузку: " + FormatWin32Error(GetLastError());
        return false;
    }

    if (!WinHttpReceiveResponse(request.get(), nullptr)) {
        errorMessage = L"Не удалось получить ответ сервера: " + FormatWin32Error(GetLastError());
        return false;
    }

    DWORD statusCode = 0;
    DWORD statusSize = sizeof(statusCode);
    if (!WinHttpQueryHeaders(
            request.get(),
            WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
            WINHTTP_HEADER_NAME_BY_INDEX,
            &statusCode,
            &statusSize,
            WINHTTP_NO_HEADER_INDEX)) {
        errorMessage = L"Не удалось получить HTTP-статус: " + FormatWin32Error(GetLastError());
        return false;
    }

    if (statusCode != 200) {
        std::wstringstream stream;
        stream << L"Сервер вернул HTTP " << statusCode << L" при загрузке обновления";
        errorMessage = stream.str();
        return false;
    }

    const std::uint64_t totalBytes = QueryContentLength(request.get());
    std::uint64_t downloadedBytes = 0;

    if (onProgress) {
        onProgress(UpdateDownloadProgress{
            UpdateDownloadProgress::Stage::Downloading,
            downloadedBytes,
            totalBytes,
            attempt,
            maxAttempts
        });
    }

    HANDLE fileHandle = CreateFileW(
        destinationPath.c_str(),
        GENERIC_WRITE,
        0,
        nullptr,
        CREATE_ALWAYS,
        FILE_ATTRIBUTE_NORMAL,
        nullptr
    );
    if (fileHandle == INVALID_HANDLE_VALUE) {
        errorMessage = L"Не удалось создать файл обновления: " + FormatWin32Error(GetLastError());
        return false;
    }

    std::vector<BYTE> buffer(kDownloadChunkBytes);
    bool readOk = true;
    while (true) {
        if (IsCanceled(cancelFlag)) {
            errorMessage = L"Загрузка отменена";
            readOk = false;
            break;
        }

        DWORD bytesAvailable = 0;
        if (!WinHttpQueryDataAvailable(request.get(), &bytesAvailable)) {
            errorMessage = L"Ошибка получения данных обновления: " + FormatWin32Error(GetLastError());
            readOk = false;
            break;
        }

        if (bytesAvailable == 0) {
            break;
        }

        const DWORD toRead = (std::min)(bytesAvailable, static_cast<DWORD>(buffer.size()));
        DWORD bytesRead = 0;
        if (!WinHttpReadData(request.get(), buffer.data(), toRead, &bytesRead)) {
            errorMessage = L"Ошибка чтения данных обновления: " + FormatWin32Error(GetLastError());
            readOk = false;
            break;
        }

        if (bytesRead == 0) {
            break;
        }

        DWORD bytesWritten = 0;
        if (!WriteFile(fileHandle, buffer.data(), bytesRead, &bytesWritten, nullptr) || bytesWritten != bytesRead) {
            errorMessage = L"Ошибка записи файла обновления: " + FormatWin32Error(GetLastError());
            readOk = false;
            break;
        }

        downloadedBytes += bytesWritten;
        if (onProgress) {
            onProgress(UpdateDownloadProgress{
                UpdateDownloadProgress::Stage::Downloading,
                downloadedBytes,
                totalBytes,
                attempt,
                maxAttempts
            });
        }
    }

    CloseHandle(fileHandle);

    if (!readOk) {
        DeleteFileW(destinationPath.c_str());
        return false;
    }

    if (totalBytes > 0 && downloadedBytes != totalBytes) {
        DeleteFileW(destinationPath.c_str());
        errorMessage = L"Файл обновления загружен не полностью";
        return false;
    }

    return true;
}

bool UpdateService::DownloadReleaseTextAsset(const std::wstring& tag,
                                             const std::wstring& assetName,
                                             std::string& contentOut,
                                             std::wstring& errorMessage,
                                             const std::atomic_bool* cancelFlag) const {
    contentOut.clear();
    if (tag.empty() || assetName.empty()) {
        errorMessage = L"Неверные параметры загрузки файла контрольных сумм";
        return false;
    }

    if (IsCanceled(cancelFlag)) {
        errorMessage = L"Загрузка отменена";
        return false;
    }

    const std::wstring requestPath = std::wstring(kReleaseDownloadPrefix) + tag + L"/" + assetName;

    WinHttpHandle session(WinHttpOpen(
        kUserAgent,
        WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
        WINHTTP_NO_PROXY_NAME,
        WINHTTP_NO_PROXY_BYPASS,
        0
    ));
    if (!session) {
        errorMessage = L"Не удалось инициализировать WinHTTP: " + FormatWin32Error(GetLastError());
        return false;
    }
    WinHttpSetTimeouts(session.get(), 10000, 10000, 15000, 20000);

    WinHttpHandle connection(WinHttpConnect(session.get(), kGitHubHost, INTERNET_DEFAULT_HTTPS_PORT, 0));
    if (!connection) {
        errorMessage = L"Не удалось подключиться к GitHub: " + FormatWin32Error(GetLastError());
        return false;
    }

    WinHttpHandle request(WinHttpOpenRequest(
        connection.get(),
        L"GET",
        requestPath.c_str(),
        nullptr,
        WINHTTP_NO_REFERER,
        WINHTTP_DEFAULT_ACCEPT_TYPES,
        WINHTTP_FLAG_SECURE
    ));
    if (!request) {
        errorMessage = L"Не удалось создать HTTP-запрос: " + FormatWin32Error(GetLastError());
        return false;
    }

    if (!WinHttpSendRequest(request.get(), WINHTTP_NO_ADDITIONAL_HEADERS, 0, WINHTTP_NO_REQUEST_DATA, 0, 0, 0) ||
        !WinHttpReceiveResponse(request.get(), nullptr)) {
        errorMessage = L"Не удалось загрузить " + assetName + L": " + FormatWin32Error(GetLastError());
        return false;
    }

    DWORD statusCode = 0;
    DWORD statusSize = sizeof(statusCode);
    if (!WinHttpQueryHeaders(
            request.get(),
            WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
            WINHTTP_HEADER_NAME_BY_INDEX,
            &statusCode,
            &statusSize,
            WINHTTP_NO_HEADER_INDEX)) {
        errorMessage = L"Не удалось получить HTTP-статус для " + assetName;
        return false;
    }

    if (statusCode != 200) {
        std::wstringstream stream;
        stream << L"Файл " << assetName << L" недоступен в релизе (HTTP " << statusCode << L")";
        errorMessage = stream.str();
        return false;
    }

    std::vector<char> buffer(4096);
    while (true) {
        if (IsCanceled(cancelFlag)) {
            errorMessage = L"Загрузка отменена";
            return false;
        }

        DWORD bytesAvailable = 0;
        if (!WinHttpQueryDataAvailable(request.get(), &bytesAvailable)) {
            errorMessage = L"Ошибка чтения " + assetName + L": " + FormatWin32Error(GetLastError());
            return false;
        }
        if (bytesAvailable == 0) {
            break;
        }

        const DWORD toRead = (std::min)(bytesAvailable, static_cast<DWORD>(buffer.size()));
        DWORD bytesRead = 0;
        if (!WinHttpReadData(request.get(), buffer.data(), toRead, &bytesRead)) {
            errorMessage = L"Ошибка чтения " + assetName + L": " + FormatWin32Error(GetLastError());
            return false;
        }
        if (bytesRead == 0) {
            break;
        }
        if (contentOut.size() + bytesRead > kMaxChecksumAssetBytes) {
            errorMessage = L"Файл " + assetName + L" имеет неожиданно большой размер";
            return false;
        }
        contentOut.append(buffer.data(), bytesRead);
    }

    return true;
}

bool UpdateService::DownloadAndVerifyRelease(const std::wstring& tag,
                                             const std::wstring& destinationPath,
                                             std::wstring& errorMessage,
                                             const ProgressCallback& onProgress,
                                             const std::atomic_bool* cancelFlag,
                                             int maxAttempts) const {
    const int attempts = (std::max)(1, maxAttempts);
    if (onProgress) {
        onProgress(UpdateDownloadProgress{
            UpdateDownloadProgress::Stage::FetchingChecksum, 0, 0, 1, attempts
        });
    }

    std::string checksumContent;
    if (!DownloadReleaseTextAsset(tag, kReleaseChecksumName, checksumContent, errorMessage, cancelFlag)) {
        return false;
    }

    const std::wstring expectedHash = ParseExpectedSha256(checksumContent, kReleaseExeName);
    if (expectedHash.empty()) {
        errorMessage = L"Не удалось найти корректную SHA-256 контрольную сумму для FileRenamer.exe в SHA256SUMS.txt";
        return false;
    }

    std::wstring lastError;
    for (int attempt = 1; attempt <= attempts; ++attempt) {
        if (IsCanceled(cancelFlag)) {
            DeleteFileW(destinationPath.c_str());
            errorMessage = L"Загрузка отменена";
            return false;
        }

        if (attempt > 1 && onProgress) {
            onProgress(UpdateDownloadProgress{
                UpdateDownloadProgress::Stage::Retrying, 0, 0, attempt, attempts
            });
        }

        std::wstring downloadError;
        if (!DownloadReleaseExecutable(tag, destinationPath, downloadError, onProgress, cancelFlag, attempt, attempts)) {
            DeleteFileW(destinationPath.c_str());
            if (IsCanceled(cancelFlag)) {
                errorMessage = L"Загрузка отменена";
                return false;
            }
            lastError = downloadError;
            continue;
        }

        if (onProgress) {
            onProgress(UpdateDownloadProgress{
                UpdateDownloadProgress::Stage::Verifying, 0, 0, attempt, attempts
            });
        }

        if (!HasValidPeHeader(destinationPath)) {
            DeleteFileW(destinationPath.c_str());
            lastError = L"Загруженный файл повреждён (некорректный исполняемый файл)";
            continue;
        }

        std::wstring actualHash;
        std::wstring hashError;
        if (!ComputeFileSha256(destinationPath, actualHash, hashError)) {
            DeleteFileW(destinationPath.c_str());
            lastError = hashError;
            continue;
        }

        if (actualHash == expectedHash) {
            return true;
        }

        DeleteFileW(destinationPath.c_str());
        lastError = L"Контрольная сумма SHA-256 загруженного файла не совпала. Текущая версия сохранена без изменений.";
    }

    errorMessage = lastError.empty() ? L"Не удалось загрузить и проверить обновление" : lastError;
    return false;
}

bool UpdateService::ComputeFileSha256(const std::wstring& filePath,
                                      std::wstring& hexOut,
                                      std::wstring& errorMessage) {
    hexOut.clear();
    HANDLE file = CreateFileW(
        filePath.c_str(),
        GENERIC_READ,
        FILE_SHARE_READ,
        nullptr,
        OPEN_EXISTING,
        FILE_FLAG_SEQUENTIAL_SCAN,
        nullptr
    );
    if (file == INVALID_HANDLE_VALUE) {
        errorMessage = L"Не удалось открыть файл для проверки SHA-256: " + FormatWin32Error(GetLastError());
        return false;
    }

    BCRYPT_ALG_HANDLE alg = nullptr;
    BCRYPT_HASH_HANDLE hash = nullptr;
    auto cleanup = [&]() {
        if (hash) BCryptDestroyHash(hash);
        if (alg) BCryptCloseAlgorithmProvider(alg, 0);
        CloseHandle(file);
    };

    if (BCryptOpenAlgorithmProvider(&alg, BCRYPT_SHA256_ALGORITHM, nullptr, 0) < 0) {
        errorMessage = L"Не удалось инициализировать SHA-256 провайдер Windows";
        cleanup();
        return false;
    }

    DWORD objectSize = 0;
    DWORD hashLength = 0;
    DWORD dataLen = 0;
    if (BCryptGetProperty(alg, BCRYPT_OBJECT_LENGTH, reinterpret_cast<PUCHAR>(&objectSize), sizeof(objectSize), &dataLen, 0) < 0 ||
        BCryptGetProperty(alg, BCRYPT_HASH_LENGTH, reinterpret_cast<PUCHAR>(&hashLength), sizeof(hashLength), &dataLen, 0) < 0 ||
        hashLength != 32) {
        errorMessage = L"Не удалось получить параметры SHA-256";
        cleanup();
        return false;
    }

    std::vector<BYTE> hashObject(objectSize);
    std::vector<BYTE> digest(hashLength);
    if (BCryptCreateHash(alg, &hash, hashObject.data(), objectSize, nullptr, 0, 0) < 0) {
        errorMessage = L"Не удалось создать объект SHA-256";
        cleanup();
        return false;
    }

    std::vector<BYTE> buffer(64 * 1024);
    DWORD bytesRead = 0;
    for (;;) {
        if (!ReadFile(file, buffer.data(), static_cast<DWORD>(buffer.size()), &bytesRead, nullptr)) {
            errorMessage = L"Ошибка чтения файла при проверке SHA-256: " + FormatWin32Error(GetLastError());
            cleanup();
            return false;
        }
        if (bytesRead == 0) {
            break;
        }
        if (BCryptHashData(hash, buffer.data(), bytesRead, 0) < 0) {
            errorMessage = L"Ошибка вычисления SHA-256";
            cleanup();
            return false;
        }
    }

    if (BCryptFinishHash(hash, digest.data(), hashLength, 0) < 0) {
        errorMessage = L"Ошибка завершения вычисления SHA-256";
        cleanup();
        return false;
    }

    static constexpr wchar_t kHexDigits[] = L"0123456789abcdef";
    hexOut.reserve(64);
    for (BYTE byte : digest) {
        hexOut.push_back(kHexDigits[(byte >> 4) & 0x0F]);
        hexOut.push_back(kHexDigits[byte & 0x0F]);
    }

    cleanup();
    return true;
}

std::wstring UpdateService::ParseExpectedSha256(const std::string& checksumContent,
                                                const std::wstring& targetFileName) {
    std::string content = checksumContent;
    if (content.size() >= 3 &&
        static_cast<unsigned char>(content[0]) == 0xEF &&
        static_cast<unsigned char>(content[1]) == 0xBB &&
        static_cast<unsigned char>(content[2]) == 0xBF) {
        content.erase(0, 3);
    }

    const std::wstring targetLower = LowerAscii(targetFileName);
    std::vector<std::string> nonEmptyLines;
    std::istringstream stream(content);
    std::string rawLine;
    while (std::getline(stream, rawLine)) {
        std::string line = TrimAscii(rawLine);
        if (!line.empty()) {
            nonEmptyLines.push_back(std::move(line));
        }
    }

    for (const std::string& line : nonEmptyLines) {
        if (line.size() < 64) {
            continue;
        }

        bool validHex = true;
        std::wstring hash;
        hash.reserve(64);
        for (size_t i = 0; i < 64; ++i) {
            if (!IsHexChar(line[i])) {
                validHex = false;
                break;
            }
            hash.push_back(static_cast<wchar_t>(LowerHexChar(line[i])));
        }
        if (!validHex) {
            continue;
        }

        if (line.size() == 64) {
            if (nonEmptyLines.size() == 1) {
                return hash;
            }
            continue;
        }

        if (line[64] != ' ' && line[64] != '\t') {
            continue;
        }

        std::string namePart = TrimAscii(line.substr(64));
        if (!namePart.empty() && namePart.front() == '*') {
            namePart.erase(0, 1);
        }

        const size_t slashPos = namePart.find_last_of("/\\");
        if (slashPos != std::string::npos) {
            namePart = namePart.substr(slashPos + 1);
        }

        std::wstring wideName;
        wideName.reserve(namePart.size());
        for (unsigned char ch : namePart) {
            wideName.push_back(static_cast<wchar_t>(ch));
        }

        if (LowerAscii(wideName) == targetLower) {
            return hash;
        }
    }

    return L"";
}

bool UpdateService::LaunchUpdaterProcess(DWORD currentProcessId,
                                         const std::wstring& downloadedExePath,
                                         const std::wstring& targetExePath,
                                         std::wstring& errorMessage) const {
    if (downloadedExePath.empty() || targetExePath.empty()) {
        errorMessage = L"Неверные параметры запуска установщика обновления";
        return false;
    }

    std::wstringstream script;
    script << L"$pidToWait=" << currentProcessId << L";";
    script << L"$download='" << EscapePowerShellSingleQuoted(downloadedExePath) << L"';";
    script << L"$target='" << EscapePowerShellSingleQuoted(targetExePath) << L"';";
    script << L"$ErrorActionPreference='Stop';";
    script << L"try {";
    script << L"while (Get-Process -Id $pidToWait -ErrorAction SilentlyContinue) { Start-Sleep -Milliseconds 500 };";
    script << L"Copy-Item -LiteralPath $download -Destination $target -Force;";
    script << L"if (!(Test-Path -LiteralPath $target)) { throw 'Не удалось записать обновлённый файл.' };";
    script << L"Start-Process -FilePath $target -ErrorAction Stop | Out-Null;";
    script << L"Remove-Item -LiteralPath $download -Force -ErrorAction SilentlyContinue;";
    script << L"} catch {";
    script << L"Add-Type -AssemblyName System.Windows.Forms;";
    script << L"[System.Windows.Forms.MessageBox]::Show('Не удалось установить обновление.' + [Environment]::NewLine + [Environment]::NewLine + $_.Exception.Message, 'Ошибка обновления') | Out-Null;";
    script << L"exit 1;";
    script << L"}";

    const std::wstring powerShellPath = GetWindowsPowerShellPath();
    if (powerShellPath.empty()) {
        errorMessage = L"Не удалось найти системный PowerShell.";
        return false;
    }

    std::wstring commandLine =
        L"\"" + powerShellPath + L"\" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command \"" +
        script.str() + L"\"";

    STARTUPINFOW startupInfo = {};
    startupInfo.cb = sizeof(startupInfo);
    PROCESS_INFORMATION processInfo = {};
    std::vector<wchar_t> mutableCommand(commandLine.begin(), commandLine.end());
    mutableCommand.push_back(L'\0');

    if (!CreateProcessW(
            powerShellPath.c_str(),
            mutableCommand.data(),
            nullptr,
            nullptr,
            FALSE,
            CREATE_NO_WINDOW,
            nullptr,
            nullptr,
            &startupInfo,
            &processInfo)) {
        errorMessage = L"Не удалось запустить процесс установки обновления: " + FormatWin32Error(GetLastError());
        return false;
    }

    CloseHandle(processInfo.hThread);
    CloseHandle(processInfo.hProcess);
    return true;
}

bool UpdateService::ResolveLatestReleaseTag(std::wstring& latestTag, std::wstring& errorMessage) const {
    latestTag.clear();

    WinHttpHandle session(WinHttpOpen(
        kUserAgent,
        WINHTTP_ACCESS_TYPE_DEFAULT_PROXY,
        WINHTTP_NO_PROXY_NAME,
        WINHTTP_NO_PROXY_BYPASS,
        0
    ));
    if (!session) {
        errorMessage = L"Не удалось инициализировать WinHTTP: " + FormatWin32Error(GetLastError());
        return false;
    }
    WinHttpSetTimeouts(session.get(), 10000, 10000, 15000, 20000);

    WinHttpHandle connection(WinHttpConnect(session.get(), kGitHubHost, INTERNET_DEFAULT_HTTPS_PORT, 0));
    if (!connection) {
        errorMessage = L"Не удалось подключиться к GitHub: " + FormatWin32Error(GetLastError());
        return false;
    }

    WinHttpHandle request(WinHttpOpenRequest(
        connection.get(),
        L"GET",
        kLatestReleasePath,
        nullptr,
        WINHTTP_NO_REFERER,
        WINHTTP_DEFAULT_ACCEPT_TYPES,
        WINHTTP_FLAG_SECURE
    ));
    if (!request) {
        errorMessage = L"Не удалось создать HTTP-запрос: " + FormatWin32Error(GetLastError());
        return false;
    }

    if (!WinHttpSendRequest(
            request.get(),
            WINHTTP_NO_ADDITIONAL_HEADERS,
            0,
            WINHTTP_NO_REQUEST_DATA,
            0,
            0,
            0)) {
        errorMessage = L"Не удалось отправить запрос проверки обновлений: " + FormatWin32Error(GetLastError());
        return false;
    }

    if (!WinHttpReceiveResponse(request.get(), nullptr)) {
        errorMessage = L"Не удалось получить ответ сервера: " + FormatWin32Error(GetLastError());
        return false;
    }

    DWORD statusCode = 0;
    DWORD statusSize = sizeof(statusCode);
    if (!WinHttpQueryHeaders(
            request.get(),
            WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
            WINHTTP_HEADER_NAME_BY_INDEX,
            &statusCode,
            &statusSize,
            WINHTTP_NO_HEADER_INDEX)) {
        errorMessage = L"Не удалось получить HTTP-статус: " + FormatWin32Error(GetLastError());
        return false;
    }

    std::wstring sourceUrl;
    if (!QueryRequestOptionString(request.get(), WINHTTP_OPTION_URL, sourceUrl)) {
        QueryLocationHeader(request.get(), sourceUrl);
    }

    if (sourceUrl.empty()) {
        std::wstringstream stream;
        stream << L"Не удалось определить URL последнего релиза (HTTP " << statusCode << L")";
        errorMessage = stream.str();
        return false;
    }

    latestTag = ExtractTagFromUrl(sourceUrl);
    if (latestTag.empty()) {
        std::wstringstream stream;
        stream << L"Не удалось извлечь тег релиза из URL: " << sourceUrl;
        errorMessage = stream.str();
        return false;
    }

    return true;
}

std::wstring UpdateService::NormalizeVersionFromTag(const std::wstring& rawTag) {
    if (!rawTag.empty() && (rawTag.front() == L'v' || rawTag.front() == L'V')) {
        return rawTag.substr(1);
    }
    return rawTag;
}

int UpdateService::CompareVersions(const std::wstring& left, const std::wstring& right) {
    const std::vector<int> leftParts = ParseVersionParts(left);
    const std::vector<int> rightParts = ParseVersionParts(right);
    const size_t maxParts = (std::max)(leftParts.size(), rightParts.size());

    for (size_t index = 0; index < maxParts; ++index) {
        const int leftValue = (index < leftParts.size()) ? leftParts[index] : 0;
        const int rightValue = (index < rightParts.size()) ? rightParts[index] : 0;
        if (leftValue < rightValue) {
            return -1;
        }
        if (leftValue > rightValue) {
            return 1;
        }
    }

    return 0;
}
