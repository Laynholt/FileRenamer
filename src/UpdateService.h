#pragma once

#include <windows.h>

#include <atomic>
#include <cstdint>
#include <functional>
#include <string>

struct UpdateCheckResult {
    bool success;
    bool updateAvailable;
    std::wstring latestTag;
    std::wstring latestVersion;
    std::wstring errorMessage;
};

struct UpdateDownloadProgress {
    enum class Stage {
        FetchingChecksum,
        Downloading,
        Verifying,
        Retrying,
        Launching
    };

    Stage stage = Stage::Downloading;
    std::uint64_t bytesDownloaded = 0;
    std::uint64_t totalBytes = 0;
    int attempt = 1;
    int maxAttempts = 2;
};

class UpdateService {
public:
    using ProgressCallback = std::function<void(const UpdateDownloadProgress&)>;

    UpdateCheckResult CheckForUpdates(const std::wstring& currentVersion) const;
    bool DownloadReleaseExecutable(const std::wstring& tag,
                                   const std::wstring& destinationPath,
                                   std::wstring& errorMessage,
                                   const ProgressCallback& onProgress = {},
                                   const std::atomic_bool* cancelFlag = nullptr,
                                   int attempt = 1,
                                   int maxAttempts = 1) const;
    bool DownloadReleaseTextAsset(const std::wstring& tag,
                                  const std::wstring& assetName,
                                  std::string& contentOut,
                                  std::wstring& errorMessage,
                                  const std::atomic_bool* cancelFlag = nullptr) const;
    bool DownloadAndVerifyRelease(const std::wstring& tag,
                                  const std::wstring& destinationPath,
                                  std::wstring& errorMessage,
                                  const ProgressCallback& onProgress = {},
                                  const std::atomic_bool* cancelFlag = nullptr,
                                  int maxAttempts = 2) const;
    bool LaunchUpdaterProcess(DWORD currentProcessId,
                              const std::wstring& downloadedExePath,
                              const std::wstring& targetExePath,
                              std::wstring& errorMessage) const;

    static bool ComputeFileSha256(const std::wstring& filePath,
                                  std::wstring& hexOut,
                                  std::wstring& errorMessage);
    static std::wstring ParseExpectedSha256(const std::string& checksumContent,
                                            const std::wstring& targetFileName = L"FileRenamer.exe");

private:
    bool ResolveLatestReleaseTag(std::wstring& latestTag, std::wstring& errorMessage) const;

    static std::wstring NormalizeVersionFromTag(const std::wstring& rawTag);
    static int CompareVersions(const std::wstring& left, const std::wstring& right);
};
