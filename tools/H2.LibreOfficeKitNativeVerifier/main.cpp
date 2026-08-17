#define LOK_USE_UNSTABLE_API
#include <LibreOfficeKit/LibreOfficeKit.h>

#include <windows.h>

#include <iostream>
#include <string>
#include <vector>

using Hook2 = LibreOfficeKit* (*)(const char*, const char*);

static std::string utf8(const std::wstring& value)
{
    int size = WideCharToMultiByte(CP_UTF8, 0, value.c_str(), -1, nullptr, 0, nullptr, nullptr);
    std::string result(static_cast<size_t>(size), '\0');
    WideCharToMultiByte(CP_UTF8, 0, value.c_str(), -1, &result[0], size, nullptr, nullptr);
    result.pop_back();
    return result;
}

static std::string fileUrl(const std::wstring& path)
{
    wchar_t fullPath[MAX_PATH]{};
    GetFullPathNameW(path.c_str(), MAX_PATH, fullPath, nullptr);
    std::wstring absolute(fullPath);
    for (wchar_t& character : absolute)
        if (character == L'\\')
            character = L'/';
    std::string url = "file:///" + utf8(absolute);
    for (size_t index = 0; (index = url.find(' ', index)) != std::string::npos; index += 3)
        url.replace(index, 1, "%20");
    return url;
}

int wmain(int argc, wchar_t** argv)
{
    if (argc != 4)
    {
        std::wcerr << L"Usage: verifier <LibreOffice root> <input workbook> <output xlsx>\n";
        return 2;
    }

    std::wstring program = std::wstring(argv[1]) + L"\\program";
    std::wstring library = program + L"\\mergedlo.dll";
    SetDllDirectoryW(program.c_str());
    _putenv_s("LOK_ALLOWLIST_LANGUAGES", "vi-VN en-US en");

    HMODULE module = LoadLibraryW(library.c_str());
    if (!module)
    {
        std::wcerr << L"LoadLibrary failed: " << GetLastError() << L"\n";
        return 3;
    }

    auto hook = reinterpret_cast<Hook2>(GetProcAddress(module, "libreofficekit_hook_2"));
    wchar_t temporaryPath[MAX_PATH]{};
    GetTempPathW(MAX_PATH, temporaryPath);
    std::wstring profile = std::wstring(temporaryPath) + L"h2-lok-native-profile";
    CreateDirectoryW(profile.c_str(), nullptr);
    std::string programUtf8 = utf8(program);
    std::string profileUrl = fileUrl(profile);
    LibreOfficeKit* office = hook(programUtf8.c_str(), profileUrl.c_str());
    if (!office)
    {
        std::cerr << "Office initialization failed.\n";
        return 4;
    }

    std::string inputUrl = fileUrl(argv[2]);
    LibreOfficeKitDocument* document = office->pClass->documentLoadWithOptions(
        office, inputUrl.c_str(), "Language=vi-VN,Batch=true");
    if (!document)
    {
        std::cerr << "Load failed: " << office->pClass->getError(office) << "\n";
        office->pClass->destroy(office);
        return 5;
    }

    document->pClass->initializeForRendering(
        document, "{\".uno:SpellOnline\":{\"type\":\"boolean\",\"value\":\"false\"}}");
    std::vector<unsigned char> tile(1200 * 800 * 4);
    document->pClass->paintTile(document, tile.data(), 1200, 800, 0, 0, 18000, 12000);

    std::string outputUrl = fileUrl(argv[3]);
    int result = document->pClass->saveAs(document, outputUrl.c_str(), "xlsx", nullptr);
    std::cerr << "saveAs returned " << result << "\n";
    if (!result)
        std::cerr << "Save failed: " << office->pClass->getError(office) << "\n";

    document->pClass->destroy(document);
    office->pClass->destroy(office);
    return result ? 0 : 6;
}
