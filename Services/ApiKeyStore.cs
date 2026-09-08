using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace ExcelConverterTool.Services
{
    /// <summary>
    /// Stores the user's CloudConvert API key locally, encrypted with Windows
    /// DPAPI (CurrentUser scope) so it never lives in source control, plain
    /// config files, or gets shared if the project folder is zipped up and
    /// sent to someone else. Only the same Windows user account on the same
    /// machine can decrypt it back.
    /// </summary>
    public static class ApiKeyStore
    {
        private static readonly string FilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ExcelConverterTool",
            "cloudconvert.key");

        private static readonly string LibreOfficePathFile = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ExcelConverterTool",
            "libreoffice_path.txt");

        public static void SaveLibreOfficePath(string path)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(LibreOfficePathFile)!);
            File.WriteAllText(LibreOfficePathFile, path);
        }

        public static string? LoadLibreOfficePath()
            => File.Exists(LibreOfficePathFile) ? File.ReadAllText(LibreOfficePathFile).Trim() : null;

        public static void Save(string apiKey)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            byte[] plain = Encoding.UTF8.GetBytes(apiKey);
            byte[] encrypted = ProtectedData.Protect(plain, null, DataProtectionScope.CurrentUser);
            File.WriteAllBytes(FilePath, encrypted);
        }

        public static string? Load()
        {
            if (!File.Exists(FilePath)) return null;
            try
            {
                byte[] encrypted = File.ReadAllBytes(FilePath);
                byte[] plain = ProtectedData.Unprotect(encrypted, null, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(plain);
            }
            catch
            {
                // Corrupt file, or encrypted by a different user/machine - treat as absent.
                return null;
            }
        }

        public static void Clear()
        {
            if (File.Exists(FilePath)) File.Delete(FilePath);
        }

        public static bool HasKey() => File.Exists(FilePath);
    }
}
