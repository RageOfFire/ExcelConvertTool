using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading.Tasks;

namespace ExcelConverterTool.Services
{
    public static class ConversionService
    {
        /// <summary>
        /// Converts a single .xls (or .xlsb/.xlsm/.csv - anything Excel can open)
        /// file to .xlsx using a hidden Excel COM instance, so formatting/
        /// formulas convert exactly the way "Save As" in Excel would.
        /// Requires desktop Microsoft Excel to be installed on the machine
        /// running the app.
        /// </summary>
        public static async Task<(bool Success, string Output)> ConvertAsync(string sourcePath, string? outputPath = null)
        {
            sourcePath = Path.GetFullPath(sourcePath);
            if (!File.Exists(sourcePath))
                return (false, $"File does not exist: {sourcePath}");

            if (string.IsNullOrWhiteSpace(outputPath))
                outputPath = Path.ChangeExtension(sourcePath, ".xlsx");

            string safeSrc = sourcePath.Replace("'", "''");
            string safeTarget = outputPath.Replace("'", "''");

            // 51 == xlOpenXMLWorkbook (.xlsx) file format constant.
            string psScript = $@"
$sourcePath = '{safeSrc}'
$targetPath = '{safeTarget}'
$excel = $null
try {{
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open($sourcePath)
    $wb.SaveAs($targetPath, 51)
    $wb.Close($false)
    Write-Output 'CONVERTED_OK'
}} catch {{
    Write-Error $_.Exception.Message
}} finally {{
    if ($excel -ne $null) {{
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }}
}}
";
            var (success, output) = await RunPowerShellAsync(psScript, 60);
            if (success && output.Contains("CONVERTED_OK"))
                return (true, $"Converted:\n  From: {sourcePath}\n  To:   {outputPath}");

            return (false, $"Excel COM error: {output}");
        }

        public static async Task<(bool Success, string Output)> RunPowerShellAsync(string script, int timeoutSeconds)
        {
            try
            {
                string tempScript = Path.Combine(Path.GetTempPath(), $"xlsconv_{Guid.NewGuid():N}.ps1");
                await File.WriteAllTextAsync(tempScript, script, Encoding.UTF8);

                var psi = new ProcessStartInfo
                {
                    FileName = "powershell.exe",
                    Arguments = $"-NoProfile -ExecutionPolicy Bypass -File \"{tempScript}\"",
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                using var process = new Process { StartInfo = psi };
                var stdOut = new StringBuilder();
                var stdErr = new StringBuilder();

                process.OutputDataReceived += (s, e) => { if (e.Data != null) stdOut.AppendLine(e.Data); };
                process.ErrorDataReceived += (s, e) => { if (e.Data != null) stdErr.AppendLine(e.Data); };

                process.Start();
                process.BeginOutputReadLine();
                process.BeginErrorReadLine();

                var waitTask = process.WaitForExitAsync();
                var timeoutTask = Task.Delay(TimeSpan.FromSeconds(timeoutSeconds));
                var completed = await Task.WhenAny(waitTask, timeoutTask);

                try { File.Delete(tempScript); } catch { /* ignore */ }

                if (completed == timeoutTask)
                {
                    try { process.Kill(true); } catch { /* ignore */ }
                    return (false, "Timed out waiting for Excel to respond.");
                }

                string combined = (stdOut.ToString() + stdErr.ToString()).Trim();
                return (process.ExitCode == 0 && stdErr.Length == 0, combined);
            }
            catch (Exception ex)
            {
                return (false, ex.Message);
            }
        }
    }
}
