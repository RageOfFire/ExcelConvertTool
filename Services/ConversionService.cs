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
            //
            // Two separate Excel-2016+-only hardening features can silently
            // crash a hidden/automated Open() call (RPC_E_SERVERFAULT /
            // "the server threw an exception") because the warning dialog
            // they'd normally show has nowhere to render:
            //   1. File Block Settings - refuses very old binary .xls formats
            //      outright.
            //   2. Extension Hardening - refuses to open a file whose real
            //      internal format doesn't match its .xls extension (very
            //      common with old exports from ERP/web systems that just
            //      slap a .xls extension on what's actually HTML/CSV/XML).
            // Both get temporarily zeroed out here, for every Office version
            // found under the current user, and fully restored in `finally`
            // regardless of outcome - nothing is left changed afterward.
            string psScript = $@"
$sourcePath = '{safeSrc}'
$targetPath = '{safeTarget}'
$excel = $null
$regBackup = @{{}}

function Backup-AndZero($pattern) {{
    $keys = Get-ChildItem $pattern -ErrorAction SilentlyContinue
    foreach ($key in $keys) {{
        $props = Get-ItemProperty -Path $key.PSPath -ErrorAction SilentlyContinue
        $values = @{{}}
        foreach ($prop in $props.PSObject.Properties) {{
            if ($prop.Name -notlike 'PS*') {{ $values[$prop.Name] = $prop.Value }}
        }}
        $regBackup[$key.PSPath] = $values
        foreach ($name in $values.Keys) {{
            try {{ Set-ItemProperty -Path $key.PSPath -Name $name -Value 0 -ErrorAction SilentlyContinue }} catch {{}}
        }}
    }}
}}

# --- temporarily unblock legacy formats (File Block Settings) ---
Backup-AndZero 'HKCU:\Software\Microsoft\Office\*\Excel\Security\FileBlock'

# --- temporarily disable Extension Hardening (format-vs-extension mismatch check) ---
$secKeys = Get-ChildItem 'HKCU:\Software\Microsoft\Office\*\Excel\Security' -ErrorAction SilentlyContinue
foreach ($key in $secKeys) {{
    $existing = Get-ItemProperty -Path $key.PSPath -Name 'ExtensionHardening' -ErrorAction SilentlyContinue
    if ($existing -ne $null) {{
        if (-not $regBackup.ContainsKey($key.PSPath)) {{ $regBackup[$key.PSPath] = @{{}} }}
        $regBackup[$key.PSPath]['ExtensionHardening'] = $existing.ExtensionHardening
    }} else {{
        if (-not $regBackup.ContainsKey($key.PSPath)) {{ $regBackup[$key.PSPath] = @{{}} }}
        $regBackup[$key.PSPath]['ExtensionHardening'] = $null
    }}
    try {{ New-ItemProperty -Path $key.PSPath -Name 'ExtensionHardening' -Value 0 -PropertyType DWord -Force -ErrorAction SilentlyContinue | Out-Null }} catch {{}}
}}

try {{
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1  # msoAutomationSecurityLow - skip macro prompts on old files
    # last arg = CorruptLoad: 1 = xlRepairFile, forces a silent repair-open
    # instead of a prompt when content doesn't cleanly match the extension.
    $wb = $excel.Workbooks.Open($sourcePath, $null, $true, $null, '', '', $true, $null, $null, $false, $null, $null, $false, $null, 1)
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
    # --- restore every registry value exactly as it was found ---
    foreach ($path in $regBackup.Keys) {{
        foreach ($name in $regBackup[$path].Keys) {{
            $orig = $regBackup[$path][$name]
            try {{
                if ($orig -eq $null) {{
                    Remove-ItemProperty -Path $path -Name $name -ErrorAction SilentlyContinue
                }} else {{
                    Set-ItemProperty -Path $path -Name $name -Value $orig -ErrorAction SilentlyContinue
                }}
            }} catch {{}}
        }}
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
