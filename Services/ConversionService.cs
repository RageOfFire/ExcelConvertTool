using System;
using System.Diagnostics;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace ExcelConverterTool.Services
{
    /// <summary>
    /// Which engine to use for .xls -> .xlsx conversion.
    /// Npoi   - pure .NET, no Excel/LibreOffice install required. Default.
    /// LibreOffice - shells out to a local LibreOffice install (soffice.exe).
    ///               Slower to start but handles some malformed/legacy files
    ///               NPOI chokes on, since it uses its own lenient parser.
    /// </summary>
    public enum ConversionEngine
    {
        Npoi,
        LibreOffice,
        CloudConvert
    }

    public static class ConversionService
    {
        /// <summary>Which engine ConvertAsync uses when no engine is specified.</summary>
        public static ConversionEngine DefaultEngine { get; set; } = ConversionEngine.Npoi;

        public static Task<(bool Success, string Output)> ConvertAsync(string sourcePath, string? outputPath = null)
            => ConvertAsync(sourcePath, outputPath, DefaultEngine);

        public static Task<(bool Success, string Output)> ConvertAsync(string sourcePath, string? outputPath, ConversionEngine engine)
        {
            sourcePath = Path.GetFullPath(sourcePath);
            if (!File.Exists(sourcePath))
                return Task.FromResult((false, $"File does not exist: {sourcePath}"));

            if (string.IsNullOrWhiteSpace(outputPath))
                outputPath = Path.ChangeExtension(sourcePath, ".xlsx");

            return engine switch
            {
                ConversionEngine.LibreOffice => ConvertWithLibreOfficeAsync(sourcePath, outputPath),
                ConversionEngine.CloudConvert => ConvertWithCloudConvertAsync(sourcePath, outputPath),
                _ => Task.FromResult(ConvertWithNpoi(sourcePath, outputPath))
            };
        }

        // ------------------------------------------------------------------
        // Engine 1: NPOI - reads the legacy binary .xls (HSSF) workbook and
        // rebuilds it cell-by-cell/style-by-style as a fresh .xlsx (XSSF)
        // workbook. No Excel or any other external app involved at all, so
        // none of the COM/Protected-View/File-Block/profile issues apply.
        // ------------------------------------------------------------------
        private static (bool Success, string Output) ConvertWithNpoi(string sourcePath, string outputPath)
        {
            try
            {
                IWorkbook srcWb;
                using (var fsIn = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    // WorkbookFactory auto-detects .xls (HSSF/OLE2) vs .xlsx (XSSF/OOXML)
                    // by file signature, not by extension, so it also tolerates the
                    // "extension doesn't match real format" files Excel refuses.
                    srcWb = WorkbookFactory.Create(fsIn);
                }

                // If it's already an .xlsx-format file (just wearing an .xls
                // extension), WorkbookFactory hands back an XSSFWorkbook already -
                // just save it out under the new name/extension.
                if (srcWb is XSSFWorkbook alreadyXssf)
                {
                    using var outStreamDirect = new FileStream(outputPath, FileMode.Create, FileAccess.Write);
                    alreadyXssf.Write(outStreamDirect, leaveOpen: false);
                    return (true, $"Converted:\n  From: {sourcePath}\n  To:   {outputPath}");
                }

                var destWb = new XSSFWorkbook();
                var styleCache = new System.Collections.Generic.Dictionary<ICellStyle, ICellStyle>();

                for (int s = 0; s < srcWb.NumberOfSheets; s++)
                {
                    ISheet srcSheet = srcWb.GetSheetAt(s);
                    ISheet destSheet = destWb.CreateSheet(srcSheet.SheetName);

                    // Column widths + hidden columns
                    int maxCol = 0;
                    for (int r = srcSheet.FirstRowNum; r <= srcSheet.LastRowNum; r++)
                    {
                        var row = srcSheet.GetRow(r);
                        if (row != null) maxCol = Math.Max(maxCol, row.LastCellNum);
                    }
                    for (int c = 0; c < maxCol; c++)
                    {
                        try { destSheet.SetColumnWidth(c, srcSheet.GetColumnWidth(c)); } catch { /* ignore */ }
                        try { destSheet.SetColumnHidden(c, srcSheet.IsColumnHidden(c)); } catch { /* ignore */ }
                    }

                    // Merged regions
                    for (int m = 0; m < srcSheet.NumMergedRegions; m++)
                    {
                        try { destSheet.AddMergedRegion(srcSheet.GetMergedRegion(m)); } catch { /* ignore */ }
                    }

                    for (int r = srcSheet.FirstRowNum; r <= srcSheet.LastRowNum; r++)
                    {
                        IRow? srcRow = srcSheet.GetRow(r);
                        if (srcRow == null) continue;

                        IRow destRow = destSheet.CreateRow(r);
                        try { destRow.HeightInPoints = srcRow.HeightInPoints; } catch { /* ignore */ }
                        try { destRow.ZeroHeight = srcRow.ZeroHeight; } catch { /* ignore - hidden row flag */ }

                        for (int c = srcRow.FirstCellNum; c < srcRow.LastCellNum; c++)
                        {
                            if (c < 0) continue;
                            ICell? srcCell = srcRow.GetCell(c);
                            if (srcCell == null) continue;

                            ICell destCell = destRow.CreateCell(c);
                            CopyCellValue(srcCell, destCell);
                            CopyCellStyle(srcCell, destCell, destWb, styleCache);
                            CopyHyperlink(srcCell, destCell, destWb);
                        }
                    }

                    CopyPictures(srcSheet, destSheet, destWb);
                    CopyComments(srcSheet, destSheet, destWb);
                    CopyPrintSettings(srcWb, destWb, srcSheet, destSheet, s);
                }

                using var outStream = new FileStream(outputPath, FileMode.Create, FileAccess.Write);
                destWb.Write(outStream, leaveOpen: false);

                return (true, $"Converted:\n  From: {sourcePath}\n  To:   {outputPath}");
            }
            catch (Exception ex)
            {
                return (false, $"NPOI conversion error: {ex.Message}");
            }
        }

        private static void CopyCellValue(ICell src, ICell dest)
        {
            switch (src.CellType)
            {
                case CellType.String:
                    dest.SetCellValue(src.StringCellValue);
                    break;
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(src) && src.DateCellValue.HasValue)
                        dest.SetCellValue(src.DateCellValue.Value);
                    else
                        dest.SetCellValue(src.NumericCellValue);
                    break;
                case CellType.Boolean:
                    dest.SetCellValue(src.BooleanCellValue);
                    break;
                case CellType.Formula:
                    // Copy the formula text; the destination workbook will
                    // recalculate on open. Falls back to cached value if the
                    // formula can't be parsed for any reason.
                    try { dest.SetCellFormula(src.CellFormula); }
                    catch
                    {
                        try { dest.SetCellValue(src.NumericCellValue); }
                        catch { dest.SetCellValue(src.ToString()); }
                    }
                    break;
                case CellType.Error:
                    dest.SetCellErrorValue(src.ErrorCellValue);
                    break;
                case CellType.Blank:
                default:
                    break;
            }
        }

        private static void CopyCellStyle(ICell src, ICell dest, XSSFWorkbook destWb,
            System.Collections.Generic.Dictionary<ICellStyle, ICellStyle> cache)
        {
            if (src.CellStyle == null) return;

            if (!cache.TryGetValue(src.CellStyle, out var mapped))
            {
                mapped = destWb.CreateCellStyle();

                // CloneStyleFrom only works within the same workbook format
                // (HSSF->HSSF or XSSF->XSSF). Converting legacy .xls (HSSF)
                // into .xlsx (XSSF) is a cross-format copy, so each property
                // has to be copied by hand instead - the two style object
                // models aren't binary-compatible.
                var s = src.CellStyle;
                mapped.Alignment = s.Alignment;
                mapped.VerticalAlignment = s.VerticalAlignment;
                mapped.WrapText = s.WrapText;
                mapped.Indention = s.Indention;
                mapped.Rotation = s.Rotation;
                mapped.BorderTop = s.BorderTop;
                mapped.BorderBottom = s.BorderBottom;
                mapped.BorderLeft = s.BorderLeft;
                mapped.BorderRight = s.BorderRight;
                mapped.FillPattern = s.FillPattern;

                // Number/date format string (e.g. "yyyy-mm-dd", "#,##0.00")
                // survives fine across formats since it's plain text.
                try
                {
                    var srcWb = src.Sheet.Workbook;
                    string fmt = srcWb.CreateDataFormat().GetFormat(s.DataFormat);
                    mapped.DataFormat = destWb.CreateDataFormat().GetFormat(fmt);
                }
                catch { /* fall back to General if lookup fails */ }

                // Colors: HSSF uses a fixed indexed palette, XSSF uses RGB.
                // Pull the RGB triplet out of the HSSF palette color (when
                // present) and apply it as an XSSF RGB color.
                TryCopyColor(() => s.FillForegroundColorColor, rgb => ((XSSFCellStyle)mapped).SetFillForegroundColor(new XSSFColor(rgb)));
                TryCopyColor(() => s.FillBackgroundColorColor, rgb => ((XSSFCellStyle)mapped).SetFillBackgroundColor(new XSSFColor(rgb)));

                // Border colors: HSSF stores these as palette indices
                // (TopBorderColor etc., short), not IColor objects like the
                // fill colors above - resolve each index through the
                // workbook's palette, same approach as the font color below.
                if (src.Sheet.Workbook is HSSFWorkbook borderPaletteWb)
                {
                    var palette = borderPaletteWb.GetCustomPalette();
                    void ApplyBorderColor(short index, Action<XSSFColor> setter)
                    {
                        try
                        {
                            var color = palette.GetColor(index);
                            byte[]? rgb = color?.RGB;
                            if (rgb != null && rgb.Length == 3)
                                setter(new XSSFColor(rgb));
                        }
                        catch { /* leave default border color if unresolved */ }
                    }
                    var xssfMapped = (XSSFCellStyle)mapped;
                    if (s.BorderTop != NPOI.SS.UserModel.BorderStyle.None) ApplyBorderColor(s.TopBorderColor, c => xssfMapped.SetTopBorderColor(c));
                    if (s.BorderBottom != NPOI.SS.UserModel.BorderStyle.None) ApplyBorderColor(s.BottomBorderColor, c => xssfMapped.SetBottomBorderColor(c));
                    if (s.BorderLeft != NPOI.SS.UserModel.BorderStyle.None) ApplyBorderColor(s.LeftBorderColor, c => xssfMapped.SetLeftBorderColor(c));
                    if (s.BorderRight != NPOI.SS.UserModel.BorderStyle.None) ApplyBorderColor(s.RightBorderColor, c => xssfMapped.SetRightBorderColor(c));
                }

                // Font: NPOI fonts also aren't cross-format compatible, so
                // find-or-create a matching XSSF font from the HSSF font's
                // visible attributes.
                try
                {
                    IFont srcFont = src.Sheet.Workbook.GetFontAt(s.FontIndex);
                    IFont destFont = destWb.CreateFont();
                    destFont.FontName = srcFont.FontName;
                    destFont.FontHeightInPoints = srcFont.FontHeightInPoints;
                    destFont.IsBold = srcFont.IsBold;
                    destFont.IsItalic = srcFont.IsItalic;
                    destFont.Underline = srcFont.Underline;
                    destFont.IsStrikeout = srcFont.IsStrikeout;

                    // HSSFFont.Color is a palette index (not automatic/-1
                    // when explicitly set) - resolve it to an RGB triplet
                    // via the workbook's palette and apply as an XSSF color.
                    try
                    {
                        if (src.Sheet.Workbook is HSSFWorkbook hssfWb && srcFont is NPOI.HSSF.UserModel.HSSFFont hssfFont)
                        {
                            var paletteColor = hssfWb.GetCustomPalette().GetColor(hssfFont.Color);
                            if (paletteColor != null)
                            {
                                byte[] triplet = paletteColor.RGB;
                                if (triplet != null && triplet.Length == 3 && destFont is XSSFFont destXssfFont)
                                    destXssfFont.SetColor(new XSSFColor(triplet));
                            }
                        }
                    }
                    catch { /* leave default color if palette lookup fails */ }

                    mapped.SetFont(destFont);
                }
                catch { /* keep default font if anything about the source font is unreadable */ }

                cache[src.CellStyle] = mapped;
            }
            dest.CellStyle = mapped;
        }

        private static void CopyHyperlink(ICell src, ICell dest, XSSFWorkbook destWb)
        {
            IHyperlink? srcLink = src.Hyperlink;
            if (srcLink == null) return;

            try
            {
                IHyperlink destLink = destWb.GetCreationHelper().CreateHyperlink(srcLink.Type);
                destLink.Address = srcLink.Address;
                dest.Hyperlink = destLink;
            }
            catch { /* skip this hyperlink rather than fail the cell */ }
        }

        private static void CopyComments(ISheet srcSheet, ISheet destSheet, XSSFWorkbook destWb)
        {
            try
            {
                for (int r = srcSheet.FirstRowNum; r <= srcSheet.LastRowNum; r++)
                {
                    IRow? srcRow = srcSheet.GetRow(r);
                    if (srcRow == null) continue;

                    for (int c = srcRow.FirstCellNum; c < srcRow.LastCellNum; c++)
                    {
                        if (c < 0) continue;
                        ICell? srcCell = srcRow.GetCell(c);
                        IComment? srcComment = srcCell?.CellComment;
                        if (srcComment == null) continue;

                        try
                        {
                            IDrawing destDrawing = destSheet.DrawingPatriarch ?? destSheet.CreateDrawingPatriarch();
                            IClientAnchor anchor = destWb.GetCreationHelper().CreateClientAnchor();
                            anchor.Col1 = c;
                            anchor.Row1 = r;
                            anchor.Col2 = c + 2;   // give the comment box a
                            anchor.Row2 = r + 3;   // sensible default size

                            IComment destComment = destDrawing.CreateCellComment(anchor);
                            destComment.String = destWb.GetCreationHelper().CreateRichTextString(srcComment.String?.String ?? "");
                            destComment.Author = srcComment.Author;
                            destComment.Visible = srcComment.Visible;

                            ICell? destCell = destSheet.GetRow(r)?.GetCell(c);
                            if (destCell != null) destCell.CellComment = destComment;
                        }
                        catch { /* skip this one comment rather than fail the sheet */ }
                    }
                }
            }
            catch { /* no comments on this sheet, or couldn't be read */ }
        }

        private static void CopyPrintSettings(IWorkbook srcWb, XSSFWorkbook destWb, ISheet srcSheet, ISheet destSheet, int sheetIndex)
        {
            try
            {
                var srcSetup = srcSheet.PrintSetup;
                var destSetup = destSheet.PrintSetup;
                destSetup.PaperSize = srcSetup.PaperSize;
                destSetup.Landscape = srcSetup.Landscape;
                destSetup.Scale = srcSetup.Scale;
                destSetup.FitWidth = srcSetup.FitWidth;
                destSetup.FitHeight = srcSetup.FitHeight;
                destSetup.HeaderMargin = srcSetup.HeaderMargin;
                destSetup.FooterMargin = srcSetup.FooterMargin;
                destSetup.NoColor = srcSetup.NoColor;

                destSheet.FitToPage = srcSheet.FitToPage;

                foreach (MarginType m in new[] { MarginType.LeftMargin, MarginType.RightMargin, MarginType.TopMargin, MarginType.BottomMargin })
                {
                    try { destSheet.SetMargin(m, srcSheet.GetMargin(m)); } catch { /* ignore */ }
                }

                try
                {
                    destSheet.Header.Left = srcSheet.Header.Left;
                    destSheet.Header.Center = srcSheet.Header.Center;
                    destSheet.Header.Right = srcSheet.Header.Right;
                    destSheet.Footer.Left = srcSheet.Footer.Left;
                    destSheet.Footer.Center = srcSheet.Footer.Center;
                    destSheet.Footer.Right = srcSheet.Footer.Right;
                }
                catch { /* ignore - header/footer text is optional */ }

                try
                {
                    string printArea = srcWb.GetPrintArea(sheetIndex);
                    if (!string.IsNullOrEmpty(printArea))
                        destWb.SetPrintArea(sheetIndex, printArea.Contains('!')
                            ? printArea[(printArea.IndexOf('!') + 1)..]
                            : printArea);
                }
                catch { /* ignore - no print area defined */ }
            }
            catch { /* print setup entirely unavailable for this sheet */ }
        }

        private static void CopyPictures(ISheet srcSheet, ISheet destSheet, XSSFWorkbook destWb)
        {
            try
            {
                // The generic IDrawing interface doesn't expose shape
                // enumeration - only the concrete HSSF implementation does.
                // This method only ever runs on the HSSF (.xls) source path
                // (the already-XSSF case is handled separately and returns
                // before reaching here), so the cast is safe.
                if (srcSheet.DrawingPatriarch is not NPOI.HSSF.UserModel.HSSFPatriarch srcPatriarch) return;

                IDrawing destDrawing = destSheet.CreateDrawingPatriarch();

                foreach (NPOI.HSSF.UserModel.HSSFShape shape in srcPatriarch)
                {
                    if (shape is not NPOI.HSSF.UserModel.HSSFPicture srcPic) continue; // skip shapes/text boxes, pictures only

                    try
                    {
                        IPictureData pictData = srcPic.PictureData;
                        int pictureIndex = destWb.AddPicture(pictData.Data, pictData.PictureType);

                        IClientAnchor srcAnchor = srcPic.ClientAnchor;
                        IClientAnchor destAnchor = destWb.GetCreationHelper().CreateClientAnchor();
                        destAnchor.Col1 = srcAnchor.Col1;
                        destAnchor.Row1 = srcAnchor.Row1;
                        destAnchor.Col2 = srcAnchor.Col2;
                        destAnchor.Row2 = srcAnchor.Row2;
                        destAnchor.Dx1 = srcAnchor.Dx1;
                        destAnchor.Dy1 = srcAnchor.Dy1;
                        destAnchor.Dx2 = srcAnchor.Dx2;
                        destAnchor.Dy2 = srcAnchor.Dy2;

                        destDrawing.CreatePicture(destAnchor, pictureIndex);
                    }
                    catch { /* skip this one image rather than fail the whole sheet */ }
                }
            }
            catch { /* sheet has no drawing layer, or it couldn't be read - skip images for this sheet */ }
        }

        private static void TryCopyColor(Func<IColor> getSrcColor, Action<byte[]> applyRgb)
        {
            try
            {
                var color = getSrcColor();
                if (color is NPOI.HSSF.Util.HSSFColor hssfColor)
                {
                    byte[] triplet = hssfColor.RGB;
                    if (triplet != null && triplet.Length == 3)
                        applyRgb(triplet);
                }
                else if (color is XSSFColor xssfColor && xssfColor.RGB != null)
                {
                    applyRgb(xssfColor.RGB);
                }
            }
            catch { /* leave default (no fill / theme color) if unresolved */ }
        }

        // ------------------------------------------------------------------
        // Engine 2: LibreOffice headless - shells out to soffice.exe, same
        // way ConversionService used to shell out to powershell.exe/Excel.
        // Requires LibreOffice installed on the machine, but has no Excel
        // dependency, no COM, no Protected View / File Block / profile
        // requirements at all.
        // ------------------------------------------------------------------
        private static readonly string[] LibreOfficeCandidatePaths =
        {
            @"C:\Program Files\LibreOffice\program\soffice.exe",
            @"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
        };

        /// <summary>
        /// User-supplied override, e.g. a portable install or a non-default
        /// drive/folder. Checked before the default candidate paths above.
        /// Persisted via ApiKeyStore-style local settings, not hardcoded.
        /// </summary>
        public static string? LibreOfficePathOverride { get; set; }

        private static string? FindSoffice()
        {
            if (!string.IsNullOrWhiteSpace(LibreOfficePathOverride) && File.Exists(LibreOfficePathOverride))
                return LibreOfficePathOverride;
            return Array.Find(LibreOfficeCandidatePaths, File.Exists);
        }

        private static async Task<(bool Success, string Output)> ConvertWithLibreOfficeAsync(string sourcePath, string outputPath)
        {
            string? soffice = FindSoffice();
            if (soffice == null)
                return (false, "LibreOffice not found. Install it (libreoffice.org), or set a custom path via the LibreOffice Path… button.");

            string outDir = Path.GetDirectoryName(outputPath)!;
            Directory.CreateDirectory(outDir);

            var psi = new ProcessStartInfo
            {
                FileName = soffice,
                // --convert-to writes "<originalName>.xlsx" into --outdir;
                // it does not let you pick the exact output filename, so we
                // rename afterward if the caller asked for a different name.
                Arguments = $"--headless --convert-to xlsx --outdir \"{outDir}\" \"{sourcePath}\"",
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true
            };

            try
            {
                using var process = new Process { StartInfo = psi };
                var stdOut = new StringBuilder();
                var stdErr = new StringBuilder();
                process.OutputDataReceived += (s, e) => { if (e.Data != null) stdOut.AppendLine(e.Data); };
                process.ErrorDataReceived += (s, e) => { if (e.Data != null) stdErr.AppendLine(e.Data); };

                process.Start();
                process.BeginOutputReadLine();
                process.BeginErrorReadLine();

                var waitTask = process.WaitForExitAsync();
                var timeoutTask = Task.Delay(TimeSpan.FromSeconds(60));
                var completed = await Task.WhenAny(waitTask, timeoutTask);

                if (completed == timeoutTask)
                {
                    try { process.Kill(true); } catch { /* ignore */ }
                    return (false, "Timed out waiting for LibreOffice to respond.");
                }

                string producedPath = Path.Combine(outDir, Path.GetFileNameWithoutExtension(sourcePath) + ".xlsx");

                if (process.ExitCode != 0 || !File.Exists(producedPath))
                    return (false, $"LibreOffice conversion error: {(stdErr.ToString() + stdOut.ToString()).Trim()}");

                if (!string.Equals(producedPath, outputPath, StringComparison.OrdinalIgnoreCase))
                {
                    if (File.Exists(outputPath)) File.Delete(outputPath);
                    File.Move(producedPath, outputPath);
                }

                return (true, $"Converted:\n  From: {sourcePath}\n  To:   {outputPath}");
            }
            catch (Exception ex)
            {
                return (false, ex.Message);
            }
        }

        // ------------------------------------------------------------------
        // Engine 3: CloudConvert - hosted conversion API. Requires an API
        // key (free tier account at cloudconvert.com) set via ApiKey below,
        // and an internet connection. The file is uploaded to CloudConvert's
        // servers for conversion - do NOT use this engine for sensitive/
        // internal files. Flow: create job (import/upload -> convert ->
        // export/url tasks) -> upload the file to the returned upload form
        // -> poll job status -> download the converted file.
        //
        // NOTE: verify this against CloudConvert's current API docs
        // (https://cloudconvert.com/api/v2) before relying on it - endpoint
        // shapes/fields can change.
        // ------------------------------------------------------------------
        public static string? CloudConvertApiKey { get; set; }

        private static readonly HttpClient _httpClient = new HttpClient
        {
            BaseAddress = new Uri("https://api.cloudconvert.com/v2/")
        };

        private static async Task<(bool Success, string Output)> ConvertWithCloudConvertAsync(string sourcePath, string outputPath)
        {
            if (string.IsNullOrWhiteSpace(CloudConvertApiKey))
                return (false, "CloudConvert API key not set. Set ConversionService.CloudConvertApiKey first.");

            try
            {
                _httpClient.DefaultRequestHeaders.Authorization =
                    new AuthenticationHeaderValue("Bearer", CloudConvertApiKey);

                // 1. Create a job with three chained tasks.
                string inputExt = Path.GetExtension(sourcePath).TrimStart('.').ToLowerInvariant();
                var jobPayload = new
                {
                    tasks = new
                    {
                        import_file = new { operation = "import/upload" },
                        convert_file = new
                        {
                            operation = "convert",
                            input = "import_file",
                            input_format = inputExt,
                            output_format = "xlsx"
                        },
                        export_file = new { operation = "export/url", input = "convert_file" }
                    }
                };

                using var createResp = await _httpClient.PostAsync("jobs",
                    new StringContent(JsonSerializer.Serialize(jobPayload), Encoding.UTF8, "application/json"));
                string createBody = await createResp.Content.ReadAsStringAsync();
                if (!createResp.IsSuccessStatusCode)
                    return (false, $"CloudConvert job creation failed ({(int)createResp.StatusCode}): {createBody}");

                using var createDoc = JsonDocument.Parse(createBody);
                var tasksArr = createDoc.RootElement.GetProperty("data").GetProperty("tasks");

                JsonElement FindTask(string name)
                {
                    foreach (var t in tasksArr.EnumerateArray())
                        if (t.GetProperty("name").GetString() == name) return t;
                    throw new Exception($"Task '{name}' not found in job response.");
                }

                // 2. Upload the file to the import task's returned upload form.
                var importTask = FindTask("import_file");
                var uploadForm = importTask.GetProperty("result").GetProperty("form");
                string uploadUrl = uploadForm.GetProperty("url").GetString()!;
                var uploadParams = uploadForm.GetProperty("parameters");

                using var uploadContent = new MultipartFormDataContent();
                foreach (var p in uploadParams.EnumerateObject())
                    uploadContent.Add(new StringContent(p.Value.GetString() ?? ""), p.Name);

                byte[] fileBytes = await File.ReadAllBytesAsync(sourcePath);
                var fileContent = new ByteArrayContent(fileBytes);
                fileContent.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");
                uploadContent.Add(fileContent, "file", Path.GetFileName(sourcePath));

                using var uploadResp = await _httpClient.PostAsync(uploadUrl, uploadContent);
                if (!uploadResp.IsSuccessStatusCode)
                    return (false, $"CloudConvert upload failed ({(int)uploadResp.StatusCode}): {await uploadResp.Content.ReadAsStringAsync()}");

                // 3. Poll the job until it finishes (or errors/times out).
                string jobId = createDoc.RootElement.GetProperty("data").GetProperty("id").GetString()!;
                string status = "";
                string exportUrl = "";
                var deadline = DateTime.UtcNow.AddSeconds(90);

                while (DateTime.UtcNow < deadline)
                {
                    await Task.Delay(2000);
                    using var pollResp = await _httpClient.GetAsync($"jobs/{jobId}");
                    string pollBody = await pollResp.Content.ReadAsStringAsync();
                    if (!pollResp.IsSuccessStatusCode)
                        return (false, $"CloudConvert status check failed: {pollBody}");

                    using var pollDoc = JsonDocument.Parse(pollBody);
                    var data = pollDoc.RootElement.GetProperty("data");
                    status = data.GetProperty("status").GetString() ?? "";

                    if (status == "error")
                        return (false, $"CloudConvert job failed: {pollBody}");

                    if (status == "finished")
                    {
                        foreach (var t in data.GetProperty("tasks").EnumerateArray())
                        {
                            if (t.GetProperty("name").GetString() == "export_file")
                            {
                                var files = t.GetProperty("result").GetProperty("files");
                                exportUrl = files[0].GetProperty("url").GetString()!;
                            }
                        }
                        break;
                    }
                }

                if (string.IsNullOrEmpty(exportUrl))
                    return (false, "CloudConvert job did not finish within the timeout.");

                // 4. Download the converted file.
                // The export URL is a pre-signed link straight to CloudConvert's
                // storage - it must NOT carry our API Bearer token (that header
                // is for api.cloudconvert.com only). Sending it here causes a
                // 400 Bad Request from the storage backend, which is what was
                // surfacing as an opaque "does not indicate success (400)".
                using var downloadClient = new HttpClient();
                byte[] resultBytes = await downloadClient.GetByteArrayAsync(exportUrl);
                await File.WriteAllBytesAsync(outputPath, resultBytes);

                return (true, $"Converted via CloudConvert:\n  From: {sourcePath}\n  To:   {outputPath}");
            }
            catch (Exception ex)
            {
                return (false, $"CloudConvert error: {ex.Message}");
            }
        }
    }
}
