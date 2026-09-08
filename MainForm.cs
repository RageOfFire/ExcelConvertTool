using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using ExcelConverterTool.Controls;
using ExcelConverterTool.Services;
using ExcelConverterTool.Theme;

namespace ExcelConverterTool
{
    public class MainForm : Form
    {
        private static readonly string[] AcceptedExtensions = { ".xls", ".xlsb", ".xlsm", ".xlt", ".xlw" };

        private readonly Panel _dropZone;
        private readonly Label _dropLabel;
        private readonly ListView _list;
        private readonly ExcelButton _btnAddFiles;
        private readonly ExcelButton _btnRemove;
        private readonly ExcelButton _btnClear;
        private readonly ExcelButton _btnConvert;
        private readonly ExcelButton _btnOpenFolder;
        private readonly ExcelButton _btnApiKey;
        private readonly ComboBox _cmbEngine;
        private readonly CheckBox _chkSameFolder;
        private readonly TextBox _txtOutputFolder;
        private readonly ExcelButton _btnBrowseOutput;
        private readonly Label _lblStatus;
        private readonly ProgressBar _progress;

        // full path is kept alongside each ListViewItem via .Tag
        public MainForm()
        {
            Text = "XLS to XLSX Converter";
            StartPosition = FormStartPosition.CenterScreen;
            Size = new Size(820, 640);
            MinimumSize = new Size(680, 500);
            BackColor = ExcelColors.Background;
            Font = new Font("Segoe UI", 9.5F);
            AllowDrop = true;

            string iconPath = Path.Combine(AppContext.BaseDirectory, "Assets", "app.ico");
            if (File.Exists(iconPath))
                Icon = new Icon(iconPath);

            // ---- Ribbon-style header ----
            Panel header = new()
            {
                Dock = DockStyle.Top,
                Height = 64,
                BackColor = ExcelColors.RibbonGreen
            };
            Label lblTitle = new()
            {
                Text = "📊  XLS → XLSX Converter",
                Font = new Font("Segoe UI", 16F, FontStyle.Bold),
                ForeColor = Color.White,
                AutoSize = true,
                Location = new Point(20, 15)
            };
            header.Controls.Add(lblTitle);
            Controls.Add(header);

            // ---- Body container ----
            Panel body = new()
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(20),
                BackColor = ExcelColors.Background
            };
            Controls.Add(body);
            body.BringToFront();

            // ---- Drop zone ----
            _dropZone = new Panel
            {
                Dock = DockStyle.Top,
                Height = 110,
                BackColor = ExcelColors.CardBg,
                Margin = new Padding(0, 0, 0, 12),
                Cursor = Cursors.Hand,
                AllowDrop = true
            };
            _dropZone.Paint += DropZone_Paint;
            _dropLabel = new Label
            {
                Text = "⬇  Drag & drop .xls files here, or click to browse (multiple files supported)",
                Font = new Font("Segoe UI", 10.5F),
                ForeColor = ExcelColors.TextMuted,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter
            };
            _dropZone.Controls.Add(_dropLabel);
            _dropZone.DragEnter += DropZone_DragEnter;
            _dropZone.DragLeave += (s, e) => { _dropZone.Invalidate(); };
            _dropZone.DragDrop += DropZone_DragDrop;
            _dropZone.Click += (s, e) => BrowseFiles();
            _dropLabel.Click += (s, e) => BrowseFiles();
            body.Controls.Add(_dropZone);

            // ---- Toolbar row ----
            FlowLayoutPanel toolbar = new()
            {
                Dock = DockStyle.Top,
                Height = 90, // tall enough for two wrapped rows of buttons
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0, 0, 0, 10)
            };

            _btnAddFiles = MakeButton("＋ Add Files…", ExcelButtonStyle.Secondary, 120);
            _btnAddFiles.Click += (s, e) => BrowseFiles();

            _btnRemove = MakeButton("Remove Selected", ExcelButtonStyle.Secondary, 140);
            _btnRemove.Click += (s, e) => RemoveSelected();

            _btnClear = MakeButton("Clear All", ExcelButtonStyle.Secondary, 100);
            _btnClear.Click += (s, e) => { _list.Items.Clear(); UpdateStatus(); };

            _btnConvert = MakeButton("▶ Convert All", ExcelButtonStyle.Primary, 140);
            _btnConvert.Click += async (s, e) => await ConvertAllAsync();

            _btnOpenFolder = MakeButton("📂 Open Output Folder", ExcelButtonStyle.Secondary, 170);
            _btnOpenFolder.Click += (s, e) => OpenOutputFolder();

            _btnApiKey = MakeButton("🔑 CloudConvert Key…", ExcelButtonStyle.Secondary, 170);
            _btnApiKey.Click += (s, e) => new ApiKeyDialog().ShowDialog(this);

            // Engine picker - NPOI (offline) or CloudConvert (needs API key,
            // no install required either way).
            var lblEngine = new Label
            {
                Text = "Engine:",
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Margin = new Padding(10, 12, 4, 0),
                ForeColor = ExcelColors.TextMain
            };
            _cmbEngine = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 150,
                Margin = new Padding(0, 8, 10, 0)
            };
            _cmbEngine.Items.AddRange(new object[] { "NPOI", "CloudConvert" });
            _cmbEngine.SelectedIndex = 0; // NPOI default - fully offline, fastest

            // Load a previously-saved key (if any) so CloudConvert conversions
            // work without re-entering it every launch.
            ConversionService.CloudConvertApiKey = ApiKeyStore.Load();

            toolbar.Controls.Add(lblEngine);
            toolbar.Controls.Add(_cmbEngine);
            toolbar.Controls.Add(_btnAddFiles);
            toolbar.Controls.Add(_btnRemove);
            toolbar.Controls.Add(_btnClear);
            toolbar.Controls.Add(_btnConvert);
            toolbar.Controls.Add(_btnOpenFolder);
            toolbar.Controls.Add(_btnApiKey);
            body.Controls.Add(toolbar);

            // ---- Output folder row ----
            Panel outputRow = new() { Dock = DockStyle.Top, Height = 34, Margin = new Padding(0, 0, 0, 10) };
            _chkSameFolder = new CheckBox
            {
                Text = "Save next to source file",
                Checked = true,
                AutoSize = true,
                Location = new Point(0, 6),
                ForeColor = ExcelColors.TextMain
            };
            _chkSameFolder.CheckedChanged += (s, e) =>
            {
                _txtOutputFolder.Enabled = !_chkSameFolder.Checked;
                _btnBrowseOutput.Enabled = !_chkSameFolder.Checked;
            };
            _txtOutputFolder = new TextBox
            {
                Location = new Point(190, 4),
                Width = 480,
                Enabled = false,
                PlaceholderText = "Choose an output folder…"
            };
            _btnBrowseOutput = MakeButton("Browse…", ExcelButtonStyle.Secondary, 90);
            _btnBrowseOutput.Location = new Point(680, 0);
            _btnBrowseOutput.Enabled = false;
            _btnBrowseOutput.Click += (s, e) =>
            {
                using FolderBrowserDialog fbd = new();
                if (fbd.ShowDialog() == DialogResult.OK) _txtOutputFolder.Text = fbd.SelectedPath;
            };
            outputRow.Controls.Add(_chkSameFolder);
            outputRow.Controls.Add(_txtOutputFolder);
            outputRow.Controls.Add(_btnBrowseOutput);
            body.Controls.Add(outputRow);

            // ---- File list ----
            _list = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                MultiSelect = true,
                GridLines = false,
                BackColor = ExcelColors.CardBg,
                ForeColor = ExcelColors.TextMain,
                BorderStyle = BorderStyle.FixedSingle,
                AllowDrop = true
            };
            _list.Columns.Add("File", 320);
            _list.Columns.Add("Folder", 260);
            _list.Columns.Add("Status", 140);
            _list.DragEnter += DropZone_DragEnter;
            _list.DragDrop += DropZone_DragDrop;
            body.Controls.Add(_list);
            _list.BringToFront();

            // Re-order docking: list fills remaining space, so add it first among Fill/Top mix.
            // (WinForms docks in reverse add order for same DockStyle.Top; Fill added last works correctly.)

            // ---- Footer status bar ----
            Panel footer = new() { Dock = DockStyle.Bottom, Height = 40, BackColor = ExcelColors.CardBg, Padding = new Padding(10, 8, 10, 8) };
            _lblStatus = new Label
            {
                Text = "Ready. 0 file(s) queued.",
                AutoSize = false,
                Dock = DockStyle.Left,
                Width = 400,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = ExcelColors.TextMuted
            };
            _progress = new ProgressBar { Dock = DockStyle.Right, Width = 260, Height = 20, Style = ProgressBarStyle.Continuous };
            footer.Controls.Add(_progress);
            footer.Controls.Add(_lblStatus);
            Controls.Add(footer);

            DragEnter += DropZone_DragEnter;
            DragDrop += DropZone_DragDrop;
        }

        private ExcelButton MakeButton(string text, ExcelButtonStyle style, int width)
        {
            return new ExcelButton
            {
                Text = text,
                Style = style,
                Width = width,
                Margin = new Padding(0, 0, 8, 0)
            };
        }

        private void DropZone_Paint(object? sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            var rect = new Rectangle(1, 1, _dropZone.Width - 3, _dropZone.Height - 3);
            using var pen = new Pen(ExcelColors.DropZoneBorderIdle, 2) { DashStyle = System.Drawing.Drawing2D.DashStyle.Dash };
            g.DrawRectangle(pen, rect);
        }

        private void DropZone_DragEnter(object? sender, DragEventArgs e)
        {
            e.Effect = e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        }

        private void DropZone_DragDrop(object? sender, DragEventArgs e)
        {
            if (e.Data == null || !e.Data.GetDataPresent(DataFormats.FileDrop)) return;
            var paths = (string[])e.Data.GetData(DataFormats.FileDrop);
            AddFiles(paths);
        }

        private void BrowseFiles()
        {
            using OpenFileDialog ofd = new()
            {
                Title = "Select .xls file(s) to convert to .xlsx",
                Filter = "Excel Workbooks (*.xls;*.xlsb;*.xlsm;*.xlt;*.xlw)|*.xls;*.xlsb;*.xlsm;*.xlt;*.xlw|All Files (*.*)|*.*",
                Multiselect = true
            };
            if (ofd.ShowDialog() == DialogResult.OK)
                AddFiles(ofd.FileNames);
        }

        private void AddFiles(IEnumerable<string> paths)
        {
            var existing = new HashSet<string>(
                _list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag!),
                StringComparer.OrdinalIgnoreCase);

            int added = 0, skipped = 0;
            foreach (var raw in paths)
            {
                if (Directory.Exists(raw))
                {
                    // allow dropping a whole folder: pick up matching files inside it
                    var inner = Directory.GetFiles(raw, "*.*", SearchOption.TopDirectoryOnly)
                        .Where(f => AcceptedExtensions.Contains(Path.GetExtension(f).ToLowerInvariant()));
                    foreach (var f in inner) AddSingle(f, existing, ref added, ref skipped);
                    continue;
                }
                AddSingle(raw, existing, ref added, ref skipped);
            }
            UpdateStatus(added > 0 ? $"Added {added} file(s)." + (skipped > 0 ? $" Skipped {skipped} unsupported file(s)." : "") : null);
        }

        private void AddSingle(string path, HashSet<string> existing, ref int added, ref int skipped)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (!AcceptedExtensions.Contains(ext) || existing.Contains(path))
            {
                skipped++;
                return;
            }
            var item = new ListViewItem(Path.GetFileName(path)) { Tag = path };
            item.SubItems.Add(Path.GetDirectoryName(path) ?? "");
            item.SubItems.Add("Queued");
            _list.Items.Add(item);
            existing.Add(path);
            added++;
        }

        private void RemoveSelected()
        {
            foreach (ListViewItem item in _list.SelectedItems.Cast<ListViewItem>().ToList())
                _list.Items.Remove(item);
            UpdateStatus();
        }

        private void OpenOutputFolder()
        {
            string? folder = !_chkSameFolder.Checked && !string.IsNullOrWhiteSpace(_txtOutputFolder.Text)
                ? _txtOutputFolder.Text
                : (_list.Items.Count > 0 ? Path.GetDirectoryName((string)_list.Items[0].Tag!) : null);

            if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
            {
                MessageBox.Show("No output folder to open yet.", "Open Output Folder", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = folder, UseShellExecute = true });
        }

        private async System.Threading.Tasks.Task ConvertAllAsync()
        {
            if (_list.Items.Count == 0)
            {
                MessageBox.Show("Add or drop some .xls files first.", "Nothing to Convert", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (!_chkSameFolder.Checked && string.IsNullOrWhiteSpace(_txtOutputFolder.Text))
            {
                MessageBox.Show("Choose an output folder, or check \"Save next to source file\".", "Output Folder Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetBusy(true);
            _progress.Minimum = 0;
            _progress.Maximum = _list.Items.Count;
            _progress.Value = 0;

            int success = 0, failed = 0;
            var failures = new List<string>();

            foreach (ListViewItem item in _list.Items)
            {
                string srcPath = (string)item.Tag!;
                item.SubItems[2].Text = "Converting…";
                item.ForeColor = ExcelColors.Warning;
                UpdateStatus($"Converting {item.Text}…");
                Application.DoEvents();

                string? outPath = null;
                if (!_chkSameFolder.Checked)
                {
                    string outFolder = _txtOutputFolder.Text;
                    Directory.CreateDirectory(outFolder);
                    outPath = Path.Combine(outFolder, Path.GetFileNameWithoutExtension(srcPath) + ".xlsx");
                }

                ConversionEngine engine = _cmbEngine.SelectedItem?.ToString() switch
                {
                    "CloudConvert" => ConversionEngine.CloudConvert,
                    _ => ConversionEngine.Npoi
                };

                var (ok, output) = await ConversionService.ConvertAsync(srcPath, outPath, engine);

                item.SubItems[2].Text = ok ? "✓ Done" : "✗ Failed";
                item.ForeColor = ok ? ExcelColors.Success : ExcelColors.Danger;
                item.ToolTipText = output;

                if (ok) success++;
                else { failed++; failures.Add($"{item.Text}: {output}"); }

                _progress.Value++;
            }

            SetBusy(false);
            UpdateStatus($"Done. {success} succeeded, {failed} failed.");

            string summary = $"Converted {success} file(s) successfully, {failed} failed.";
            if (failed > 0)
                summary += "\n\n" + string.Join("\n", failures.Take(10));

            MessageBox.Show(summary, failed == 0 ? "Conversion Complete" : "Conversion Finished with Issues",
                MessageBoxButtons.OK, failed == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }

        private void SetBusy(bool busy)
        {
            _btnConvert.Enabled = !busy;
            _btnAddFiles.Enabled = !busy;
            _btnRemove.Enabled = !busy;
            _btnClear.Enabled = !busy;
            Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
        }

        private void UpdateStatus(string? message = null)
        {
            _lblStatus.Text = message ?? $"{_list.Items.Count} file(s) queued.";
        }
    }
}
