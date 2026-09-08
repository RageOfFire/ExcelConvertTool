using System;
using System.Drawing;
using System.Windows.Forms;
using ExcelConverterTool.Controls;
using ExcelConverterTool.Services;
using ExcelConverterTool.Theme;

namespace ExcelConverterTool
{
    /// <summary>
    /// Small modal dialog for entering/clearing the user's own CloudConvert
    /// API key. The key is stored locally via ApiKeyStore (DPAPI-encrypted,
    /// per Windows user) - it is never written into the project/source.
    /// </summary>
    public class ApiKeyDialog : Form
    {
        private readonly TextBox _txtKey;

        public ApiKeyDialog()
        {
            Text = "CloudConvert API Key";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            Size = new Size(460, 210);
            BackColor = ExcelColors.Background;
            Font = new Font("Segoe UI", 9.5F);

            var lbl = new Label
            {
                Text = "Paste your own CloudConvert API key (from your account at\n" +
                       "cloudconvert.com → Dashboard → API Keys). It's stored only on\n" +
                       "this PC, encrypted, and never bundled with the app.",
                Location = new Point(15, 15),
                Size = new Size(420, 55),
                ForeColor = ExcelColors.TextMain
            };

            _txtKey = new TextBox
            {
                Location = new Point(15, 78),
                Width = 420,
                UseSystemPasswordChar = true,
                PlaceholderText = "API key…",
                Text = ApiKeyStore.Load() ?? ""
            };

            var chkShow = new CheckBox
            {
                Text = "Show key",
                Location = new Point(15, 106),
                AutoSize = true,
                ForeColor = ExcelColors.TextMain
            };
            chkShow.CheckedChanged += (s, e) => _txtKey.UseSystemPasswordChar = !chkShow.Checked;

            var btnClear = new ExcelButton
            {
                Text = "Remove Saved Key",
                Style = ExcelButtonStyle.Secondary,
                Location = new Point(15, 140),
                Width = 150
            };
            btnClear.Click += (s, e) =>
            {
                ApiKeyStore.Clear();
                ConversionService.CloudConvertApiKey = null;
                _txtKey.Text = "";
            };

            var btnSave = new ExcelButton
            {
                Text = "Save",
                Style = ExcelButtonStyle.Primary,
                Location = new Point(275, 140),
                Width = 80
            };
            btnSave.Click += (s, e) =>
            {
                string key = _txtKey.Text.Trim();
                if (string.IsNullOrEmpty(key))
                {
                    MessageBox.Show(this, "Enter a key, or use \"Remove Saved Key\" to clear it.",
                        "CloudConvert API Key", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                ApiKeyStore.Save(key);
                ConversionService.CloudConvertApiKey = key;
                DialogResult = DialogResult.OK;
                Close();
            };

            var btnCancel = new ExcelButton
            {
                Text = "Cancel",
                Style = ExcelButtonStyle.Secondary,
                Location = new Point(360, 140),
                Width = 80
            };
            btnCancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };

            Controls.Add(lbl);
            Controls.Add(_txtKey);
            Controls.Add(chkShow);
            Controls.Add(btnClear);
            Controls.Add(btnSave);
            Controls.Add(btnCancel);

            AcceptButton = btnSave;
            CancelButton = btnCancel;
        }
    }
}
