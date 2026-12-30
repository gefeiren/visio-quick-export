using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace VisioQuickExport
{
    public class FileNamePromptForm : Form
    {
        private readonly string _ext;
        private string _targetFolder;
        private float _scale = 1.0f;

        private Label _lblFolderValue;
        private Panel _nameWrap;
        private TextBox _txtName;
        private Button _btnExport;
        private Button _btnCancel;

        private static readonly Color BgWindow      = Color.FromArgb(244, 246, 249);
        private static readonly Color BgCard        = Color.White;
        private static readonly Color BorderCard    = Color.FromArgb(224, 229, 236);
        private static readonly Color BorderInput   = Color.FromArgb(198, 206, 217);
        private static readonly Color AccentBlue    = Color.FromArgb(0, 114, 198);
        private static readonly Color AccentHover   = Color.FromArgb(16, 98, 174);
        private static readonly Color AccentPressed = Color.FromArgb(0, 82, 148);
        private static readonly Color TextPrimary   = Color.FromArgb(31, 35, 40);
        private static readonly Color TextSecondary = Color.FromArgb(99, 108, 118);
        private static readonly Color PillBg        = Color.FromArgb(240, 243, 247);
        private static readonly Color BtnSecHover   = Color.FromArgb(242, 245, 248);
        private static readonly Color BtnSecDown    = Color.FromArgb(230, 235, 241);

        public string SelectedFilePath { get; private set; }

        public FileNamePromptForm(string formatLabel, string ext, string scopeLabel, int dpi, string targetFolder, string defaultBaseName)
        {
            _ext = (ext ?? "tif").TrimStart('.');
            _targetFolder = targetFolder ?? ExportSettings.GetDefaultDesktopFolder();

            DetectDpiScale();
            InitializeUi(formatLabel, scopeLabel, dpi, defaultBaseName);
        }

        private void DetectDpiScale()
        {
            try
            {
                using (Graphics g = this.CreateGraphics())
                {
                    if (g.DpiX > 0) _scale = g.DpiX / 96.0f;
                }
            }
            catch
            {
                _scale = 1.0f;
            }
            if (_scale < 1.0f) _scale = 1.0f;
        }

        private int S(int px)
        {
            return (int)Math.Round(px * _scale);
        }

        private void InitializeUi(string formatLabel, string scopeLabel, int dpi, string defaultBaseName)
        {
            this.SuspendLayout();

            this.Text = string.Format("导出 {0} — 输入文件名", formatLabel);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.AutoScaleMode = AutoScaleMode.None;
            this.BackColor = BgWindow;
            this.ForeColor = TextPrimary;

            Font bodyFont    = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            Font boldFont    = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            Font hintFont    = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            this.Font = bodyFont;

            int formWidth = S(480);
            int outerPad = S(16);
            int cardWidth = formWidth - outerPad * 2;

            TableLayoutPanel root = new TableLayoutPanel();
            root.ColumnCount = 1;
            root.RowCount = 2;
            root.Dock = DockStyle.Top;
            root.AutoSize = true;
            root.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            root.Padding = new Padding(outerPad, S(14), outerPad, S(12));
            root.BackColor = BgWindow;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, cardWidth));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // --- 主卡片 ---
            Panel card = new Panel();
            card.BackColor = BgCard;
            card.Dock = DockStyle.Fill;
            card.AutoSize = true;
            card.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            card.MinimumSize = new Size(cardWidth, 0);
            card.Padding = new Padding(S(16), S(14), S(16), S(16));
            card.Margin = new Padding(0, 0, 0, S(12));
            card.Paint += OnCardBorderPaint;

            TableLayoutPanel grid = new TableLayoutPanel();
            grid.ColumnCount = 1;
            grid.RowCount = 4;
            grid.Dock = DockStyle.Top;
            grid.AutoSize = true;
            grid.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            grid.Margin = new Padding(0);
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // Row 0: 导出信息摘要（范围 + DPI）
            Label lblMeta = new Label();
            lblMeta.Text = string.Format("导出范围：{0}    |    规格：{1} · {2} DPI · 24 位", scopeLabel, formatLabel, dpi);
            lblMeta.Font = hintFont;
            lblMeta.ForeColor = AccentBlue;
            lblMeta.AutoSize = true;
            lblMeta.Margin = new Padding(0, 0, 0, S(8));
            grid.Controls.Add(lblMeta, 0, 0);

            // Row 1: 目标目录 + 临时更改按钮
            TableLayoutPanel dirRow = new TableLayoutPanel();
            dirRow.ColumnCount = 3;
            dirRow.RowCount = 1;
            dirRow.Dock = DockStyle.Fill;
            dirRow.AutoSize = true;
            dirRow.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            dirRow.Margin = new Padding(0, 0, 0, S(12));
            dirRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            dirRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            dirRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            dirRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            Label lblDirTitle = new Label();
            lblDirTitle.Text = "保存目录：";
            lblDirTitle.Font = hintFont;
            lblDirTitle.ForeColor = TextSecondary;
            lblDirTitle.AutoSize = true;
            lblDirTitle.Anchor = AnchorStyles.Left;
            lblDirTitle.Margin = new Padding(0, S(3), S(4), S(3));

            _lblFolderValue = new Label();
            _lblFolderValue.Text = _targetFolder;
            _lblFolderValue.Font = hintFont;
            _lblFolderValue.ForeColor = TextPrimary;
            _lblFolderValue.AutoEllipsis = true;
            _lblFolderValue.Dock = DockStyle.Fill;
            _lblFolderValue.TextAlign = ContentAlignment.MiddleLeft;
            _lblFolderValue.Margin = new Padding(0, S(2), S(8), S(2));

            ToolTip tip = new ToolTip();
            tip.SetToolTip(_lblFolderValue, _targetFolder);

            Button btnChangeDir = CreateSecondaryButton("更改...", hintFont, S(62), S(26));
            btnChangeDir.Margin = new Padding(0);
            btnChangeDir.Click += delegate
            {
                using (FolderBrowserDialog dlg = new FolderBrowserDialog())
                {
                    dlg.Description = "选择本次导出的目标文件夹";
                    dlg.ShowNewFolderButton = true;
                    if (Directory.Exists(_targetFolder)) dlg.SelectedPath = _targetFolder;
                    if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrEmpty(dlg.SelectedPath))
                    {
                        _targetFolder = dlg.SelectedPath;
                        _lblFolderValue.Text = _targetFolder;
                        tip.SetToolTip(_lblFolderValue, _targetFolder);
                    }
                }
            };

            dirRow.Controls.Add(lblDirTitle, 0, 0);
            dirRow.Controls.Add(_lblFolderValue, 1, 0);
            dirRow.Controls.Add(btnChangeDir, 2, 0);
            grid.Controls.Add(dirRow, 0, 1);

            // Row 2: 文件名标题
            Label lblName = new Label();
            lblName.Text = "文件名称（回车直接导出）";
            lblName.Font = boldFont;
            lblName.ForeColor = TextPrimary;
            lblName.AutoSize = true;
            lblName.Margin = new Padding(0, 0, 0, S(6));
            grid.Controls.Add(lblName, 0, 2);

            // Row 3: [ 文件名输入框 100% ] [ .tif 扩展名标签 ]
            TableLayoutPanel inputRow = new TableLayoutPanel();
            inputRow.ColumnCount = 2;
            inputRow.RowCount = 1;
            inputRow.Dock = DockStyle.Fill;
            inputRow.AutoSize = true;
            inputRow.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            inputRow.Margin = new Padding(0);
            inputRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            inputRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            inputRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _txtName = new TextBox();
            _txtName.BorderStyle = BorderStyle.None;
            _txtName.Font = bodyFont;
            _txtName.ForeColor = TextPrimary;
            _txtName.BackColor = Color.White;
            _txtName.Dock = DockStyle.Fill;
            _txtName.Text = defaultBaseName ?? "";

            int inputH = Math.Max(S(34), _txtName.PreferredHeight + S(14));

            _nameWrap = new Panel();
            _nameWrap.BackColor = Color.White;
            _nameWrap.Padding = new Padding(S(10), S(7), S(10), S(6));
            _nameWrap.Dock = DockStyle.Fill;
            _nameWrap.Height = inputH;
            _nameWrap.MinimumSize = new Size(S(200), inputH);
            _nameWrap.Margin = new Padding(0, 0, S(6), 0);
            _nameWrap.Paint += OnInputBorderPaint;
            _nameWrap.Controls.Add(_txtName);
            _txtName.Enter += delegate { _nameWrap.Invalidate(); };
            _txtName.Leave += delegate { _nameWrap.Invalidate(); };

            Label lblExt = new Label();
            lblExt.Text = "." + _ext;
            lblExt.Font = boldFont;
            lblExt.ForeColor = TextSecondary;
            lblExt.BackColor = PillBg;
            lblExt.TextAlign = ContentAlignment.MiddleCenter;
            lblExt.Size = new Size(S(56), inputH);
            lblExt.Margin = new Padding(0);

            inputRow.Controls.Add(_nameWrap, 0, 0);
            inputRow.Controls.Add(lblExt, 1, 0);
            grid.Controls.Add(inputRow, 0, 3);

            card.Controls.Add(grid);

            // --- 底部按钮栏 ---
            TableLayoutPanel footer = new TableLayoutPanel();
            footer.ColumnCount = 3;
            footer.RowCount = 1;
            footer.Dock = DockStyle.Fill;
            footer.AutoSize = true;
            footer.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            footer.Margin = new Padding(0);
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            int btnH = S(34);
            _btnExport = CreatePrimaryButton("导出", bodyFont, S(92), btnH);
            _btnExport.Margin = new Padding(0, 0, S(8), 0);
            _btnExport.Click += OnConfirmClick;

            _btnCancel = CreateSecondaryButton("取消", bodyFont, S(82), btnH);
            _btnCancel.DialogResult = DialogResult.Cancel;
            _btnCancel.Margin = new Padding(0);

            footer.Controls.Add(_btnExport, 1, 0);
            footer.Controls.Add(_btnCancel, 2, 0);

            root.Controls.Add(card, 0, 0);
            root.Controls.Add(footer, 0, 1);

            this.Controls.Add(root);
            this.AcceptButton = _btnExport;
            this.CancelButton = _btnCancel;

            this.Shown += delegate
            {
                _txtName.Focus();
                _txtName.SelectAll();
            };

            this.ResumeLayout(true);
            root.PerformLayout();
            this.ClientSize = new Size(formWidth, root.PreferredSize.Height + S(4));
        }

        private void OnConfirmClick(object sender, EventArgs e)
        {
            string raw = (_txtName.Text ?? "").Trim();
            if (string.IsNullOrEmpty(raw))
            {
                MessageBox.Show(this, "请输入导出文件名。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtName.Focus();
                return;
            }

            // 如果用户手动输入了同名扩展名，避免生成 foo.tif.tif
            raw = StripMatchingExtension(raw, _ext);

            if (ContainsIllegalFileNameChars(raw))
            {
                MessageBox.Show(this, "文件名不能包含以下字符：\\ / : * ? \" < > |", "文件名无效",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtName.Focus();
                _txtName.SelectAll();
                return;
            }

            string clean = raw.TrimEnd('.', ' ');
            if (string.IsNullOrEmpty(clean))
            {
                MessageBox.Show(this, "文件名不能仅由空格或点号组成。", "文件名无效",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtName.Focus();
                return;
            }

            string fullPath = Path.Combine(_targetFolder, clean + "." + _ext);
            if (File.Exists(fullPath))
            {
                DialogResult overwrite = MessageBox.Show(
                    this,
                    "目标文件已存在：\r\n" + fullPath + "\r\n\r\n是否覆盖该文件？",
                    "确认覆盖",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2);
                if (overwrite != DialogResult.Yes)
                {
                    _txtName.Focus();
                    _txtName.SelectAll();
                    return;
                }
            }

            SelectedFilePath = fullPath;
            this.DialogResult = DialogResult.OK;
            this.Close();
        }

        private static string StripMatchingExtension(string name, string ext)
        {
            string lower = name.ToLowerInvariant();
            string e = ext.ToLowerInvariant();
            if (lower.EndsWith("." + e))
            {
                return name.Substring(0, name.Length - e.Length - 1);
            }
            if (e == "tif" && lower.EndsWith(".tiff"))
            {
                return name.Substring(0, name.Length - 5);
            }
            if (e == "jpg" && lower.EndsWith(".jpeg"))
            {
                return name.Substring(0, name.Length - 5);
            }
            return name;
        }

        private static bool ContainsIllegalFileNameChars(string name)
        {
            for (int i = 0; i < name.Length; i++)
            {
                char ch = name[i];
                if ("\\/:*?\"<>|".IndexOf(ch) >= 0 || ch < 32) return true;
            }
            return false;
        }

        private Button CreatePrimaryButton(string text, Font font, int width, int height)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.Font = font;
            btn.FlatStyle = FlatStyle.Flat;
            btn.BackColor = AccentBlue;
            btn.ForeColor = Color.White;
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = AccentHover;
            btn.FlatAppearance.MouseDownBackColor = AccentPressed;
            btn.Cursor = Cursors.Hand;
            btn.Size = new Size(width, height);
            return btn;
        }

        private Button CreateSecondaryButton(string text, Font font, int width, int height)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.Font = font;
            btn.FlatStyle = FlatStyle.Flat;
            btn.BackColor = Color.White;
            btn.ForeColor = TextPrimary;
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.BorderColor = BorderInput;
            btn.FlatAppearance.MouseOverBackColor = BtnSecHover;
            btn.FlatAppearance.MouseDownBackColor = BtnSecDown;
            btn.Cursor = Cursors.Hand;
            btn.Size = new Size(width, height);
            return btn;
        }

        private void OnCardBorderPaint(object sender, PaintEventArgs e)
        {
            Panel p = sender as Panel;
            if (p == null) return;
            using (Pen pen = new Pen(BorderCard, 1))
            {
                e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1);
            }
        }

        private void OnInputBorderPaint(object sender, PaintEventArgs e)
        {
            Panel p = sender as Panel;
            if (p == null) return;
            Color c = (_txtName != null && _txtName.Focused) ? AccentBlue : BorderInput;
            using (Pen pen = new Pen(c, 1))
            {
                e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1);
            }
        }
    }
}
