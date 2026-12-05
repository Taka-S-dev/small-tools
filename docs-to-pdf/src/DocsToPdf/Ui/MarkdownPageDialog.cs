using DocsToPdf.Core.Markdown;

namespace DocsToPdf.Ui;

/// <summary>Markdown のページ設定（用紙・向き・余白・文字の大きさ）を選ぶ。</summary>
internal sealed class MarkdownPageDialog : Form
{
    private readonly ComboBox _paper = Choices(Enum.GetValues<MarkdownPaper>().Select(MarkdownPage.Label));
    private readonly RadioButton _portrait = new() { Text = "縦", AutoSize = true };
    private readonly RadioButton _landscape = new() { Text = "横（横に長い表が多いとき）", AutoSize = true };
    private readonly ComboBox _margin = Choices(Enum.GetValues<MarkdownMargin>().Select(MarkdownPage.Label));
    private readonly ComboBox _scale = Choices(MarkdownPage.Scales.Select(s => s == 100 ? "100%（標準）" : $"{s}%"));

    public MarkdownPageDialog(string fileName, MarkdownPage page)
    {
        SuspendLayout(); // 表示倍率の調整を ResumeLayout まで待たせる（MainForm と同じ）
        Text = $"{fileName} のページ設定";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MinimizeBox = false;
        MaximizeBox = false;
        ShowInTaskbar = false;
        ShowIcon = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;

        var orientation = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0, 3, 0, 3) };
        orientation.Controls.AddRange([_portrait, _landscape]);

        var grid = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Dock = DockStyle.Fill };
        void Row(string label, Control control)
        {
            grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 12, 6) });
            grid.Controls.Add(control);
            control.AccessibleName = label;
        }
        Row("用紙", _paper);
        Row("向き", orientation);
        Row("余白", _margin);
        Row("文字の大きさ", _scale);

        var note = new Label
        {
            Text = "文字の大きさは、画像・表・図も同じ割合で大きく（小さく）します。",
            AutoSize = true,
            MaximumSize = new Size(380, 0),
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 8, 0, 0),
        };
        var reset = ExcelSheetsDialog.DialogButton("標準に戻す");
        var ok = ExcelSheetsDialog.DialogButton("OK", DialogResult.OK);
        var cancel = ExcelSheetsDialog.DialogButton("キャンセル", DialogResult.Cancel);
        var buttons = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, ColumnCount = 3, Margin = new Padding(0, 12, 0, 0) };
        buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        buttons.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        buttons.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        buttons.Controls.Add(reset, 0, 0);
        buttons.Controls.Add(ok, 1, 0);
        buttons.Controls.Add(cancel, 2, 0);

        var root = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Padding = new Padding(12), MinimumSize = new Size(380, 0) };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.Controls.Add(grid);
        root.Controls.Add(note);
        root.Controls.Add(buttons);
        Controls.Add(root);

        Show(page);
        reset.Click += (_, _) => Show(MarkdownPage.Default);
        AcceptButton = ok;
        CancelButton = cancel;
        ResumeLayout(false);
        PerformLayout();
    }

    /// <summary>選んだページ設定。</summary>
    public MarkdownPage Page => new(
        Enum.GetValues<MarkdownPaper>()[_paper.SelectedIndex],
        _landscape.Checked,
        Enum.GetValues<MarkdownMargin>()[_margin.SelectedIndex],
        MarkdownPage.Scales[_scale.SelectedIndex]);

    private void Show(MarkdownPage page)
    {
        _paper.SelectedIndex = Array.IndexOf(Enum.GetValues<MarkdownPaper>(), page.Paper);
        (page.Landscape ? _landscape : _portrait).Checked = true;
        _margin.SelectedIndex = Array.IndexOf(Enum.GetValues<MarkdownMargin>(), page.Margin);
        // 一覧の保存で選べない倍率が入っていても、近い倍率を選んでおく
        int nearest = MarkdownPage.Scales.Select((s, i) => (Distance: Math.Abs(s - page.Scale), i)).Min().i;
        _scale.SelectedIndex = nearest;
    }

    private static ComboBox Choices(IEnumerable<string> items)
    {
        var box = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 220, Margin = new Padding(0, 3, 0, 3) };
        box.Items.AddRange([.. items]);
        return box;
    }

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        Theme.ApplyTitleBar(this);
    }
}
