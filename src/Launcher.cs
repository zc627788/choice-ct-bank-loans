using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

internal static class Launcher
{
    internal static string[] Choose()
    {
        Application.EnableVisualStyles();
        using (var font = new Font("Microsoft YaHei UI", 10))
        using (var form = new Form
        {
            Text = "Choice 城投银行借款批量导出（客户端 API 版）",
            Width = 760,
            Height = 435,
            Font = font,
            AutoScaleMode = AutoScaleMode.Dpi,
            AutoScaleDimensions = new SizeF(96, 96),
            StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MaximizeBox = false,
            MinimizeBox = false
        })
        using (var info = new Label
        {
            Left = 24,
            Top = 18,
            Width = 700,
            Height = 125,
            Text = "请确认本机 Choice 金融终端处于已登录状态（后台运行即可，不占用鼠标键盘）。\r\n"
                + "口径：2018 年报（东财口径）；企业融资 → 银行借款时间范围：全部。\r\n"
                + "每导完一个省份，自动将该省全部 Excel 与明细打包为 <省名>.zip。\r\n"
                + "汇总写入 _choice_summary_v2.csv：新省份自动补充行，已爬省份重新爬取时不跳过，\r\n"
                + "直接刷新为最新一次数量、累加爬取次数，并自动向右新增“第N次爬取时间”列。"
        })
        using (var folderLabel = new Label
        {
            Left = 24,
            Top = 152,
            Width = 650,
            Height = 24,
            Text = "保存目录（各省 Excel 文件夹、<省名>.zip 与 _choice_summary_v2.csv 均保存在此目录）"
        })
        using (var folder = new TextBox
        {
            Left = 24,
            Top = 180,
            Width = 610,
            TabIndex = 0,
            Text = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "导出结果")
        })
        using (var browse = new Button { Left = 646, Top = 178, Width = 80, Height = 30, Text = "浏览…", TabIndex = 1 })
        using (var mode = new ComboBox
        {
            Left = 24,
            Top = 236,
            Width = 450,
            TabIndex = 2,
            DropDownStyle = ComboBoxStyle.DropDownList
        })
        using (var province = new ComboBox
        {
            Left = 496,
            Top = 236,
            Width = 230,
            TabIndex = 3,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Enabled = false
        })
        using (var note = new Label
        {
            Left = 24,
            Top = 283,
            Width = 700,
            Height = 28,
            Text = "八省区顺序：江西、山东、山西、湖北、广东、广西、海南、宁夏。"
        })
        using (var cancel = new Button
        {
            Left = 404,
            Top = 330,
            Width = 110,
            Height = 40,
            Text = "取消",
            DialogResult = DialogResult.Cancel,
            TabIndex = 5
        })
        using (var start = new Button
        {
            Left = 528,
            Top = 330,
            Width = 198,
            Height = 40,
            Text = "开始导出",
            TabIndex = 4
        })
        {
            mode.Items.AddRange(new object[]
            {
                "银行授信：全国未爬省份补充",
                "银行授信：全国34省全量重爬",
                "银行授信：指定省区",
                "银行借贷：全国未爬省份补充",
                "银行借贷：全国34省全量重爬",
                "银行借贷：指定省区"
            });
            province.Items.AddRange(new object[]
            {
                "北京", "天津", "河北", "山西", "内蒙古", "辽宁", "吉林", "黑龙江",
                "上海", "江苏", "浙江", "安徽", "福建", "江西", "山东", "河南",
                "湖北", "湖南", "广东", "广西", "海南", "重庆", "四川", "贵州",
                "云南", "西藏", "陕西", "甘肃", "青海", "宁夏", "新疆", "香港", "澳门", "台湾"
            });
            mode.SelectedIndex = 0;
            province.SelectedIndex = 0;
            mode.SelectedIndexChanged += (sender, args) => province.Enabled = mode.SelectedIndex == 2 || mode.SelectedIndex == 5;
            browse.Click += (sender, args) =>
            {
                using (var dialog = new FolderBrowserDialog { SelectedPath = folder.Text })
                    if (dialog.ShowDialog(form) == DialogResult.OK) folder.Text = dialog.SelectedPath;
            };
            string root = null;
            start.Click += (sender, args) =>
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(folder.Text)) throw new ArgumentException("请选择保存目录。");
                    root = Path.GetFullPath(folder.Text.Trim());
                    form.DialogResult = DialogResult.OK;
                    form.Close();
                }
                catch (Exception error)
                {
                    MessageBox.Show(form, error.Message, "保存目录无效", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };
            form.Controls.AddRange(new Control[] { info, folderLabel, folder, browse, mode, province, note, cancel, start });
            form.AcceptButton = start;
            form.CancelButton = cancel;
            if (form.ShowDialog() != DialogResult.OK) return null;
            if (mode.SelectedIndex == 0) return new[] { "--output", root, "--dataset", "credit", "--uncrawled" };
            if (mode.SelectedIndex == 1) return new[] { "--output", root, "--dataset", "credit", "--all" };
            if (mode.SelectedIndex == 2) return new[] { "--output", root, "--dataset", "credit", "--only", province.SelectedItem.ToString() };
            if (mode.SelectedIndex == 3) return new[] { "--output", root, "--dataset", "borrow", "--uncrawled" };
            if (mode.SelectedIndex == 4) return new[] { "--output", root, "--dataset", "borrow", "--all" };
            return new[] { "--output", root, "--dataset", "borrow", "--only", province.SelectedItem.ToString() };
        }
    }
}
