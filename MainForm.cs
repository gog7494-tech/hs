using System.Text.Json;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Font = System.Drawing.Font;
using Control = System.Windows.Forms.Control;
using Color = System.Drawing.Color;

namespace SoulWriterDesktop;

public sealed class Episode
{
    public string Title { get; set; } = "1화";
    public string Body { get; set; } = "";
}

public sealed class MainForm : Form
{
    private readonly ListBox episodeList = new();
    private readonly RichTextBox editor = new();
    private readonly TextBox titleBox = new();
    private readonly Label status = new();
    private readonly List<Episode> episodes = new();
    private readonly string dataDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SoulWriterDesktop");
    private string DataFile => Path.Combine(dataDir, "manuscript.json");
    private int current = -1;
    private bool loading;

    public MainForm()
    {
        Text = "소설 집필 프로그램";
        Width = 1250; Height = 820; MinimumSize = new Size(900, 600);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("맑은 고딕", 10);
        BuildUi();
        LoadData();
        if (episodes.Count == 0) AddEpisode(); else SelectEpisode(0);
    }

    private void BuildUi()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2, Padding = new Padding(10) };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 245));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(root);

        var top = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, AutoScroll = true };
        var newBtn = MakeButton("새 회차", 100); newBtn.Click += (_, _) => AddEpisode();
        var saveBtn = MakeButton("저장", 80); saveBtn.Click += (_, _) => SaveCurrent();
        var exportBtn = MakeButton("현재 회차 DOCX", 145); exportBtn.Click += (_, _) => ExportCurrent();
        var allBtn = MakeButton("전체 회차 분할 저장", 170); allBtn.Click += (_, _) => ExportAll();
        var punctuationBtn = MakeButton("문장부호 정리", 120); punctuationBtn.Click += (_, _) => NormalizePunctuation();
        var proofBtn = MakeButton("기초 교정 검사", 120); proofBtn.Click += (_, _) => Proofread();
        top.Controls.AddRange(new Control[] { newBtn, saveBtn, exportBtn, allBtn, punctuationBtn, proofBtn });
        root.Controls.Add(top, 0, 0); root.SetColumnSpan(top, 2);

        var left = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 2 };
        left.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var listHeader = new Label { Text = "회차 목록", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font(Font, FontStyle.Bold) };
        episodeList.Dock = DockStyle.Fill; episodeList.IntegralHeight = false;
        episodeList.SelectedIndexChanged += (_, _) => { if (!loading && episodeList.SelectedIndex >= 0) SelectEpisode(episodeList.SelectedIndex); };
        left.Controls.Add(listHeader, 0, 0); left.Controls.Add(episodeList, 0, 1);
        root.Controls.Add(left, 0, 1);

        var right = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 3 };
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
        titleBox.Dock = DockStyle.Fill; titleBox.Font = new Font(Font.FontFamily, 12, FontStyle.Bold);
        titleBox.TextChanged += (_, _) => { if (!loading && current >= 0) { episodes[current].Title = titleBox.Text; RefreshEpisodeName(); SaveData(); } };
        editor.Dock = DockStyle.Fill; editor.Font = new Font("맑은 고딕", 12); editor.WordWrap = true; editor.AcceptsTab = true; editor.DetectUrls = false;
        editor.TextChanged += (_, _) => { if (!loading && current >= 0) { episodes[current].Body = editor.Text; UpdateStatus(); SaveData(); } };
        status.Dock = DockStyle.Fill; status.TextAlign = ContentAlignment.MiddleRight; status.ForeColor = Color.DimGray;
        right.Controls.Add(titleBox, 0, 0); right.Controls.Add(editor, 0, 1); right.Controls.Add(status, 0, 2);
        root.Controls.Add(right, 1, 1);
    }

    private Button MakeButton(string text, int width) => new() { Text = text, Width = width, Height = 34, Margin = new Padding(2, 4, 5, 4) };

    private void AddEpisode()
    {
        SaveCurrent();
        episodes.Add(new Episode { Title = $"{episodes.Count + 1}화" });
        current = -1;
        RefreshList();
        SelectEpisode(episodes.Count - 1);
        SaveData();
    }

    private void SelectEpisode(int index)
    {
        if (index < 0 || index >= episodes.Count) return;
        SaveCurrent();
        current = index; loading = true;
        titleBox.Text = episodes[index].Title; editor.Text = episodes[index].Body;
        episodeList.SelectedIndex = index;
        loading = false; UpdateStatus();
    }

    private void SaveCurrent()
    {
        if (current < 0 || current >= episodes.Count) return;
        episodes[current].Title = titleBox.Text; episodes[current].Body = editor.Text; SaveData();
    }

    private void RefreshList()
    {
        loading = true; episodeList.Items.Clear();
        foreach (var ep in episodes) episodeList.Items.Add(ep.Title);
        loading = false;
    }

    private void RefreshEpisodeName()
    {
        if (current < 0 || current >= episodeList.Items.Count) return;
        loading = true; episodeList.Items[current] = episodes[current].Title; loading = false;
    }

    private void UpdateStatus() => status.Text = $"글자 수: {editor.Text.Length:N0}자 · 자동 저장됨";

    private void SaveData()
    {
        try
        {
            Directory.CreateDirectory(dataDir);
            File.WriteAllText(DataFile, JsonSerializer.Serialize(episodes, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch (Exception ex) { status.Text = "저장 오류: " + ex.Message; }
    }

    private void LoadData()
    {
        try
        {
            if (File.Exists(DataFile))
            {
                var loaded = JsonSerializer.Deserialize<List<Episode>>(File.ReadAllText(DataFile));
                if (loaded != null) episodes.AddRange(loaded);
            }
        }
        catch { MessageBox.Show("이전 원고를 읽지 못했습니다. 새 원고로 시작합니다.", "불러오기 오류"); }
    }

    private void NormalizePunctuation()
    {
        string t = editor.Text;
        t = Regex.Replace(t, @"[ \t]+([,，。.!?！？…])", "$1");
        t = Regex.Replace(t, @"([,，。.!?！？]){2,}", "$1");
        t = Regex.Replace(t, @" {2,}", " ");
        editor.Text = t;
        MessageBox.Show("기본 문장부호와 중복 공백을 정리했습니다.\n의도적인 반복 표현은 자동 변경하지 않습니다.", "정리 완료");
    }

    private void Proofread()
    {
        var issues = new List<string>(); string t = editor.Text;
        if (Regex.IsMatch(t, @" {2,}")) issues.Add("연속된 공백이 있습니다.");
        if (Regex.IsMatch(t, @"[ \t]+[,.!?。！？]")) issues.Add("문장부호 앞에 불필요한 공백이 있습니다.");
        if (Regex.IsMatch(t, @"[,.!?。！？]{2,}")) issues.Add("문장부호가 연속으로 입력된 곳이 있습니다.");
        if (Regex.IsMatch(t, @"\n{4,}")) issues.Add("빈 줄이 지나치게 많은 곳이 있습니다.");
        if (issues.Count == 0) issues.Add("기초 규칙에서 발견된 항목이 없습니다.");
        MessageBox.Show(string.Join(Environment.NewLine, issues) + "\n\n※ 한국어 전문 맞춤법·문맥·띄어쓰기 교정 기능은 아닙니다.", "기초 교정 검사");
    }

    private void ExportCurrent()
    {
        SaveCurrent(); if (current < 0) return;
        using var dialog = new SaveFileDialog { Filter = "Word 문서 (*.docx)|*.docx", FileName = SafeName(episodes[current].Title) + ".docx" };
        if (dialog.ShowDialog() == DialogResult.OK)
        {
            try { WriteDocx(dialog.FileName, episodes[current]); MessageBox.Show("DOCX 저장이 완료되었습니다."); }
            catch (Exception ex) { MessageBox.Show("저장 실패: " + ex.Message); }
        }
    }

    private void ExportAll()
    {
        SaveCurrent();
        using var dialog = new FolderBrowserDialog { Description = "회차별 DOCX 파일을 저장할 폴더를 선택하세요." };
        if (dialog.ShowDialog() != DialogResult.OK) return;
        try
        {
            foreach (var ep in episodes) WriteDocx(Path.Combine(dialog.SelectedPath, SafeName(ep.Title) + ".docx"), ep);
            MessageBox.Show($"{episodes.Count}개 회차를 각각 DOCX로 저장했습니다.");
        }
        catch (Exception ex) { MessageBox.Show("저장 실패: " + ex.Message); }
    }

    private static string SafeName(string name)
    {
        foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
        return string.IsNullOrWhiteSpace(name) ? "회차" : name;
    }

    private static void WriteDocx(string path, Episode ep)
    {
        using var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var main = doc.AddMainDocumentPart(); var body = new Body();
        body.Append(new Paragraph(new Run(new Text(ep.Title) { Space = SpaceProcessingModeValues.Preserve })));
        foreach (var line in ep.Body.Replace("\r\n", "\n").Split('\n'))
            body.Append(new Paragraph(new Run(new Text(line) { Space = SpaceProcessingModeValues.Preserve })));
        main.Document = new Document(body); main.Document.Save();
    }

    protected override void OnFormClosing(FormClosingEventArgs e) { SaveCurrent(); base.OnFormClosing(e); }
}