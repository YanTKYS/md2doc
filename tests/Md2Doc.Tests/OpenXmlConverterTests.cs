using Md2Doc.Core;
using Xunit;

namespace Md2Doc.Tests;

/// <summary>
/// OpenXmlConverter（Markdig + Open XML SDK）のテスト。
/// Microsoft Word 不要 — すべての環境で実行可能。
/// DocxInspector を共用し、WordInteropConverter テストと同一観点で検証する。
/// </summary>
public class OpenXmlConverterTests : IDisposable
{
    private readonly List<string> _tempFiles = [];

    private string TempDocx()
    {
        var path = Path.Combine(Path.GetTempPath(), $"md2doc_openxml_{Guid.NewGuid():N}.docx");
        _tempFiles.Add(path);
        return path;
    }

    public void Dispose()
    {
        foreach (var f in _tempFiles)
            try { if (File.Exists(f)) File.Delete(f); } catch { }
    }

    private static void Convert(string markdown, string outputPath, bool numberHeadings = false) =>
        OpenXmlConverter.ConvertToDocx(
            markdown, outputPath,
            bodyFontName: "MS Gothic", bodyFontSize: 11.0,
            numberHeadings: numberHeadings,
            headerText: null, headerAlignment: 0,
            addPageNumbers: false, footerAlignment: 1);

    // ──────────────────────────────────────────────────────────────────
    // 要素別テスト（v0.5.1 から継続）
    // ──────────────────────────────────────────────────────────────────

    [Fact]
    public void Headings_H1ToH3_AllPresent()
    {
        const string md = "# H1見出し\n## H2見出し\n### H3見出し";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, ["H1見出し", "H2見出し", "H3見出し"]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void Paragraph_JapaneseText_Preserved()
    {
        const string md = "日本語のテキストが正しく出力される";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        Assert.Contains(paras, p => p.Contains("日本語のテキストが正しく出力される"));
    }

    [Fact]
    public void BulletList_AllItemsPresent()
    {
        const string md = "- 項目1\n- 項目2\n- 項目3\n- 項目4";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, ["項目1", "項目2", "項目3", "項目4"]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void OrderedList_AllItemsPresent()
    {
        const string md = "1. 手順1\n2. 手順2\n3. 手順3";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, ["手順1", "手順2", "手順3"]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void OrderedList_MultipleListsNumberIndependently()
    {
        const string md = "1. A-1\n2. A-2\n\n1. B-1\n2. B-2";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, ["A-1", "A-2", "B-1", "B-2"]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void Table_HeaderAndDataCellsPresent()
    {
        const string md = "| 名前 | 値 |\n|---|---|\n| Alpha | 100 |\n| Beta | 200 |";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        Assert.Contains(paras, p => p.Contains("名前"));
        Assert.Contains(paras, p => p.Contains("値"));
        Assert.Contains(paras, p => p.Contains("Alpha"));
        Assert.Contains(paras, p => p.Contains("100"));
        Assert.Contains(paras, p => p.Contains("Beta"));
        Assert.Contains(paras, p => p.Contains("200"));
    }

    [Fact]
    public void PageBreak_HtmlComment_BothSidesPreserved()
    {
        const string md = "前の段落\n<!-- pagebreak -->\n後の段落";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, ["前の段落", "後の段落"]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void PageBreak_DashSyntax_BothSidesPreserved()
    {
        const string md = "前の段落\n\n---pagebreak---\n\n後の段落";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, ["前の段落", "後の段落"]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void Headings_NumberingEnabled_PrefixAdded()
    {
        const string md = "# 章\n## 節\n### 項";
        var path = TempDocx();
        Convert(md, path, numberHeadings: true);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        Assert.Contains(paras, p => p.Contains("1.") && p.Contains("章"));
        Assert.Contains(paras, p => p.Contains("1.1") && p.Contains("節"));
        Assert.Contains(paras, p => p.Contains("1.1.1") && p.Contains("項"));
    }

    // ──────────────────────────────────────────────────────────────────
    // v0.5.2 新機能テスト
    // ──────────────────────────────────────────────────────────────────

    [Fact]
    public void Header_TextPresent()
    {
        const string md = "段落テキスト";
        var path = TempDocx();
        OpenXmlConverter.ConvertToDocx(md, path,
            bodyFontName: "MS Gothic", bodyFontSize: 11.0,
            numberHeadings: false,
            headerText: "ヘッダーテキスト", headerAlignment: 1,
            addPageNumbers: false, footerAlignment: 1);

        var headerTexts = DocxInspector.ExtractHeaderTexts(path);
        Assert.Contains(headerTexts, t => t.Contains("ヘッダーテキスト"));
    }

    [Fact]
    public void Footer_PageNumber_Present()
    {
        const string md = "段落テキスト";
        var path = TempDocx();
        OpenXmlConverter.ConvertToDocx(md, path,
            bodyFontName: "MS Gothic", bodyFontSize: 11.0,
            numberHeadings: false,
            headerText: null, headerAlignment: 0,
            addPageNumbers: true, footerAlignment: 1);

        Assert.True(DocxInspector.FooterHasPageNumber(path));
    }

    [Fact]
    public void HorizontalRule_Present()
    {
        const string md = "前の段落\n\n---\n\n後の段落";
        var path = TempDocx();
        Convert(md, path);

        Assert.True(DocxInspector.DocumentHasHorizontalRule(path));
        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, ["前の段落", "後の段落"]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void InlineFormatting_Bold_Present()
    {
        const string md = "通常テキスト **太字テキスト** 通常テキスト";
        var path = TempDocx();
        Convert(md, path);

        Assert.True(DocxInspector.HasRunWithTextAndProperty(path, "太字テキスト", "b"),
            "太字テキストを含む Run に <w:b/> が存在しません。");
    }

    [Fact]
    public void InlineFormatting_Italic_Present()
    {
        const string md = "通常テキスト *斜体テキスト* 通常テキスト";
        var path = TempDocx();
        Convert(md, path);

        Assert.True(DocxInspector.HasRunWithTextAndProperty(path, "斜体テキスト", "i"),
            "斜体テキストを含む Run に <w:i/> が存在しません。");
    }

    [Fact]
    public void InlineFormatting_BoldAndItalicCombined()
    {
        const string md = "***太字斜体テキスト***";
        var path = TempDocx();
        Convert(md, path);

        Assert.True(DocxInspector.HasRunWithTextAndProperty(path, "太字斜体テキスト", "b"),
            "太字斜体テキストに <w:b/> が存在しません。");
        Assert.True(DocxInspector.HasRunWithTextAndProperty(path, "太字斜体テキスト", "i"),
            "太字斜体テキストに <w:i/> が存在しません。");
    }

    [Fact]
    public void InlineFormatting_InlineCode_UsesCodeFont()
    {
        const string md = "通常テキスト `コードテキスト` 通常テキスト";
        var path = TempDocx();
        Convert(md, path);

        Assert.True(DocxInspector.HasRunWithFont(path, "コードテキスト", "Courier New"),
            "インラインコードテキストが Courier New フォントで出力されていません。");
    }

    [Fact]
    public void SoftReturn_HardBreak_Preserved()
    {
        // Markdown の硬改行（行末に2スペース + 改行）→ w:br（ソフトリターン）
        const string md = "行1  \n行2";
        var path = TempDocx();
        Convert(md, path);

        Assert.True(DocxInspector.DocumentHasSoftReturn(path),
            "硬改行が w:br として出力されていません。");
        // 両テキストは同一段落内に存在する（段落分割ではなく行内改行）
        var paras = DocxInspector.ExtractParagraphTexts(path);
        Assert.Contains(paras, p => p.Contains("行1") && p.Contains("行2"));
    }

    [Fact]
    public void SoftReturn_BrTag_Preserved()
    {
        const string md = "行1<br>行2";
        var path = TempDocx();
        Convert(md, path);

        Assert.True(DocxInspector.DocumentHasSoftReturn(path),
            "<br> タグが w:br として出力されていません。");
        var paras = DocxInspector.ExtractParagraphTexts(path);
        Assert.Contains(paras, p => p.Contains("行1") && p.Contains("行2"));
    }

    // ──────────────────────────────────────────────────────────────────
    // 回帰テスト（WordInteropConverter テストと同一 Markdown・同一観点）
    // ──────────────────────────────────────────────────────────────────

    /// <summary>
    /// WordInteropConverter の Regression_AllTextPresentInOrder と同一 Markdown・同一観点。
    /// </summary>
    [Fact]
    public void Regression_AllTextPresentInOrder()
    {
        const string markdown = """
            # タイトル
            ## 起動方法
            - アプリを起動する
            - Markdownファイルを選択する
            本文1
            - 箇条書きA
            - 箇条書きB
            本文2
            """;

        var path = TempDocx();
        Convert(markdown, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        string[] expected = [
            "タイトル", "起動方法",
            "アプリを起動する", "Markdownファイルを選択する",
            "本文1", "箇条書きA", "箇条書きB", "本文2",
        ];
        var (ok, msg) = DocxInspector.VerifyOrder(paras, expected);
        Assert.True(ok, msg);
    }

    [Fact]
    public void Regression_NoBulletAlternatingLoss()
    {
        const string markdown = """
            ## 見出し
            - 1行目
            - 2行目
            - 3行目
            - 4行目
            """;

        var path = TempDocx();
        Convert(markdown, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, ["見出し", "1行目", "2行目", "3行目", "4行目"]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void Regression_OrderedAndUnorderedMixed()
    {
        const string markdown = """
            ## 起動方法
            - アプリを起動する
            - Markdownファイルを選択する

            ## 変換方法
            1. 出力先を確認する
            2. 変換実行を押す
            """;

        var path = TempDocx();
        Convert(markdown, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras, [
            "起動方法",
            "アプリを起動する", "Markdownファイルを選択する",
            "変換方法",
            "出力先を確認する", "変換実行を押す",
        ]);
        Assert.True(ok, msg);
    }

    [Fact]
    public void Regression_BulletsAroundTable()
    {
        const string markdown = """
            ## 表の前
            - 箇条書き1
            - 箇条書き2

            | A | B |
            |---|---|
            | 1 | 2 |

            - 表の後の箇条書き
            本文
            """;

        var path = TempDocx();
        Convert(markdown, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras,
            ["表の前", "箇条書き1", "箇条書き2", "表の後の箇条書き", "本文"]);
        Assert.True(ok, msg);
    }

    // ──────────────────────────────────────────────────────────────────
    // v0.7.2 バグ修正の回帰テスト
    // ──────────────────────────────────────────────────────────────────

    [Fact]
    public void CodeBlock_Fenced_LinesRenderedWithCodeFont()
    {
        const string md = "説明文\n\n```\ndotnet build\ndotnet test\n```\n\n後の段落";
        var path = TempDocx();
        Convert(md, path);

        var paras = DocxInspector.ExtractParagraphTexts(path);
        var (ok, msg) = DocxInspector.VerifyOrder(paras,
            ["説明文", "dotnet build", "dotnet test", "後の段落"]);
        Assert.True(ok, msg);
        Assert.True(DocxInspector.HasRunWithFont(path, "dotnet build", "Courier New"),
            "コードブロックが等幅フォントで出力されていません。");
    }

    [Fact]
    public void CodeBlock_Indented_LinesRendered()
    {
        const string md = "説明文\n\n    indented code\n\n後の段落";
        var path = TempDocx();
        Convert(md, path);

        Assert.Contains(DocxInspector.ExtractParagraphTexts(path), p => p.Contains("indented code"));
    }

    [Fact]
    public void NestedList_ItemsRenderedAsSeparateListParagraphs()
    {
        const string md = "- 親1\n  - 子A\n  - 子B\n- 親2";
        var path = TempDocx();
        Convert(md, path);

        (string, int)[] expected = [("親1", 0), ("子A", 1), ("子B", 1), ("親2", 0)];
        Assert.Equal(expected, DocxInspector.ExtractListParagraphs(path));
    }

    [Fact]
    public void NestedList_NumberingDefinesEveryLevel()
    {
        const string md = "1. 手順1\n   1. 詳細A\n2. 手順2";
        var path = TempDocx();
        Convert(md, path);

        // 箇条書き・順序付きの両方の雛形が同じ階層数を持つ
        Assert.All(DocxInspector.NumberingLevelCounts(path), count => Assert.Equal(3, count));
    }

    [Fact]
    public void ListItem_InlineFormatting_Preserved()
    {
        const string md = "- **重要** な項目\n- `md2doc.exe` を実行する";
        var path = TempDocx();
        Convert(md, path);

        Assert.True(DocxInspector.HasRunWithTextAndProperty(path, "重要", "b"),
            "リスト項目内の太字が反映されていません。");
        Assert.True(DocxInspector.HasRunWithFont(path, "md2doc.exe", "Courier New"),
            "リスト項目内のインラインコードが等幅フォントで出力されていません。");
    }

    [Fact]
    public void ListItem_LazyContinuation_BecomesBodyParagraph()
    {
        const string md = "- 箇条書きB\n本文2";
        var path = TempDocx();
        Convert(md, path);

        // リスト項目は1行目のみ。後続行は本文段落として出力される。
        (string, int)[] expectedItems = [("箇条書きB", 0)];
        Assert.Equal(expectedItems, DocxInspector.ExtractListParagraphs(path));
        Assert.Contains(DocxInspector.ExtractParagraphTexts(path), p => p == "本文2");
    }

    [Fact]
    public void Table_HasGridForEveryColumn()
    {
        const string md = "| A | B | C |\n|---|---|---|\n| 1 | 2 | 3 |";
        var path = TempDocx();
        Convert(md, path);

        var (gridColumns, rowCellCounts) = DocxInspector.InspectFirstTable(path);
        int[] expectedCells = [3, 3];
        Assert.Equal(3, gridColumns);
        Assert.Equal(expectedCells, rowCellCounts);
    }

    [Fact]
    public void Table_RowWithExtraCells_KeepsAllCells()
    {
        // 2行目のセル数がヘッダー行より多い
        const string md = "| A | B |\n|---|---|\n| 1 | 2 | 3 |";
        var path = TempDocx();
        Convert(md, path);

        var (gridColumns, rowCellCounts) = DocxInspector.InspectFirstTable(path);
        int[] expectedCells = [3, 3];
        Assert.Equal(3, gridColumns);
        Assert.Equal(expectedCells, rowCellCounts);
        Assert.Contains(DocxInspector.ExtractParagraphTexts(path), p => p.Contains("3"));
    }

    [Fact]
    public void FontSize_HalfPointValue_IsRounded()
    {
        // 11.3pt → 22.6 half-point。切り捨てると 22（11pt）となり指定より小さくなる。
        var path = TempDocx();
        OpenXmlConverter.ConvertToDocx(markdown: "本文テキスト", outputPath: path,
            bodyFontName: "MS Gothic", bodyFontSize: 11.3,
            numberHeadings: false,
            headerText: null, headerAlignment: 0,
            addPageNumbers: false, footerAlignment: 1);

        Assert.Contains("23", DocxInspector.ExtractFontSizes(path));
    }

    [Fact]
    public void Convert_LeavesNoTemporaryFileBehind()
    {
        var path = TempDocx();
        Convert("# 見出し\n本文", path);

        Assert.True(File.Exists(path));
        Assert.False(File.Exists(path + ".tmp"), "一時ファイルが残っています。");
    }

    [Fact]
    public void Convert_ExistingOutput_IsReplaced()
    {
        var path = TempDocx();
        File.WriteAllText(path, "古い内容");
        Convert("新しい本文", path);

        Assert.Contains(DocxInspector.ExtractParagraphTexts(path), p => p.Contains("新しい本文"));
    }
}
