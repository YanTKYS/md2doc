using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Markdig;
using Markdig.Syntax;
using Markdig.Syntax.Inlines;

using MdBlock = Markdig.Syntax.Block;
using MdTable = Markdig.Extensions.Tables.Table;
using MdTableRow = Markdig.Extensions.Tables.TableRow;
using MdTableCell = Markdig.Extensions.Tables.TableCell;

namespace Md2Doc.Core;

/// <summary>
/// Markdig + Open XML SDK による Markdown → docx 変換クラス（v0.5.2 で本実装候補化、
/// v0.5.7 で Md2Doc.Core プロジェクトへ切り出し）。
/// Microsoft Word 不要・WinForms 非依存。WinForms 本体・テスト・将来の他フロントエンドから
/// 共通の API として利用する。
/// </summary>
public static class OpenXmlConverter
{
    private static readonly Regex PageBreakPattern = new(
        @"^(<!--\s*pagebreak\s*-->|---pagebreak---)$",
        RegexOptions.Compiled | RegexOptions.IgnoreCase);

    private const int BulletNumId = 1;        // numId=1: 箇条書き（文書全体で共有）
    private const int BulletAbstractId = 0;   // abstractNumId=0: 箇条書きの雛形
    private const int OrderedAbstractId = 1;  // abstractNumId=1: 順序付きリストの雛形
    private const int MaxListLevel = 2;       // リストの最大階層（0 起点なので 3 階層）

    private static readonly string[] BulletChars = ["•", "○", "・"];

    private const string CodeFontName = "Courier New";

    // 表の既定幅（twips）。A4 縦・標準余白時の本文幅に相当する。
    private const int TableWidthTwips = 9360;

    // ────────────────────────────────────────────────────────────────────
    // Public entry point（WordInteropConverter と同一シグネチャ）
    // ────────────────────────────────────────────────────────────────────

    public static void ConvertToDocx(
        string markdown, string outputPath,
        string bodyFontName, double bodyFontSize,
        bool numberHeadings,
        string? headerText, int headerAlignment,
        bool addPageNumbers, int footerAlignment,
        IProgress<int>? progress = null)
    {
        var pipeline = new MarkdownPipelineBuilder().UseAdvancedExtensions().Build();
        var mdDoc = Markdown.Parse(markdown, pipeline);
        progress?.Report(10);

        // 変換途中で失敗しても既存の出力ファイルを壊さないよう、
        // 一時ファイルへ書き出してから出力先へ移動する。
        var tempPath = outputPath + ".tmp";
        try
        {
            WriteDocument(tempPath, mdDoc,
                bodyFontName, bodyFontSize, numberHeadings,
                headerText, headerAlignment, addPageNumbers, footerAlignment, progress);
            File.Move(tempPath, outputPath, overwrite: true);
        }
        catch
        {
            TryDeleteTempFile(tempPath);
            throw;
        }

        progress?.Report(95);
    }

    private static void WriteDocument(
        string path, MarkdownDocument mdDoc,
        string bodyFontName, double bodyFontSize,
        bool numberHeadings,
        string? headerText, int headerAlignment,
        bool addPageNumbers, int footerAlignment,
        IProgress<int>? progress)
    {
        using var wordDoc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);

        var mainPart = wordDoc.AddMainDocumentPart();
        var body = new Body();
        mainPart.Document = new Document(body);

        AddStyleDefinitions(mainPart);
        var numberingPart = AddNumberingDefinitions(mainPart);
        progress?.Report(20);

        var ctx = new Ctx(bodyFontName, bodyFontSize, numberHeadings, numberingPart);
        int total = Math.Max(mdDoc.Count, 1);
        int i = 0;
        foreach (var block in mdDoc)
        {
            AppendBlock(body, block, ctx);
            progress?.Report(20 + (++i) * 65 / total);
        }

        // OOXML: Body の最終要素は SectionProperties の直前に Paragraph が必要
        if (body.LastChild is not Paragraph)
            body.Append(new Paragraph());

        AppendSectionProperties(mainPart, body,
            headerText, headerAlignment, addPageNumbers, footerAlignment,
            bodyFontName, bodyFontSize);

        mainPart.Document.Save();
    }

    private static void AppendSectionProperties(
        MainDocumentPart mainPart, Body body,
        string? headerText, int headerAlignment,
        bool addPageNumbers, int footerAlignment,
        string fontName, double fontSize)
    {
        if (string.IsNullOrEmpty(headerText) && !addPageNumbers) return;

        var sectPr = new SectionProperties();

        if (!string.IsNullOrEmpty(headerText))
        {
            var hp = mainPart.AddNewPart<HeaderPart>();
            hp.Header = BuildHeader(headerText, headerAlignment, fontName, fontSize);
            hp.Header.Save();
            sectPr.Append(new HeaderReference
            {
                Type = HeaderFooterValues.Default,
                Id = mainPart.GetIdOfPart(hp),
            });
        }

        if (addPageNumbers)
        {
            var fp = mainPart.AddNewPart<FooterPart>();
            fp.Footer = BuildFooter(footerAlignment, fontName, fontSize);
            fp.Footer.Save();
            sectPr.Append(new FooterReference
            {
                Type = HeaderFooterValues.Default,
                Id = mainPart.GetIdOfPart(fp),
            });
        }

        body.Append(sectPr);
    }

    private static void TryDeleteTempFile(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
        }
        catch
        {
            // 一時ファイルの削除失敗は利用者へ通知すべき事象ではない
        }
    }

    // ────────────────────────────────────────────────────────────────────
    // 変換コンテキスト（1 変換処理あたりの可変状態）
    // ────────────────────────────────────────────────────────────────────

    private sealed class Ctx
    {
        public string FontName { get; }
        public double FontSize { get; }
        public bool NumberHeadings { get; }
        public int[] HeadingCounters { get; } = new int[3];
        public NumberingDefinitionsPart NumberingPart { get; }
        // numId=1 → 箇条書き固定, numId=2以降 → 順序付きリストごとに割り当て
        public int NextOrderedNumId { get; set; } = 2;

        public Ctx(string fontName, double fontSize, bool numberHeadings,
            NumberingDefinitionsPart numberingPart)
        {
            FontName = fontName;
            FontSize = fontSize;
            NumberHeadings = numberHeadings;
            NumberingPart = numberingPart;
        }
    }

    // ────────────────────────────────────────────────────────────────────
    // スタイル・ナンバリング定義
    // ────────────────────────────────────────────────────────────────────

    private static void AddStyleDefinitions(MainDocumentPart mainPart)
    {
        var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
        var styles = new Styles();

        var normal = new Style { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true };
        normal.Append(new StyleName { Val = "Normal" });
        styles.Append(normal);

        (int level, int halfPt, string name)[] headings =
        [
            (1, 32, "heading 1"),  // 16pt
            (2, 28, "heading 2"),  // 14pt
            (3, 24, "heading 3"),  // 12pt
        ];
        foreach (var (level, halfPt, name) in headings)
        {
            var style = new Style { Type = StyleValues.Paragraph, StyleId = $"Heading{level}" };
            style.Append(new StyleName { Val = name });
            style.Append(new BasedOn { Val = "Normal" });
            var srp = new StyleRunProperties();
            srp.Append(new Bold());
            srp.Append(new FontSize { Val = halfPt.ToString() });
            srp.Append(new FontSizeComplexScript { Val = halfPt.ToString() });
            style.Append(srp);
            styles.Append(style);
        }

        stylesPart.Styles = styles;
    }

    private static NumberingDefinitionsPart AddNumberingDefinitions(MainDocumentPart mainPart)
    {
        var part = mainPart.AddNewPart<NumberingDefinitionsPart>();
        var numbering = new Numbering();

        // AbstractNum は Num より前に置く必要がある（OOXML のスキーマ順）
        numbering.Append(CreateAbstractNum(BulletAbstractId, ordered: false));
        numbering.Append(CreateAbstractNum(OrderedAbstractId, ordered: true));

        // numId=1: 箇条書きインスタンス（番号を振らないため文書全体で共有できる）
        var numBullet = new NumberingInstance { NumberID = BulletNumId };
        numBullet.Append(new AbstractNumId { Val = BulletAbstractId });
        numbering.Append(numBullet);

        part.Numbering = numbering;
        return part;
    }

    private static AbstractNum CreateAbstractNum(int abstractId, bool ordered)
    {
        var abs = new AbstractNum { AbstractNumberId = abstractId };
        abs.Append(new MultiLevelType { Val = MultiLevelValues.Multilevel });
        for (int level = 0; level <= MaxListLevel; level++)
            abs.Append(CreateNumberingLevel(level, ordered));
        return abs;
    }

    private static Level CreateNumberingLevel(int level, bool ordered)
    {
        var lvl = new Level { LevelIndex = level };
        lvl.Append(new StartNumberingValue { Val = 1 });
        lvl.Append(new NumberingFormat
        {
            Val = ordered ? NumberFormatValues.Decimal : NumberFormatValues.Bullet,
        });
        // 順序付きリストは自階層のカウンタのみ表示する（例: 第2階層 → "%2."）
        lvl.Append(new LevelText { Val = ordered ? $"%{level + 1}." : BulletChars[level] });
        lvl.Append(new LevelJustification { Val = LevelJustificationValues.Left });
        // 階層ごとに 360twips（0.25インチ）ずつ字下げする
        lvl.Append(new PreviousParagraphProperties(
            new Indentation { Left = (360 * (level + 2)).ToString(), Hanging = "360" }));
        return lvl;
    }

    // 順序付きリストが複数ある場合に番号がリセットされるよう、
    // ListBlock ごとに新しい NumberingInstance を生成して追加する。
    private static int AddOrderedListInstance(Ctx ctx)
    {
        int numId = ctx.NextOrderedNumId++;
        var num = new NumberingInstance { NumberID = numId };
        num.Append(new AbstractNumId { Val = OrderedAbstractId });
        for (int level = 0; level <= MaxListLevel; level++)
        {
            var lvlOverride = new LevelOverride { LevelIndex = level };
            lvlOverride.Append(new StartOverrideNumberingValue { Val = 1 });
            num.Append(lvlOverride);
        }
        ctx.NumberingPart.Numbering.Append(num);
        return numId;
    }

    // ────────────────────────────────────────────────────────────────────
    // ヘッダー・フッタービルダー
    // ────────────────────────────────────────────────────────────────────

    private static Header BuildHeader(string text, int alignment, string fontName, double fontSize)
    {
        var header = new Header();
        var para = new Paragraph();
        para.Append(new ParagraphProperties(new Justification { Val = ToJustification(alignment) }));
        para.Append(MakeRun(text, fontName, fontSize));
        header.Append(para);
        return header;
    }

    private static Footer BuildFooter(int alignment, string fontName, double fontSize)
    {
        var footer = new Footer();
        var para = new Paragraph();
        para.Append(new ParagraphProperties(new Justification { Val = ToJustification(alignment) }));

        // ページ番号フィールド: BEGIN — instrText " PAGE " — END
        var rp = MakeRunProperties(fontName, fontSize, bold: false, italic: false, code: false);
        var runBegin = new Run();
        runBegin.Append((RunProperties)rp.CloneNode(true));
        runBegin.Append(new FieldChar { FieldCharType = FieldCharValues.Begin });

        var runInstr = new Run();
        runInstr.Append((RunProperties)rp.CloneNode(true));
        var instrText = new FieldCode(" PAGE ") { Space = SpaceProcessingModeValues.Preserve };
        runInstr.Append(instrText);

        var runEnd = new Run();
        runEnd.Append((RunProperties)rp.CloneNode(true));
        runEnd.Append(new FieldChar { FieldCharType = FieldCharValues.End });

        para.Append(runBegin, runInstr, runEnd);
        footer.Append(para);
        return footer;
    }

    private static JustificationValues ToJustification(int alignment) => alignment switch
    {
        1 => JustificationValues.Center,
        2 => JustificationValues.Right,
        _ => JustificationValues.Left,
    };

    // ────────────────────────────────────────────────────────────────────
    // ブロックの変換ディスパッチ
    // ────────────────────────────────────────────────────────────────────

    private static void AppendBlock(Body body, MdBlock block, Ctx ctx)
    {
        switch (block)
        {
            case HeadingBlock h:
                body.Append(RenderHeading(h, ctx));
                break;

            case ParagraphBlock p:
                if (PageBreakPattern.IsMatch(ExtractText(p.Inline).Trim()))
                    body.Append(RenderPageBreak());
                else
                    body.Append(RenderBodyParagraph(p.Inline, ctx));
                break;

            case ListBlock list:
                RenderList(body, list, ctx);
                break;

            case MdTable table:
                body.Append(RenderTable(table, ctx));
                break;

            case CodeBlock code:
                RenderCodeBlock(body, code, ctx);
                break;

            case HtmlBlock html:
                // <!-- pagebreak --> はブロックコメントとして HtmlBlock に分類される
                if (PageBreakPattern.IsMatch(html.Lines.ToString().Trim()))
                    body.Append(RenderPageBreak());
                break;

            case ThematicBreakBlock:
                body.Append(RenderHorizontalRule());
                break;
        }
    }

    // ────────────────────────────────────────────────────────────────────
    // 各要素のレンダリング
    // ────────────────────────────────────────────────────────────────────

    private static Paragraph RenderHeading(HeadingBlock h, Ctx ctx)
    {
        var styleLevel = Math.Min(h.Level, 3);
        var para = new Paragraph();
        para.Append(new ParagraphProperties(new ParagraphStyleId { Val = $"Heading{styleLevel}" }));

        // 見出し番号は H1〜H3 のみ付与。H4 以上は番号カウンタを破壊しないよう
        // 番号付与とカウンタ更新の両方をスキップする（スタイルは H3 として描画される）。
        if (ctx.NumberHeadings && h.Level <= 3)
        {
            ctx.HeadingCounters[styleLevel - 1]++;
            for (int j = styleLevel; j < 3; j++) ctx.HeadingCounters[j] = 0;
            var prefix = styleLevel switch
            {
                1 => $"{ctx.HeadingCounters[0]}. ",
                2 => $"{ctx.HeadingCounters[0]}.{ctx.HeadingCounters[1]} ",
                _ => $"{ctx.HeadingCounters[0]}.{ctx.HeadingCounters[1]}.{ctx.HeadingCounters[2]} ",
            };
            para.Append(MakeRun(prefix, ctx.FontName, fontSize: null));
        }

        // 見出し本文のインライン書式を反映（太字・斜体等）。
        // フォントサイズは見出しスタイル側の固定値を使うため指定しない。
        AppendInlineRuns(para, h.Inline, ctx.FontName, fontSize: null);
        return para;
    }

    private static Paragraph RenderBodyParagraph(ContainerInline? inline, Ctx ctx)
    {
        var para = new Paragraph();
        AppendInlineRuns(para, inline, ctx.FontName, ctx.FontSize);
        return para;
    }

    private static void RenderList(Body body, ListBlock list, Ctx ctx, int level = 0)
    {
        int numId = list.IsOrdered ? AddOrderedListInstance(ctx) : BulletNumId;

        foreach (var item in list.OfType<ListItemBlock>())
        {
            bool isItemHead = true;
            foreach (var child in item)
            {
                // 入れ子リストは 1 段深い階層として再帰的に出力する
                if (child is ListBlock nested)
                {
                    RenderList(body, nested, ctx, Math.Min(level + 1, MaxListLevel));
                    continue;
                }

                if (child is not LeafBlock leaf) continue;

                // Markdig は空行なしの後続行をリスト項目内へ lazy continuation として取り込む。
                // 改行位置で段落を分割し、最初の段落のみをリスト項目、
                // 後続の段落は独立した本文段落として出力する。
                foreach (var para in BuildParagraphs(leaf.Inline, ctx, splitOnLineBreak: true))
                {
                    if (isItemHead)
                    {
                        para.PrependChild(new ParagraphProperties(
                            new NumberingProperties(
                                new NumberingLevelReference { Val = level },
                                new NumberingId { Val = numId })));
                        isItemHead = false;
                    }
                    body.Append(para);
                }
            }
        }
    }

    // コードブロック（``` 囲み・4 スペースインデント）を行ごとの等幅段落として出力する
    private static void RenderCodeBlock(Body body, CodeBlock code, Ctx ctx)
    {
        var text = code.Lines.ToString().TrimEnd('\n');
        foreach (var line in text.Split('\n'))
        {
            var para = new Paragraph();
            para.Append(MakeRun(line, ctx.FontName, ctx.FontSize, code: true));
            body.Append(para);
        }
    }

    private static Table RenderTable(MdTable mdTable, Ctx ctx)
    {
        var rows = mdTable.OfType<MdTableRow>().ToList();
        // 列数が行ごとに異なる Markdown でもセルが欠けないよう、最大列数に合わせる
        int maxCells = rows.Count == 0 ? 0 : rows.Max(r => r.OfType<MdTableCell>().Count());
        int columnCount = Math.Max(maxCells, 1); // 0 列だと列幅計算で 0 除算になるため下限 1

        var table = new Table();
        table.Append(new TableProperties(
            new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 4 },
                new BottomBorder { Val = BorderValues.Single, Size = 4 },
                new LeftBorder { Val = BorderValues.Single, Size = 4 },
                new RightBorder { Val = BorderValues.Single, Size = 4 },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 4 })));

        // OOXML では w:tblGrid が必須。無いと Word が「読み取れない内容」と判定することがある。
        var grid = new TableGrid();
        for (int i = 0; i < columnCount; i++)
            grid.Append(new GridColumn { Width = (TableWidthTwips / columnCount).ToString() });
        table.Append(grid);

        foreach (var row in rows)
        {
            var cells = row.OfType<MdTableCell>().ToList();
            var tr = new TableRow();
            for (int i = 0; i < columnCount; i++)
            {
                var para = new Paragraph();
                if (i < cells.Count)
                {
                    var cellInline = cells[i].OfType<LeafBlock>().FirstOrDefault()?.Inline;
                    AppendInlineRuns(para, cellInline, ctx.FontName, ctx.FontSize, bold: row.IsHeader);
                }
                tr.Append(new TableCell(para));
            }
            table.Append(tr);
        }
        return table;
    }

    private static Paragraph RenderHorizontalRule()
    {
        var para = new Paragraph();
        var pProps = new ParagraphProperties();
        var borders = new ParagraphBorders();
        borders.Append(new BottomBorder { Val = BorderValues.Single, Size = 6, Space = 1, Color = "000000" });
        pProps.Append(borders);
        para.Append(pProps);
        // Run なし段落は一部のリーダー（LibreOffice 等）で罫線が描画されないため空 Run を追加する
        para.Append(new Run());
        return para;
    }

    private static Paragraph RenderPageBreak()
    {
        var para = new Paragraph();
        para.Append(new Run(new Break { Type = BreakValues.Page }));
        return para;
    }

    // ────────────────────────────────────────────────────────────────────
    // インラインレンダリング（インライン書式対応）
    // ────────────────────────────────────────────────────────────────────

    // インライン書式を保持したまま段落を組み立てる。
    // splitOnLineBreak = true の場合、改行位置で段落を分割する（リスト項目用）。
    private static List<Paragraph> BuildParagraphs(
        ContainerInline? inline, Ctx ctx, bool splitOnLineBreak)
    {
        var paragraphs = new List<Paragraph> { new() };
        AppendInlineRuns(paragraphs, inline, ctx.FontName, ctx.FontSize, splitOnLineBreak);
        return paragraphs;
    }

    private static void AppendInlineRuns(
        Paragraph para, ContainerInline? container,
        string fontName, double? fontSize, bool bold = false)
        => AppendInlineRuns([para], container, fontName, fontSize, splitOnLineBreak: false, bold);

    // Markdig の ContainerInline を走査し、書式を保持した Run を最後の段落へ追加する。
    // bold / italic は親 EmphasisInline から継承される。
    private static void AppendInlineRuns(
        List<Paragraph> paragraphs, ContainerInline? container,
        string fontName, double? fontSize, bool splitOnLineBreak,
        bool bold = false, bool italic = false)
    {
        if (container is null) return;
        foreach (var inline in container)
        {
            var para = paragraphs[^1];
            switch (inline)
            {
                case LiteralInline lit:
                    para.Append(MakeRun(lit.Content.ToString(), fontName, fontSize, bold, italic));
                    break;

                case CodeInline codeInline:
                    // インラインコードは等幅フォント + bold/italic をリセット
                    para.Append(MakeRun(codeInline.Content, fontName, fontSize, code: true));
                    break;

                case LineBreakInline when splitOnLineBreak:
                    paragraphs.Add(new Paragraph());
                    break;

                case LineBreakInline:
                    // 硬改行（`  \n` や HardlineBreaks 設定）→ ソフトリターン
                    para.Append(new Run(new Break()));
                    break;

                case HtmlInline html when html.Tag.StartsWith("<br", StringComparison.OrdinalIgnoreCase):
                    // <br> / <br/> タグ → ソフトリターン
                    para.Append(new Run(new Break()));
                    break;

                case EmphasisInline em:
                    // DelimiterCount >= 2 → 太字, == 1 → 斜体（** / __ / * / _）
                    AppendInlineRuns(paragraphs, em, fontName, fontSize, splitOnLineBreak,
                        bold: bold || em.DelimiterCount >= 2,
                        italic: italic || em.DelimiterCount == 1);
                    break;

                case ContainerInline ci:
                    AppendInlineRuns(paragraphs, ci, fontName, fontSize, splitOnLineBreak, bold, italic);
                    break;
            }
        }
    }

    // ────────────────────────────────────────────────────────────────────
    // Run / RunProperties ヘルパー
    // ────────────────────────────────────────────────────────────────────

    private static Run MakeRun(
        string text, string fontName, double? fontSize,
        bool bold = false, bool italic = false, bool code = false)
    {
        var run = new Run();
        run.Append(MakeRunProperties(fontName, fontSize, bold, italic, code));
        if (text.Length > 0)
            run.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
        return run;
    }

    private static RunProperties MakeRunProperties(
        string fontName, double? fontSize,
        bool bold, bool italic, bool code)
    {
        string actualFont = code ? CodeFontName : fontName;
        var rp = new RunProperties();
        rp.Append(new RunFonts
        {
            Ascii = actualFont,
            HighAnsi = actualFont,
            EastAsia = fontName,   // 東アジア文字は常に指定フォントを適用
            ComplexScript = actualFont,
        });
        if (fontSize is double sz)
        {
            // half-point 単位。0.5pt 刻みの指定を切り捨てないよう四捨五入する。
            var halfPt = ((int)Math.Round(sz * 2)).ToString();
            rp.Append(new FontSize { Val = halfPt });
            rp.Append(new FontSizeComplexScript { Val = halfPt });
        }
        if (bold) rp.Append(new Bold());
        if (italic) rp.Append(new Italic());
        return rp;
    }

    // ────────────────────────────────────────────────────────────────────
    // テキスト抽出（改ページ判定専用）
    // ────────────────────────────────────────────────────────────────────

    // プレーンテキストのみを再帰抽出する。インライン書式情報は失われるため、
    // 改ページパターンの判定にのみ使用する。
    private static string ExtractText(ContainerInline? container)
    {
        if (container is null) return "";
        var sb = new StringBuilder();
        foreach (var inline in container)
        {
            switch (inline)
            {
                case LiteralInline lit: sb.Append(lit.Content.ToString()); break;
                case CodeInline code: sb.Append(code.Content); break;
                case LineBreakInline: sb.Append('\n'); break;
                case ContainerInline ci: sb.Append(ExtractText(ci)); break;
            }
        }
        return sb.ToString();
    }
}
