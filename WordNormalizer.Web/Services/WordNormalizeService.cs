using System.Collections.Concurrent;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace WordNormalizer.Web.Services;

public sealed class WordNormalizeService
{
    private const string AutoFallbackFont = "仿宋";
    private const string DefaultNumberFont = "Times New Roman";
    private const string DefaultEnglishFont = "Times New Roman";
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Xml = "http://www.w3.org/XML/1998/namespace";

    private static readonly HashSet<char> PunctuationChars =
    [
        '，', '。', '！', '？', '；', '：', '、', '（', '）', '【', '】', '《', '》', '｛', '｝', '“', '”', '‘', '’', '—', '…',
        ',', '.', '!', '?', ';', ':', '(', ')', '[', ']', '{', '}', '<', '>', '"', '\'', '`', '~', '@', '#', '$', '%',
        '^', '&', '*', '_', '+', '-', '=', '|', '\\', '/'
    ];

    private static readonly HashSet<char> DoubleQuoteLike = ['"', '＂', '“', '”', '„', '‟', '〝', '〞'];
    private static readonly HashSet<char> SingleQuoteLike = ['\'', '＇', '‘', '’', '‚', '‛'];
    private static readonly Regex RemoveSpaceZhToEnOrNum = new(@"([\u4e00-\u9fff])([ \t\u00A0]+)([A-Za-z0-9])", RegexOptions.Compiled);
    private static readonly Regex RemoveSpaceZhOrEnToZh = new(@"([\u4e00-\u9fffA-Za-z])([ \t\u00A0]+)([\u4e00-\u9fff])", RegexOptions.Compiled);

    private readonly ConcurrentDictionary<string, NormalizeResultFile> _files = new();
    private readonly string _workRoot = Path.Combine(Path.GetTempPath(), "word-normalizer");
    private readonly TimeSpan _retention;

    public WordNormalizeService()
    {
        Directory.CreateDirectory(_workRoot);
        _retention = ResolveRetention();
    }

    public async Task<NormalizeResult> NormalizeAsync(
        Stream input,
        string originalFileName,
        NormalizeOptions options,
        CancellationToken ct)
    {
        CleanupExpiredFiles();

        var ext = Path.GetExtension(originalFileName).ToLowerInvariant();
        if (ext is not ".docx" and not ".doc" and not ".xlsx" and not ".xls")
        {
            throw new InvalidOperationException("仅支持 .doc/.docx/.xls/.xlsx 文件。");
        }

        var jobId = Guid.NewGuid().ToString("N");
        var jobDir = Path.Combine(_workRoot, jobId);
        Directory.CreateDirectory(jobDir);

        var sourceInput = Path.Combine(jobDir, $"source{ext}");
        await using (var fs = File.Create(sourceInput))
        {
            await input.CopyToAsync(fs, ct);
        }

        var counter = new Dictionary<string, int>(StringComparer.Ordinal);
        var topFonts = new List<(string Font, int Score)>();
        string? punctFont = options.PunctuationFont;
        var punctFontSource = "关闭";
        var englishFont = string.IsNullOrWhiteSpace(options.EnglishFont) ? DefaultEnglishFont : options.EnglishFont;
        var numberFont = string.IsNullOrWhiteSpace(options.NumberFont) ? DefaultNumberFont : options.NumberFont;
        string outputFileName;
        string outputPath;
        string contentType;

        if (ext is ".doc" or ".docx")
        {
            var sourceDocx = ext == ".doc" ? await ConvertDocToDocxAsync(sourceInput, jobDir, ct) : sourceInput;
            outputFileName = Path.GetFileNameWithoutExtension(originalFileName) + "_统一处理.docx";
            outputPath = Path.Combine(jobDir, outputFileName);
            File.Copy(sourceDocx, outputPath, overwrite: true);
            contentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

            using var zip = ZipFile.Open(outputPath, ZipArchiveMode.Update);
            var documentXml = GetEntryText(zip, "word/document.xml");
            if (documentXml is null)
            {
                throw new InvalidOperationException("文档结构异常：缺少 word/document.xml。");
            }

            if (!string.IsNullOrWhiteSpace(punctFont))
            {
                if (punctFont.Equals("auto", StringComparison.OrdinalIgnoreCase))
                {
                    var (detected, detectedTopFonts) = DetectBodyFont(documentXml);
                    topFonts = detectedTopFonts;
                    if (!string.IsNullOrWhiteSpace(detected))
                    {
                        punctFont = detected;
                        punctFontSource = "自动识别";
                    }
                    else
                    {
                        punctFont = AutoFallbackFont;
                        punctFontSource = $"自动识别失败，回退为 {AutoFallbackFont}";
                    }
                }
                else
                {
                    punctFontSource = "手动指定";
                }
            }

            var quoteState = new QuoteState();
            foreach (var entryName in GetTargetEntries(zip).ToList())
            {
                var xml = GetEntryText(zip, entryName);
                if (xml is null)
                {
                    continue;
                }

                var normalized = NormalizePart(
                    xml,
                    options.ReplaceEnglishPunctuation,
                    punctFont,
                    numberFont,
                    englishFont,
                    quoteState,
                    counter);

                SetEntryText(zip, entryName, normalized);
            }
        }
        else
        {
            var sourceXlsx = ext == ".xls" ? await ConvertXlsToXlsxAsync(sourceInput, jobDir, ct) : sourceInput;
            outputFileName = Path.GetFileNameWithoutExtension(originalFileName) + "_统一处理.xlsx";
            outputPath = Path.Combine(jobDir, outputFileName);
            File.Copy(sourceXlsx, outputPath, overwrite: true);
            contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
            punctFont = null;
            punctFontSource = "Excel 模式仅改字体，不改文本内容";

            using var zip = ZipFile.Open(outputPath, ZipArchiveMode.Update);
            ApplyExcelRichTextFonts(
                zip,
                numberFont,
                englishFont,
                counter);

            ApplyExcelFontStyles(
                zip,
                numberFont,
                englishFont,
                counter);
        }

        var logText = BuildLog(
            originalFileName,
            outputFileName,
            options.ReplaceEnglishPunctuation,
            punctFont,
            punctFontSource,
            options.NumberFont,
            options.EnglishFont,
            counter,
            topFonts);

        var logPath = Path.Combine(jobDir, Path.GetFileNameWithoutExtension(outputFileName) + "_日志.txt");
        await File.WriteAllTextAsync(logPath, logText, Encoding.UTF8, ct);

        _files[jobId] = new NormalizeResultFile
        {
            Id = jobId,
            OutputPath = outputPath,
            OutputFileName = outputFileName,
            ContentType = contentType,
            CreatedUtc = DateTimeOffset.UtcNow
        };

        return new NormalizeResult
        {
            Id = jobId,
            OutputFileName = outputFileName,
            OutputPath = outputPath,
            Log = logText
        };
    }

    public NormalizeResultFile? GetResultFile(string id)
    {
        CleanupExpiredFiles();
        return _files.TryGetValue(id, out var file) ? file : null;
    }

    private static IEnumerable<string> GetTargetEntries(ZipArchive zip)
    {
        foreach (var entry in zip.Entries)
        {
            var name = entry.FullName.Replace('\\', '/');
            if (name == "word/document.xml" ||
                name.StartsWith("word/header", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
                name.StartsWith("word/footer", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
                name is "word/footnotes.xml" or "word/endnotes.xml")
            {
                yield return name;
            }
        }
    }

    private static IEnumerable<string> GetSpreadsheetTargetEntries(ZipArchive zip)
    {
        foreach (var entry in zip.Entries)
        {
            var name = entry.FullName.Replace('\\', '/');
            if (name == "xl/sharedStrings.xml" ||
                name.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            {
                yield return name;
            }
        }
    }

    private static string NormalizePart(
        string xml,
        bool replaceEnglishPunctuation,
        string? punctFont,
        string? numberFont,
        string? englishFont,
        QuoteState quoteState,
        Dictionary<string, int> counter)
    {
        var doc = XDocument.Parse(xml, LoadOptions.PreserveWhitespace);
        foreach (var p in doc.Descendants(W + "p"))
        {
            NormalizeParagraph(p, quoteState, replaceEnglishPunctuation, punctFont, numberFont, englishFont, counter);
        }
        return doc.ToString(SaveOptions.DisableFormatting);
    }

    private static string NormalizeSpreadsheetPart(
        string xml,
        bool replaceEnglishPunctuation,
        Dictionary<string, int> counter)
    {
        var doc = XDocument.Parse(xml, LoadOptions.PreserveWhitespace);
        foreach (var t in doc.Descendants(S + "t"))
        {
            var original = t.Value;
            if (string.IsNullOrEmpty(original))
            {
                continue;
            }

            var localQuoteState = new QuoteState();
            var normalized = NormalizePlainText(original, localQuoteState, replaceEnglishPunctuation, counter);
            if (normalized != original)
            {
                t.Value = normalized;
                if (normalized.StartsWith(' ') || normalized.EndsWith(' ') || normalized.Contains('\u00A0'))
                {
                    t.SetAttributeValue(Xml + "space", "preserve");
                }
                else
                {
                    t.Attribute(Xml + "space")?.Remove();
                }
                Increment(counter, "Excel文本命中单元数");
            }
        }
        return doc.ToString(SaveOptions.DisableFormatting);
    }

    private static void ApplyExcelFontStyles(
        ZipArchive zip,
        string? numberFont,
        string? englishFont,
        Dictionary<string, int> counter)
    {
        if (string.IsNullOrWhiteSpace(numberFont) && string.IsNullOrWhiteSpace(englishFont))
        {
            return;
        }

        var stylesXml = GetEntryText(zip, "xl/styles.xml");
        if (stylesXml is null)
        {
            return;
        }

        var sharedStrings = LoadSharedStrings(zip);
        var stylesDoc = XDocument.Parse(stylesXml, LoadOptions.PreserveWhitespace);
        var styleEditor = new ExcelStyleEditor(stylesDoc);

        foreach (var entryName in GetSpreadsheetTargetEntries(zip).Where(n => n.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var sheetXml = GetEntryText(zip, entryName);
            if (sheetXml is null)
            {
                continue;
            }

            var sheetDoc = XDocument.Parse(sheetXml, LoadOptions.PreserveWhitespace);
            var changed = false;
            foreach (var cell in sheetDoc.Descendants(S + "c"))
            {
                var targetFont = ResolveExcelCellTargetFont(cell, sharedStrings, numberFont, englishFont);
                if (string.IsNullOrWhiteSpace(targetFont))
                {
                    continue;
                }

                var styleIndex = ParseStyleIndex(cell.Attribute("s")?.Value);
                var newStyleIndex = styleEditor.GetOrCreateStyleWithFont(styleIndex, targetFont);
                if (newStyleIndex != styleIndex)
                {
                    cell.SetAttributeValue("s", newStyleIndex.ToString());
                    changed = true;
                    Increment(counter, "Excel样式命中单元数");
                }
            }

            if (changed)
            {
                SetEntryText(zip, entryName, sheetDoc.ToString(SaveOptions.DisableFormatting));
            }
        }

        if (styleEditor.HasChanges)
        {
            SetEntryText(zip, "xl/styles.xml", stylesDoc.ToString(SaveOptions.DisableFormatting));
        }
    }

    private static void ApplyExcelRichTextFonts(
        ZipArchive zip,
        string? numberFont,
        string? englishFont,
        Dictionary<string, int> counter)
    {
        var targetFont = englishFont ?? numberFont;
        if (string.IsNullOrWhiteSpace(targetFont))
        {
            return;
        }

        var stylesXml = GetEntryText(zip, "xl/styles.xml");
        if (stylesXml is null)
        {
            return;
        }

        var styleResolver = new ExcelStyleResolver(XDocument.Parse(stylesXml, LoadOptions.PreserveWhitespace));
        var sharedStringStyles = BuildSharedStringStyleMap(zip);

        var sharedXml = GetEntryText(zip, "xl/sharedStrings.xml");
        if (sharedXml is not null)
        {
            var sharedDoc = XDocument.Parse(sharedXml, LoadOptions.PreserveWhitespace);
            var changed = false;
            var sis = sharedDoc.Descendants(S + "si").ToList();
            for (var i = 0; i < sis.Count; i++)
            {
                var si = sis[i];
                var defaultRPr = sharedStringStyles.TryGetValue(i, out var styleIndex)
                    ? styleResolver.CreateRunPropertiesFromStyle(styleIndex)
                    : null;

                if (!si.Elements(S + "r").Any())
                {
                    if (ConvertPlainSharedStringToRuns(si, targetFont!, defaultRPr, counter))
                    {
                        Increment(counter, "Excel富文本命中单元数");
                        changed = true;
                    }
                    continue;
                }

                if (ApplyFontOnExistingRuns(si, targetFont!, defaultRPr, counter))
                {
                    Increment(counter, "Excel富文本命中单元数");
                    changed = true;
                }
            }

            if (changed)
            {
                SetEntryText(zip, "xl/sharedStrings.xml", sharedDoc.ToString(SaveOptions.DisableFormatting));
            }
        }

        foreach (var entryName in GetSpreadsheetTargetEntries(zip).Where(n => n.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var sheetXml = GetEntryText(zip, entryName);
            if (sheetXml is null)
            {
                continue;
            }

            var sheetDoc = XDocument.Parse(sheetXml, LoadOptions.PreserveWhitespace);
            var changed = false;
            foreach (var cell in sheetDoc.Descendants(S + "c"))
            {
                var t = cell.Attribute("t")?.Value;
                if (!string.Equals(t, "inlineStr", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var isNode = cell.Element(S + "is");
                if (isNode is null)
                {
                    continue;
                }
                var styleIndex = ParseStyleIndex(cell.Attribute("s")?.Value);
                var defaultRPr = styleResolver.CreateRunPropertiesFromStyle(styleIndex);

                if (!isNode.Elements(S + "r").Any())
                {
                    if (ConvertPlainSharedStringToRuns(isNode, targetFont!, defaultRPr, counter))
                    {
                        Increment(counter, "Excel富文本命中单元数");
                        changed = true;
                    }
                    continue;
                }

                if (!ApplyFontOnExistingRuns(isNode, targetFont!, defaultRPr, counter))
                {
                    continue;
                }

                Increment(counter, "Excel富文本命中单元数");
                changed = true;
            }

            if (changed)
            {
                SetEntryText(zip, entryName, sheetDoc.ToString(SaveOptions.DisableFormatting));
            }
        }
    }

    private static bool ApplyFontOnExistingRuns(
        XElement container,
        string latinFontName,
        XElement? defaultRPr,
        Dictionary<string, int> counter)
    {
        var changed = false;
        foreach (var run in container.Elements(S + "r").ToList())
        {
            var text = string.Concat(run.Elements(S + "t").Select(x => x.Value));
            if (string.IsNullOrEmpty(text))
            {
                continue;
            }
            var existingRPr = run.Element(S + "rPr");
            if (!text.Any(NeedsLatinFont))
            {
                continue;
            }

            if (existingRPr is null)
            {
                if (defaultRPr is null)
                {
                    continue;
                }

                if (!text.Any(IsCjkChar))
                {
                    var newRPr = new XElement(defaultRPr);
                    run.AddFirst(newRPr);
                    SetExcelRunFont(newRPr, latinFontName);
                    Increment(counter, "Excel英文数字字符样式命中数", text.Count(NeedsLatinFont));
                    changed = true;
                    continue;
                }

                var noRprSegments = SplitMixedRunSegments(text);
                if (noRprSegments.Count <= 1)
                {
                    continue;
                }

                var noRprAnchor = run;
                foreach (var seg in noRprSegments)
                {
                    var newRun = new XElement(S + "r");
                    var segRpr = new XElement(defaultRPr);
                    if (seg.UseLatinFont)
                    {
                        SetExcelRunFont(segRpr, latinFontName);
                        Increment(counter, "Excel英文数字字符样式命中数", seg.Text.Count(NeedsLatinFont));
                    }
                    newRun.Add(segRpr);

                    var t = new XElement(S + "t", seg.Text);
                    if (seg.Text.StartsWith(' ') || seg.Text.EndsWith(' ') || seg.Text.Contains('\u00A0'))
                    {
                        t.SetAttributeValue(Xml + "space", "preserve");
                    }
                    newRun.Add(t);
                    noRprAnchor.AddAfterSelf(newRun);
                    noRprAnchor = newRun;
                    Increment(counter, "Excel富文本Run重建数");
                }

                run.Remove();
                changed = true;
                continue;
            }

            // 纯英文/数字 run: 直接覆写字体
            if (!text.Any(IsCjkChar))
            {
                SetExcelRunFont(existingRPr, latinFontName);
                Increment(counter, "Excel英文数字字符样式命中数", text.Count(NeedsLatinFont));
                changed = true;
                continue;
            }

            // 混合 run: 按字符段拆分，中文保持原样，英文/数字段覆写字体
            var segments = SplitMixedRunSegments(text);
            if (segments.Count <= 1)
            {
                continue;
            }

            var baseRPr = new XElement(existingRPr);
            var anchor = run;
            foreach (var seg in segments)
            {
                var newRun = new XElement(S + "r");
                if (true)
                {
                    var cloned = new XElement(baseRPr);
                    if (seg.UseLatinFont)
                    {
                        SetExcelRunFont(cloned, latinFontName);
                        Increment(counter, "Excel英文数字字符样式命中数", seg.Text.Count(NeedsLatinFont));
                    }
                    newRun.Add(cloned);
                }

                var t = new XElement(S + "t", seg.Text);
                if (seg.Text.StartsWith(' ') || seg.Text.EndsWith(' ') || seg.Text.Contains('\u00A0'))
                {
                    t.SetAttributeValue(Xml + "space", "preserve");
                }
                newRun.Add(t);
                anchor.AddAfterSelf(newRun);
                anchor = newRun;
                Increment(counter, "Excel富文本Run重建数");
            }

            run.Remove();
            changed = true;
        }

        return changed;
    }

    private static bool ConvertPlainSharedStringToRuns(
        XElement container,
        string latinFontName,
        XElement? defaultRPr,
        Dictionary<string, int> counter)
    {
        if (defaultRPr is null)
        {
            return false;
        }

        var textNodes = container.Elements(S + "t").ToList();
        if (textNodes.Count == 0)
        {
            return false;
        }

        var text = string.Concat(textNodes.Select(x => x.Value));
        if (string.IsNullOrEmpty(text) || !text.Any(NeedsLatinFont))
        {
            return false;
        }

        var segments = SplitMixedRunSegments(text);
        if (segments.Count == 0)
        {
            return false;
        }

        textNodes.Remove();
        foreach (var seg in segments)
        {
            var run = new XElement(S + "r");
            var rPr = new XElement(defaultRPr);
            if (seg.UseLatinFont)
            {
                SetExcelRunFont(rPr, latinFontName);
                Increment(counter, "Excel英文数字字符样式命中数", seg.Text.Count(NeedsLatinFont));
            }

            run.Add(rPr);
            var t = new XElement(S + "t", seg.Text);
            if (seg.Text.StartsWith(' ') || seg.Text.EndsWith(' ') || seg.Text.Contains('\u00A0'))
            {
                t.SetAttributeValue(Xml + "space", "preserve");
            }

            run.Add(t);
            container.Add(run);
            Increment(counter, "Excel富文本Run重建数");
        }

        return true;
    }

    private static Dictionary<int, int> BuildSharedStringStyleMap(ZipArchive zip)
    {
        var result = new Dictionary<int, int>();
        foreach (var entryName in GetSpreadsheetTargetEntries(zip).Where(n => n.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var sheetXml = GetEntryText(zip, entryName);
            if (sheetXml is null)
            {
                continue;
            }

            var sheetDoc = XDocument.Parse(sheetXml, LoadOptions.PreserveWhitespace);
            foreach (var cell in sheetDoc.Descendants(S + "c"))
            {
                if (!string.Equals(cell.Attribute("t")?.Value, "s", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (!int.TryParse(cell.Element(S + "v")?.Value, out var sharedIndex) || sharedIndex < 0)
                {
                    continue;
                }

                var styleIndex = ParseStyleIndex(cell.Attribute("s")?.Value);
                result.TryAdd(sharedIndex, styleIndex);
            }
        }

        return result;
    }

    private static List<ExcelTextSegment> SplitMixedRunSegments(string text)
    {
        var result = new List<ExcelTextSegment>();
        if (string.IsNullOrEmpty(text))
        {
            return result;
        }

        var sb = new StringBuilder();
        var currentLatin = NeedsLatinFont(text[0]);
        sb.Append(text[0]);

        for (var i = 1; i < text.Length; i++)
        {
            var isLatin = NeedsLatinFont(text[i]);
            if (isLatin == currentLatin)
            {
                sb.Append(text[i]);
                continue;
            }

            result.Add(new ExcelTextSegment(sb.ToString(), currentLatin));
            sb.Clear();
            sb.Append(text[i]);
            currentLatin = isLatin;
        }

        result.Add(new ExcelTextSegment(sb.ToString(), currentLatin));
        return result;
    }

    private static List<string> LoadSharedStrings(ZipArchive zip)
    {
        var list = new List<string>();
        var sharedXml = GetEntryText(zip, "xl/sharedStrings.xml");
        if (sharedXml is null)
        {
            return list;
        }

        var doc = XDocument.Parse(sharedXml, LoadOptions.PreserveWhitespace);
        foreach (var si in doc.Descendants(S + "si"))
        {
            var text = string.Concat(si.Descendants(S + "t").Select(x => x.Value));
            list.Add(text);
        }
        return list;
    }

    private static int ParseStyleIndex(string? value)
    {
        return int.TryParse(value, out var index) && index >= 0 ? index : 0;
    }

    private static string? ResolveExcelCellTargetFont(
        XElement cell,
        IReadOnlyList<string> sharedStrings,
        string? numberFont,
        string? englishFont)
    {
        var t = cell.Attribute("t")?.Value;
        if (string.IsNullOrWhiteSpace(t) || string.Equals(t, "n", StringComparison.OrdinalIgnoreCase))
        {
            var vText = cell.Element(S + "v")?.Value ?? string.Empty;
            if (ContainsDigit(vText))
            {
                return numberFont;
            }
            return null;
        }

        if (string.Equals(t, "s", StringComparison.OrdinalIgnoreCase))
        {
            if (!int.TryParse(cell.Element(S + "v")?.Value, out var sharedIndex) || sharedIndex < 0 || sharedIndex >= sharedStrings.Count)
            {
                return null;
            }

            return ResolvePlainExcelTextTargetFont(sharedStrings[sharedIndex], numberFont, englishFont);
        }

        if (string.Equals(t, "inlineStr", StringComparison.OrdinalIgnoreCase))
        {
            var text = string.Concat(cell.Descendants(S + "t").Select(x => x.Value));
            return ResolvePlainExcelTextTargetFont(text, numberFont, englishFont);
        }

        if (string.Equals(t, "str", StringComparison.OrdinalIgnoreCase))
        {
            var text = cell.Element(S + "v")?.Value ?? string.Empty;
            return ResolvePlainExcelTextTargetFont(text, numberFont, englishFont);
        }

        return null;
    }

    private static string? ResolvePlainExcelTextTargetFont(
        string text,
        string? numberFont,
        string? englishFont)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return null;
        }

        if (text.All(char.IsDigit))
        {
            return numberFont;
        }

        if (text.All(IsEnglishLetter))
        {
            return englishFont;
        }

        return null;
    }

    private static void SetExcelRunFont(XElement rPr, string latinFontName)
    {
        var rFont = rPr.Element(S + "rFont");
        if (rFont is null)
        {
            rFont = new XElement(S + "rFont");
            rPr.Add(rFont);
        }
        rFont.SetAttributeValue("val", latinFontName);

        var charset = rPr.Element(S + "charset");
        if (charset is null)
        {
            charset = new XElement(S + "charset");
            rPr.Add(charset);
        }
        charset.SetAttributeValue("val", "1");

        var family = rPr.Element(S + "family");
        if (family is null)
        {
            family = new XElement(S + "family");
            rPr.Add(family);
        }
        family.SetAttributeValue("val", "2");

        var scheme = rPr.Element(S + "scheme");
        if (scheme is null)
        {
            scheme = new XElement(S + "scheme");
            rPr.Add(scheme);
        }
        scheme.SetAttributeValue("val", "none");
    }

    private static bool NeedsLatinFont(char ch) => IsEnglishLetter(ch) || char.IsDigit(ch);
    private static bool IsCjkChar(char ch) => ch >= '\u4e00' && ch <= '\u9fff';

    private static bool ContainsEnglish(string text) => text.Any(IsEnglishLetter);
    private static bool ContainsDigit(string text) => text.Any(char.IsDigit);

    private static void NormalizeParagraph(
        XElement paragraph,
        QuoteState quoteState,
        bool replaceEnglishPunctuation,
        string? punctFont,
        string? numberFont,
        string? englishFont,
        Dictionary<string, int> counter)
    {
        foreach (var run in paragraph.Elements(W + "r").ToList())
        {
            var text = GetRunText(run);
            if (string.IsNullOrEmpty(text))
            {
                continue;
            }

            text = NormalizePlainText(text, quoteState, replaceEnglishPunctuation, counter);

            var segments = SplitSegments(text);
            if (segments.Count == 1)
            {
                SetRunText(run, segments[0].Text);
                ApplyStyleByType(run, segments[0].Type, punctFont, numberFont, englishFont, counter);
                Increment(counter, "直接设置Run次数");
                continue;
            }

            var previous = run;
            foreach (var segment in segments)
            {
                var newRun = new XElement(run);
                SetRunText(newRun, segment.Text);
                ApplyStyleByType(newRun, segment.Type, punctFont, numberFont, englishFont, counter);
                previous.AddAfterSelf(newRun);
                previous = newRun;
            }

            run.Remove();
            Increment(counter, "拆分Run次数");
        }
    }

    private static string NormalizeIntraLineSpaces(string text, Dictionary<string, int> counter)
    {
        var removed = 0;
        string Collapse(Match m)
        {
            removed += m.Groups[2].Value.Length;
            return m.Groups[1].Value + m.Groups[3].Value;
        }

        var changed = true;
        while (changed)
        {
            changed = false;
            var before = text;
            text = RemoveSpaceZhToEnOrNum.Replace(text, Collapse);
            text = RemoveSpaceZhOrEnToZh.Replace(text, Collapse);
            changed = !string.Equals(before, text, StringComparison.Ordinal);
        }

        if (removed > 0)
        {
            Increment(counter, "规则去空格字符数", removed);
        }
        return text;
    }

    private static string NormalizePlainText(
        string text,
        QuoteState quoteState,
        bool replaceEnglishPunctuation,
        Dictionary<string, int> counter)
    {
        text = NormalizeIntraLineSpaces(text, counter);
        text = NormalizeDash(text, counter);
        text = NormalizeBracketForms(text, counter);
        text = NormalizeQuotes(text, quoteState, counter);
        if (replaceEnglishPunctuation)
        {
            text = ConvertEnglishPunctuation(text, counter);
        }
        return text;
    }

    private static string NormalizeDash(string text, Dictionary<string, int> counter)
    {
        var count = text.Count(c => c == '—');
        if (count > 0)
        {
            text = text.Replace('—', '-');
            Increment(counter, "长破折号转连字符次数", count);
        }
        return text;
    }

    private static string NormalizeBracketForms(string text, Dictionary<string, int> counter)
    {
        var leftCount = text.Count(c => c == '【');
        var rightCount = text.Count(c => c == '】');
        if (leftCount > 0 || rightCount > 0)
        {
            text = text.Replace('【', '〔').Replace('】', '〕');
            Increment(counter, "方头括号统一次数", leftCount + rightCount);
        }
        return text;
    }

    private static string NormalizeQuotes(string text, QuoteState state, Dictionary<string, int> counter)
    {
        var sb = new StringBuilder(text.Length);
        var changed = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            var prev = i > 0 ? text[i - 1] : '\0';
            var next = i + 1 < text.Length ? text[i + 1] : '\0';

            if (DoubleQuoteLike.Contains(ch))
            {
                var target = state.DoubleOpen ? '“' : '”';
                state.DoubleOpen = !state.DoubleOpen;
                sb.Append(target);
                if (target != ch)
                {
                    changed++;
                }
                continue;
            }

            if (SingleQuoteLike.Contains(ch))
            {
                char target;
                if (char.IsLetterOrDigit(prev) && char.IsLetterOrDigit(next))
                {
                    target = '’';
                }
                else
                {
                    target = state.SingleOpen ? '‘' : '’';
                    state.SingleOpen = !state.SingleOpen;
                }

                sb.Append(target);
                if (target != ch)
                {
                    changed++;
                }
                continue;
            }

            sb.Append(ch);
        }

        if (changed > 0)
        {
            Increment(counter, "引号字符归一化次数", changed);
        }
        return sb.ToString();
    }

    private static string ConvertEnglishPunctuation(string text, Dictionary<string, int> counter)
    {
        var sb = new StringBuilder(text.Length);
        foreach (var ch in text)
        {
            switch (ch)
            {
                case ',':
                    sb.Append('，');
                    Increment(counter, ", -> ，");
                    break;
                case ':':
                    sb.Append('：');
                    Increment(counter, ": -> ：");
                    break;
                case ';':
                    sb.Append('；');
                    Increment(counter, "; -> ；");
                    break;
                case '?':
                    sb.Append('？');
                    Increment(counter, "? -> ？");
                    break;
                case '!':
                    sb.Append('！');
                    Increment(counter, "! -> ！");
                    break;
                case '(':
                    sb.Append('（');
                    Increment(counter, "( -> （");
                    break;
                case ')':
                    sb.Append('）');
                    Increment(counter, ") -> ）");
                    break;
                case '[':
                    sb.Append('〔');
                    Increment(counter, "[ -> 〔");
                    break;
                case ']':
                    sb.Append('〕');
                    Increment(counter, "] -> 〕");
                    break;
                case '{':
                    sb.Append('｛');
                    Increment(counter, "{ -> ｛");
                    break;
                case '}':
                    sb.Append('｝');
                    Increment(counter, "} -> ｝");
                    break;
                default:
                    sb.Append(ch);
                    break;
            }
        }
        return sb.ToString();
    }

    private static List<Segment> SplitSegments(string text)
    {
        var segments = new List<Segment>();
        if (string.IsNullOrEmpty(text))
        {
            return segments;
        }

        var buffer = new StringBuilder();
        var currentType = ClassifyChar(text[0]);
        buffer.Append(text[0]);
        for (var i = 1; i < text.Length; i++)
        {
            var t = ClassifyChar(text[i]);
            if (t == currentType)
            {
                buffer.Append(text[i]);
                continue;
            }

            segments.Add(new Segment(buffer.ToString(), currentType));
            buffer.Clear();
            buffer.Append(text[i]);
            currentType = t;
        }
        segments.Add(new Segment(buffer.ToString(), currentType));
        return segments;
    }

    private static SegmentType ClassifyChar(char ch)
    {
        if (char.IsDigit(ch))
        {
            return SegmentType.Digit;
        }
        if (IsEnglishLetter(ch))
        {
            return SegmentType.English;
        }
        if (PunctuationChars.Contains(ch))
        {
            return SegmentType.Punctuation;
        }
        return SegmentType.Other;
    }

    private static bool IsEnglishLetter(char ch)
    {
        return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');
    }

    private static bool IsChineseFontName(string fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName))
        {
            return false;
        }

        if (fontName.Any(c => c >= '\u4e00' && c <= '\u9fff'))
        {
            return true;
        }

        var n = fontName.ToLowerInvariant();
        var keywords = new[]
        {
            "fangsong", "song", "simsun", "simhei", "heiti", "kaiti", "yahei", "gbk", "gb2312", "fz"
        };
        return keywords.Any(n.Contains);
    }

    private static bool IsLatinFontName(string fontName)
    {
        var n = fontName.Trim().ToLowerInvariant();
        return n is "times new roman" or "calibri" or "cambria" or "arial" or "helvetica"
            or "tahoma" or "verdana" or "georgia" or "consolas" or "courier new";
    }

    private static (string? Font, List<(string Font, int Score)> TopFonts) DetectBodyFont(string documentXml)
    {
        var doc = XDocument.Parse(documentXml, LoadOptions.PreserveWhitespace);
        var allCounter = new Dictionary<string, int>(StringComparer.Ordinal);
        var cnCounter = new Dictionary<string, int>(StringComparer.Ordinal);

        foreach (var p in doc.Descendants(W + "p"))
        {
            if (!IsBodyCandidateParagraph(p))
            {
                continue;
            }

            foreach (var run in p.Elements(W + "r"))
            {
                var text = GetRunText(run);
                var cjkCount = CountCjk(text);
                if (cjkCount <= 0)
                {
                    continue;
                }

                var font = GetPreferredRunFont(run);
                if (string.IsNullOrWhiteSpace(font))
                {
                    continue;
                }

                Increment(allCounter, font!, cjkCount);
                if (IsChineseFontName(font!) && !IsLatinFontName(font!))
                {
                    Increment(cnCounter, font!, cjkCount);
                }
            }
        }

        var selected = cnCounter.Count > 0 ? cnCounter : allCounter;
        if (selected.Count == 0)
        {
            return (null, []);
        }

        var top = selected.OrderByDescending(x => x.Value).Take(5).Select(x => (x.Key, x.Value)).ToList();
        return (top[0].Key, top);
    }

    private static bool IsBodyCandidateParagraph(XElement p)
    {
        var text = GetParagraphText(p).Trim();
        if (string.IsNullOrEmpty(text))
        {
            return false;
        }

        var pPr = p.Element(W + "pPr");
        var style = pPr?.Element(W + "pStyle")?.Attribute(W + "val")?.Value ?? string.Empty;
        var styleLower = style.ToLowerInvariant();
        if (styleLower.Contains("heading") || styleLower.Contains("title") || styleLower.Contains("标题"))
        {
            return false;
        }

        var jc = pPr?.Element(W + "jc")?.Attribute(W + "val")?.Value;
        if (string.Equals(jc, "center", StringComparison.OrdinalIgnoreCase) && text.Length <= 30)
        {
            return false;
        }

        var cjk = CountCjk(text);
        if (cjk < 20)
        {
            return false;
        }

        var ratio = (double)cjk / text.Length;
        return ratio >= 0.35d;
    }

    private static int CountCjk(string text)
    {
        return text.Count(c => c >= '\u4e00' && c <= '\u9fff');
    }

    private static string GetParagraphText(XElement p)
    {
        return string.Concat(p.Descendants(W + "t").Select(t => t.Value));
    }

    private static string? GetPreferredRunFont(XElement run)
    {
        var rPr = run.Element(W + "rPr");
        var rFonts = rPr?.Element(W + "rFonts");
        if (rFonts is null)
        {
            return null;
        }

        return rFonts.Attribute(W + "eastAsia")?.Value
            ?? rFonts.Attribute(W + "hAnsi")?.Value
            ?? rFonts.Attribute(W + "ascii")?.Value
            ?? rFonts.Attribute(W + "cs")?.Value;
    }

    private static string GetRunText(XElement run)
    {
        return string.Concat(run.Elements(W + "t").Select(t => t.Value));
    }

    private static void SetRunText(XElement run, string text)
    {
        var ts = run.Elements(W + "t").ToList();
        if (ts.Count == 0)
        {
            ts.Add(new XElement(W + "t"));
            run.Add(ts[0]);
        }

        ts[0].Value = text;
        if (text.StartsWith(' ') || text.EndsWith(' ') || text.Contains('\u00A0'))
        {
            ts[0].SetAttributeValue(Xml + "space", "preserve");
        }
        else
        {
            ts[0].Attribute(Xml + "space")?.Remove();
        }

        foreach (var extra in ts.Skip(1).ToList())
        {
            extra.Remove();
        }
    }

    private static void ApplyStyleByType(
        XElement run,
        SegmentType type,
        string? punctFont,
        string? numberFont,
        string? englishFont,
        Dictionary<string, int> counter)
    {
        switch (type)
        {
            case SegmentType.Punctuation when !string.IsNullOrWhiteSpace(punctFont):
                SetRunFont(run, punctFont!);
                Increment(counter, "标点字符总数", GetRunText(run).Length);
                break;
            case SegmentType.Digit when !string.IsNullOrWhiteSpace(numberFont):
                SetRunFont(run, numberFont!);
                Increment(counter, "数字字符总数", GetRunText(run).Length);
                break;
            case SegmentType.English when !string.IsNullOrWhiteSpace(englishFont):
                SetRunFont(run, englishFont!);
                Increment(counter, "英文字符总数", GetRunText(run).Length);
                break;
        }
    }

    private static void SetRunFont(XElement run, string fontName)
    {
        var rPr = run.Element(W + "rPr");
        if (rPr is null)
        {
            rPr = new XElement(W + "rPr");
            run.AddFirst(rPr);
        }

        var rFonts = rPr.Element(W + "rFonts");
        if (rFonts is null)
        {
            rFonts = new XElement(W + "rFonts");
            rPr.Add(rFonts);
        }

        rFonts.SetAttributeValue(W + "ascii", fontName);
        rFonts.SetAttributeValue(W + "hAnsi", fontName);
        rFonts.SetAttributeValue(W + "eastAsia", fontName);
        rFonts.SetAttributeValue(W + "cs", fontName);
    }

    private static string BuildLog(
        string inputName,
        string outputName,
        bool replaceEnglishPunctuation,
        string? punctFont,
        string punctFontSource,
        string? numberFont,
        string? englishFont,
        Dictionary<string, int> counter,
        List<(string Font, int Score)> topFonts)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"输入文件: {inputName}");
        sb.AppendLine($"输出文件: {outputName}");
        sb.AppendLine($"英文标点转中文: {(replaceEnglishPunctuation ? "开启" : "关闭")}");
        sb.AppendLine($"标点字体统一: {(string.IsNullOrWhiteSpace(punctFont) ? "关闭" : "开启")}");
        sb.AppendLine($"目标标点字体: {(string.IsNullOrWhiteSpace(punctFont) ? "-" : punctFont)}");
        sb.AppendLine($"标点字体来源: {punctFontSource}");
        sb.AppendLine($"数字字体统一: {(string.IsNullOrWhiteSpace(numberFont) ? "关闭" : "开启")}");
        sb.AppendLine($"目标数字字体: {(string.IsNullOrWhiteSpace(numberFont) ? "-" : numberFont)}");
        sb.AppendLine($"英文字体统一: {(string.IsNullOrWhiteSpace(englishFont) ? "关闭" : "开启")}");
        sb.AppendLine($"目标英文字体: {(string.IsNullOrWhiteSpace(englishFont) ? "-" : englishFont)}");
        sb.AppendLine();
        sb.AppendLine("处理统计:");

        if (counter.Count == 0)
        {
            sb.AppendLine("  无变更");
        }
        else
        {
            var ordered = new[]
            {
                "引号字符归一化次数", "规则去空格字符数", "长破折号转连字符次数",
                "标点字符总数", "数字字符总数", "英文字符总数",
                "Excel文本命中单元数", "Excel样式命中单元数",
                "Excel富文本命中单元数", "Excel富文本Run重建数", "Excel英文数字字符样式命中数",
                "直接设置Run次数", "拆分Run次数"
            };
            foreach (var key in ordered)
            {
                if (counter.TryGetValue(key, out var value))
                {
                    sb.AppendLine($"  {key}: {value}");
                }
            }
            foreach (var pair in counter.Where(x => x.Key.Contains("->", StringComparison.Ordinal)).OrderBy(x => x.Key))
            {
                sb.AppendLine($"  {pair.Key}: {pair.Value}");
            }
        }

        if (topFonts.Count > 0)
        {
            sb.AppendLine();
            sb.AppendLine("正文候选字体统计(Top5):");
            foreach (var item in topFonts)
            {
                sb.AppendLine($"  {item.Font}: {item.Score}");
            }
        }

        return sb.ToString();
    }

    private static string? GetEntryText(ZipArchive zip, string entryName)
    {
        var entry = zip.GetEntry(entryName);
        if (entry is null)
        {
            return null;
        }

        using var stream = entry.Open();
        using var reader = new StreamReader(stream, Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static void SetEntryText(ZipArchive zip, string entryName, string text)
    {
        var oldEntry = zip.GetEntry(entryName);
        oldEntry?.Delete();
        var newEntry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
        using var stream = newEntry.Open();
        using var writer = new StreamWriter(stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(text);
    }

    private static async Task<string> ConvertDocToDocxAsync(string inputDoc, string outputDir, CancellationToken ct)
    {
        var psi = new System.Diagnostics.ProcessStartInfo
        {
            FileName = "soffice",
            RedirectStandardError = true,
            RedirectStandardOutput = true,
            UseShellExecute = false
        };
        psi.ArgumentList.Add("--headless");
        psi.ArgumentList.Add("--convert-to");
        psi.ArgumentList.Add("docx");
        psi.ArgumentList.Add("--outdir");
        psi.ArgumentList.Add(outputDir);
        psi.ArgumentList.Add(inputDoc);

        using var process = System.Diagnostics.Process.Start(psi)
            ?? throw new InvalidOperationException("无法启动 LibreOffice 进程。");
        await process.WaitForExitAsync(ct);

        if (process.ExitCode != 0)
        {
            var err = await process.StandardError.ReadToEndAsync(ct);
            throw new InvalidOperationException($"转换 .doc 失败: {err}");
        }

        var outputDocx = Path.Combine(outputDir, Path.GetFileNameWithoutExtension(inputDoc) + ".docx");
        if (!File.Exists(outputDocx))
        {
            throw new InvalidOperationException("转换 .doc 后未找到输出 .docx。");
        }
        return outputDocx;
    }

    private static async Task<string> ConvertXlsToXlsxAsync(string inputXls, string outputDir, CancellationToken ct)
    {
        var psi = new System.Diagnostics.ProcessStartInfo
        {
            FileName = "soffice",
            RedirectStandardError = true,
            RedirectStandardOutput = true,
            UseShellExecute = false
        };
        psi.ArgumentList.Add("--headless");
        psi.ArgumentList.Add("--convert-to");
        psi.ArgumentList.Add("xlsx");
        psi.ArgumentList.Add("--outdir");
        psi.ArgumentList.Add(outputDir);
        psi.ArgumentList.Add(inputXls);

        using var process = System.Diagnostics.Process.Start(psi)
            ?? throw new InvalidOperationException("无法启动 LibreOffice 进程。");
        await process.WaitForExitAsync(ct);

        if (process.ExitCode != 0)
        {
            var err = await process.StandardError.ReadToEndAsync(ct);
            throw new InvalidOperationException($"转换 .xls 失败: {err}");
        }

        var outputXlsx = Path.Combine(outputDir, Path.GetFileNameWithoutExtension(inputXls) + ".xlsx");
        if (!File.Exists(outputXlsx))
        {
            throw new InvalidOperationException("转换 .xls 后未找到输出 .xlsx。");
        }
        return outputXlsx;
    }

    private static void Increment(Dictionary<string, int> counter, string key, int value = 1)
    {
        if (value <= 0)
        {
            return;
        }
        counter[key] = counter.TryGetValue(key, out var existing) ? existing + value : value;
    }

    public void CleanupExpiredFiles()
    {
        var expireBefore = DateTimeOffset.UtcNow.Subtract(_retention);
        foreach (var pair in _files.ToArray())
        {
            if (pair.Value.CreatedUtc >= expireBefore)
            {
                continue;
            }

            _files.TryRemove(pair.Key, out _);
            try
            {
                var dir = Path.GetDirectoryName(pair.Value.OutputPath);
                if (!string.IsNullOrWhiteSpace(dir) && Directory.Exists(dir))
                {
                    Directory.Delete(dir, recursive: true);
                }
            }
            catch
            {
                // ignore cleanup errors
            }
        }

        // 兜底清理：即使应用重启导致 _files 丢失，也会清理历史目录。
        try
        {
            if (!Directory.Exists(_workRoot))
            {
                return;
            }

            foreach (var dir in Directory.GetDirectories(_workRoot))
            {
                var info = new DirectoryInfo(dir);
                var lastWriteUtc = info.LastWriteTimeUtc;
                if (lastWriteUtc >= expireBefore.UtcDateTime)
                {
                    continue;
                }

                try
                {
                    Directory.Delete(dir, recursive: true);
                }
                catch
                {
                    // ignore per-directory cleanup errors
                }
            }
        }
        catch
        {
            // ignore root cleanup errors
        }
    }

    private static TimeSpan ResolveRetention()
    {
        const int defaultHours = 24;
        var raw = Environment.GetEnvironmentVariable("WORD_NORMALIZER_RETENTION_HOURS");
        if (int.TryParse(raw, out var hours) && hours >= 1 && hours <= 168)
        {
            return TimeSpan.FromHours(hours);
        }
        return TimeSpan.FromHours(defaultHours);
    }

    private enum SegmentType
    {
        Punctuation,
        Digit,
        English,
        Other
    }

    private sealed record Segment(string Text, SegmentType Type);
    private sealed record ExcelTextSegment(string Text, bool UseLatinFont);

    private sealed class QuoteState
    {
        public bool DoubleOpen { get; set; } = true;
        public bool SingleOpen { get; set; } = true;
    }

    private sealed class ExcelStyleResolver
    {
        private readonly List<XElement> _fonts;
        private readonly List<XElement> _cellXfs;

        public ExcelStyleResolver(XDocument stylesDoc)
        {
            var root = stylesDoc.Root ?? throw new InvalidOperationException("Excel 样式结构异常。");
            _fonts = root.Element(S + "fonts")?.Elements(S + "font").ToList() ?? [];
            _cellXfs = root.Element(S + "cellXfs")?.Elements(S + "xf").ToList() ?? [];
        }

        public XElement? CreateRunPropertiesFromStyle(int styleIndex)
        {
            if (_cellXfs.Count == 0 || _fonts.Count == 0)
            {
                return null;
            }

            var safeStyleIndex = styleIndex >= 0 && styleIndex < _cellXfs.Count ? styleIndex : 0;
            var xf = _cellXfs[safeStyleIndex];
            var fontIdValue = xf.Attribute("fontId")?.Value;
            var fontId = int.TryParse(fontIdValue, out var parsedFontId) ? parsedFontId : 0;
            if (fontId < 0 || fontId >= _fonts.Count)
            {
                fontId = 0;
            }

            var font = _fonts[fontId];
            var rPr = new XElement(S + "rPr");
            foreach (var child in font.Elements())
            {
                if (child.Name == S + "name")
                {
                    rPr.Add(new XElement(S + "rFont", child.Attributes(), child.Nodes()));
                    continue;
                }

                rPr.Add(new XElement(child));
            }

            return rPr;
        }
    }

    private sealed class ExcelStyleEditor
    {
        private readonly XElement _styleSheet;
        private readonly XElement _fonts;
        private readonly XElement _cellXfs;
        private readonly Dictionary<string, int> _fontIdByName = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, int> _styleByBaseAndFont = new(StringComparer.Ordinal);
        private int _nextFontIndex;
        private int _nextXfIndex;

        public bool HasChanges { get; private set; }

        public ExcelStyleEditor(XDocument stylesDoc)
        {
            _styleSheet = stylesDoc.Root ?? throw new InvalidOperationException("Excel 样式结构异常。");
            _fonts = _styleSheet.Element(S + "fonts") ?? CreateChild(_styleSheet, "fonts");
            _cellXfs = _styleSheet.Element(S + "cellXfs") ?? CreateChild(_styleSheet, "cellXfs");

            var fontList = _fonts.Elements(S + "font").ToList();
            for (var i = 0; i < fontList.Count; i++)
            {
                var name = fontList[i].Element(S + "name")?.Attribute("val")?.Value;
                if (!string.IsNullOrWhiteSpace(name))
                {
                    _fontIdByName[name] = i;
                }
            }

            _nextFontIndex = fontList.Count;
            _nextXfIndex = _cellXfs.Elements(S + "xf").Count();
        }

        public int GetOrCreateStyleWithFont(int baseStyleIndex, string fontName)
        {
            var fontId = GetOrCreateFontId(fontName);
            var key = $"{baseStyleIndex}:{fontId}";
            if (_styleByBaseAndFont.TryGetValue(key, out var existingStyle))
            {
                return existingStyle;
            }

            var xfs = _cellXfs.Elements(S + "xf").ToList();
            if (xfs.Count == 0)
            {
                xfs.Add(new XElement(S + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "0"), new XAttribute("fillId", "0"), new XAttribute("borderId", "0")));
                _cellXfs.Add(xfs[0]);
                _nextXfIndex = 1;
                _cellXfs.SetAttributeValue("count", "1");
                HasChanges = true;
            }

            var safeBase = baseStyleIndex >= 0 && baseStyleIndex < xfs.Count ? baseStyleIndex : 0;
            var newXf = new XElement(xfs[safeBase]);
            newXf.SetAttributeValue("fontId", fontId.ToString());
            newXf.SetAttributeValue("applyFont", "1");
            _cellXfs.Add(newXf);

            var styleId = _nextXfIndex++;
            _cellXfs.SetAttributeValue("count", _nextXfIndex.ToString());
            _styleByBaseAndFont[key] = styleId;
            HasChanges = true;
            return styleId;
        }

        private int GetOrCreateFontId(string fontName)
        {
            if (_fontIdByName.TryGetValue(fontName, out var id))
            {
                return id;
            }

            var font = new XElement(S + "font",
                new XElement(S + "name", new XAttribute("val", fontName)),
                new XElement(S + "family", new XAttribute("val", "2")),
                new XElement(S + "scheme", new XAttribute("val", "minor")));

            _fonts.Add(font);
            id = _nextFontIndex++;
            _fonts.SetAttributeValue("count", _nextFontIndex.ToString());
            _fontIdByName[fontName] = id;
            HasChanges = true;
            return id;
        }

        private static XElement CreateChild(XElement parent, string localName)
        {
            var child = new XElement(S + localName, new XAttribute("count", "0"));
            parent.Add(child);
            return child;
        }
    }
}

public sealed class NormalizeOptions
{
    public bool ReplaceEnglishPunctuation { get; set; } = true;
    public string? PunctuationFont { get; set; } = "auto";
    public string? NumberFont { get; set; } = "Times New Roman";
    public string? EnglishFont { get; set; } = "Times New Roman";
}

public sealed class NormalizeResult
{
    public required string Id { get; init; }
    public required string OutputPath { get; init; }
    public required string OutputFileName { get; init; }
    public required string Log { get; init; }
}

public sealed class NormalizeResultFile
{
    public required string Id { get; init; }
    public required string OutputPath { get; init; }
    public required string OutputFileName { get; init; }
    public required string ContentType { get; init; }
    public required DateTimeOffset CreatedUtc { get; init; }
}
