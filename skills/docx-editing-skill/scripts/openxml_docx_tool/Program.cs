using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

return DocxToolkitCli.Run(args);

static class DocxToolkitCli
{
    public static int Run(string[] args)
    {
        if (args.Length == 0 || IsHelp(args[0]))
        {
            PrintHelp();
            return 0;
        }

        try
        {
            return args[0].ToLowerInvariant() switch
            {
                "inspect-text" => InspectText(ParseOptions(args[1..])),
                "add-comments" => AddComments(ParseOptions(args[1..])),
                _ => Fail($"Unknown command: {args[0]}")
            };
        }
        catch (ArgumentException ex)
        {
            return Fail(ex.Message);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"ERROR {ex.GetType().Name}: {ex.Message}");
            return 1;
        }
    }

    private static int InspectText(Dictionary<string, string?> options)
    {
        var docxPath = RequirePath(options, "docx");
        var scopes = ScopeParser.Parse(options.GetValueOrDefault("scope"));
        using var doc = WordprocessingDocument.Open(docxPath, false);

        var paragraphs = ParagraphLocator.GetParagraphTargets(doc, scopes).ToList();
        Console.WriteLine($"paragraphs={paragraphs.Count}");

        for (var i = 0; i < paragraphs.Count; i++)
        {
            Console.WriteLine($"[{i}] {paragraphs[i].Scope} {ParagraphLocator.GetParagraphText(paragraphs[i].Paragraph)}");
        }

        return 0;
    }

    private static int AddComments(Dictionary<string, string?> options)
    {
        var docxPath = RequirePath(options, "docx");
        var commentsPath = RequirePath(options, "comments");
        var outPath = GetPath(options, "out");
        var dryRun = HasFlag(options, "dry-run");
        var matchMode = options.GetValueOrDefault("match-mode")?.ToLowerInvariant() ?? "normalized";
        var author = options.GetValueOrDefault("author") ?? "Codex";
        var initials = options.GetValueOrDefault("initials") ?? "CX";
        var scopes = ScopeParser.Parse(options.GetValueOrDefault("scope") ?? "body,tables");
        var allowHeaderFooterComments = HasFlag(options, "allow-header-footer-comments");

        if (matchMode is not ("exact" or "normalized"))
        {
            throw new ArgumentException("Invalid --match-mode. Use exact or normalized.");
        }
        if ((scopes.Contains("headers") || scopes.Contains("footers")) && !allowHeaderFooterComments)
        {
            throw new ArgumentException("Comments in headers/footers are blocked by default. Word may not surface them as normal comments even when the OOXML package validates. Use --allow-header-footer-comments only after manual review.");
        }

        var specs = CommentSpec.Load(commentsPath);
        if (specs.Count == 0)
        {
            throw new ArgumentException("Comments JSON did not contain any items.");
        }

        var targetPath = dryRun || outPath is null ? docxPath : outPath;
        if (!dryRun && outPath is null)
        {
            throw new InvalidOperationException("Use a fresh --out path for SDK writes.");
        }

        if (!dryRun && outPath is not null)
        {
            File.Copy(docxPath, outPath, false);
        }

        using var doc = WordprocessingDocument.Open(targetPath, !dryRun);
        var paragraphs = ParagraphLocator.GetParagraphTargets(doc, scopes).ToList();
        var plan = CommentPlanner.Plan(specs, paragraphs, matchMode);

        Console.WriteLine($"items={plan.Count}");
        Console.WriteLine($"dry_run={dryRun}");
        Console.WriteLine($"match_mode={matchMode}");
        Console.WriteLine($"scope={string.Join(",", scopes.OrderBy(x => x, StringComparer.Ordinal))}");

        var failures = 0;
        foreach (var item in plan)
        {
            Console.WriteLine(
                $"item={item.Spec.Id ?? "(no-id)"} status={item.Status} paragraph_index={item.ParagraphIndex?.ToString() ?? "-"} scope={item.Scope ?? "-"}");
            if (!string.IsNullOrWhiteSpace(item.Message))
            {
                Console.WriteLine($"detail={item.Message}");
            }

            if (item.Status != PlannedCommentStatus.Ok)
            {
                failures++;
            }
        }

        if (failures > 0)
        {
            Console.WriteLine($"planned_failures={failures}");
            return 1;
        }

        if (dryRun)
        {
            Console.WriteLine("planned_ok=true");
            return 0;
        }

        var writer = new NativeCommentWriter(doc, author, initials);
        foreach (var item in plan)
        {
            writer.AddComment(item.TargetParagraph!, item.Spec.Comment);
        }

        Console.WriteLine($"applied={plan.Count}");
        Console.WriteLine($"output={targetPath}");
        return 0;
    }

    private static Dictionary<string, string?> ParseOptions(string[] args)
    {
        var result = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < args.Length; i++)
        {
            var token = args[i];
            if (!token.StartsWith("--", StringComparison.Ordinal))
            {
                throw new ArgumentException($"Unexpected token: {token}");
            }

            var key = token[2..];
            if (i + 1 < args.Length && !args[i + 1].StartsWith("--", StringComparison.Ordinal))
            {
                result[key] = args[++i];
            }
            else
            {
                result[key] = null;
            }
        }

        return result;
    }

    private static string RequirePath(Dictionary<string, string?> options, string name)
    {
        var value = GetPath(options, name);
        if (value is null)
        {
            throw new ArgumentException($"Missing required option --{name}");
        }

        return value;
    }

    private static string? GetPath(Dictionary<string, string?> options, string name)
    {
        return options.TryGetValue(name, out var value) && !string.IsNullOrWhiteSpace(value)
            ? Path.GetFullPath(value)
            : null;
    }

    private static bool HasFlag(Dictionary<string, string?> options, string name)
    {
        return options.ContainsKey(name) && options[name] is null;
    }

    private static bool IsHelp(string value)
    {
        return value is "-h" or "--help" or "help";
    }

    private static int Fail(string message)
    {
        Console.Error.WriteLine($"ERROR {message}");
        return 1;
    }

    private static void PrintHelp()
    {
        Console.WriteLine("""
openxml_docx_tool

Commands
  inspect-text
    --docx PATH
    [--scope body,tables,headers,footers|all]

  add-comments
    --docx PATH
    --comments PATH
    [--out PATH]
    [--scope body,tables,headers,footers|all]
    [--match-mode exact|normalized]
    [--author NAME]
    [--initials XX]
    [--allow-header-footer-comments]
    [--dry-run]
""");
    }
}

sealed record CommentSpec(string? Id, List<string> Needles, string Comment)
{
    public static List<CommentSpec> Load(string path)
    {
        var json = File.ReadAllText(path, Encoding.UTF8);
        var options = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };
        var items = JsonSerializer.Deserialize<List<CommentSpecDto>>(json, options) ?? [];
        return items.Select(item =>
        {
            if (item.Needles is null || item.Needles.Count == 0)
            {
                throw new ArgumentException("Each comment item must include at least one needle.");
            }

            if (string.IsNullOrWhiteSpace(item.Comment))
            {
                throw new ArgumentException("Each comment item must include non-empty comment text.");
            }

            return new CommentSpec(item.Id, item.Needles, item.Comment);
        }).ToList();
    }

    private sealed record CommentSpecDto(string? Id, List<string>? Needles, string? Comment);
}

enum PlannedCommentStatus
{
    Ok,
    NotFound,
    Ambiguous
}

sealed record PlannedComment(
    CommentSpec Spec,
    PlannedCommentStatus Status,
    Paragraph? TargetParagraph,
    int? ParagraphIndex,
    string? Scope,
    string? Message);

sealed record ParagraphTarget(Paragraph Paragraph, string Scope);

static class CommentPlanner
{
    public static List<PlannedComment> Plan(List<CommentSpec> specs, List<ParagraphTarget> paragraphs, string matchMode)
    {
        var results = new List<PlannedComment>();

        foreach (var spec in specs)
        {
            var matches = paragraphs
                .Select((target, index) => new
                {
                    Target = target,
                    Index = index,
                    Text = ParagraphLocator.GetParagraphText(target.Paragraph)
                })
                .Where(item => spec.Needles.All(needle => Matches(item.Text, needle, matchMode)))
                .ToList();

            if (matches.Count == 0)
            {
                results.Add(new PlannedComment(
                    spec,
                    PlannedCommentStatus.NotFound,
                    null,
                    null,
                    null,
                    $"No paragraph matched all needles: {string.Join(" | ", spec.Needles)}"));
                continue;
            }

            if (matches.Count > 1)
            {
                var indexes = string.Join(", ", matches.Select(x => $"{x.Index}:{x.Target.Scope}"));
                results.Add(new PlannedComment(
                    spec,
                    PlannedCommentStatus.Ambiguous,
                    null,
                    null,
                    null,
                    $"Multiple paragraphs matched at indexes: {indexes}"));
                continue;
            }

            var match = matches[0];
            results.Add(new PlannedComment(
                spec,
                PlannedCommentStatus.Ok,
                match.Target.Paragraph,
                match.Index,
                match.Target.Scope,
                match.Text));
        }

        return results;
    }

    private static bool Matches(string haystack, string needle, string mode)
    {
        return mode == "exact"
            ? haystack.Contains(needle, StringComparison.Ordinal)
            : Normalize(haystack).Contains(Normalize(needle), StringComparison.Ordinal);
    }

    private static string Normalize(string value)
    {
        var normalized = value
            .Replace('\u2018', '\'')
            .Replace('\u2019', '\'')
            .Replace('\u201C', '"')
            .Replace('\u201D', '"')
            .Replace('\u2013', '-')
            .Replace('\u2014', '-')
            .Replace('\u00A0', ' ')
            .ToLowerInvariant();
        normalized = Regex.Replace(normalized, @"\s+", " ").Trim();
        return normalized;
    }
}

static class ParagraphLocator
{
    public static IEnumerable<ParagraphTarget> GetParagraphTargets(WordprocessingDocument doc, HashSet<string> scopes)
    {
        var main = doc.MainDocumentPart ?? throw new InvalidOperationException("Document has no MainDocumentPart.");
        var body = main.Document?.Body;

        if (scopes.Contains("body"))
        {
            foreach (var paragraph in body?.Elements<Paragraph>() ?? [])
            {
                yield return new ParagraphTarget(paragraph, "body");
            }
        }

        if (scopes.Contains("tables"))
        {
            foreach (var table in body?.Descendants<Table>() ?? [])
            {
                foreach (var paragraph in table.Descendants<Paragraph>())
                {
                    yield return new ParagraphTarget(paragraph, "tables");
                }
            }
        }

        if (scopes.Contains("headers"))
        {
            foreach (var headerPart in main.HeaderParts)
            {
                foreach (var paragraph in headerPart.Header?.Descendants<Paragraph>() ?? [])
                {
                    yield return new ParagraphTarget(paragraph, "headers");
                }
            }
        }

        if (scopes.Contains("footers"))
        {
            foreach (var footerPart in main.FooterParts)
            {
                foreach (var paragraph in footerPart.Footer?.Descendants<Paragraph>() ?? [])
                {
                    yield return new ParagraphTarget(paragraph, "footers");
                }
            }
        }
    }

    public static string GetParagraphText(Paragraph paragraph)
    {
        return paragraph.InnerText.Trim();
    }
}

static class ScopeParser
{
    public static HashSet<string> Parse(string? scopeText)
    {
        var scopes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(scopeText))
        {
            scopes.Add("body");
            return scopes;
        }

        if (string.Equals(scopeText, "all", StringComparison.OrdinalIgnoreCase))
        {
            scopes.UnionWith(["body", "tables", "headers", "footers"]);
            return scopes;
        }

        foreach (var part in scopeText.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            scopes.Add(part.ToLowerInvariant());
        }

        if (scopes.Count == 0)
        {
            scopes.Add("body");
        }

        return scopes;
    }
}

sealed class NativeCommentWriter
{
    private readonly WordprocessingDocument _doc;
    private readonly string _author;
    private readonly string _initials;
    private readonly WordprocessingCommentsPart _commentsPart;
    private int _nextId;

    public NativeCommentWriter(WordprocessingDocument doc, string author, string initials)
    {
        _doc = doc;
        _author = author;
        _initials = initials;
        _commentsPart = EnsureCommentsPart(doc);
        _nextId = GetNextCommentId(doc, _commentsPart);
    }

    public void AddComment(Paragraph paragraph, string commentText)
    {
        var commentId = _nextId++;
        var idText = commentId.ToString();

        var comment = new Comment
        {
            Id = idText,
            Author = _author,
            Initials = _initials,
            Date = DateTime.UtcNow
        };
        comment.AppendChild(new Paragraph(new Run(new Text(commentText))));
        _commentsPart.Comments!.AppendChild(comment);

        var anchor = EnsureParagraphHasAnchorRun(paragraph);
        anchor.InsertBeforeSelf(new CommentRangeStart { Id = idText });
        paragraph.AppendChild(new CommentRangeEnd { Id = idText });
        paragraph.AppendChild(new Run(
            new RunProperties(new RunStyle { Val = "CommentReference" }),
            new CommentReference { Id = idText }));

        var main = _doc.MainDocumentPart ?? throw new InvalidOperationException("Document has no MainDocumentPart.");
        main.Document?.Save();
        _commentsPart.Comments?.Save();
    }

    private static WordprocessingCommentsPart EnsureCommentsPart(WordprocessingDocument doc)
    {
        var main = doc.MainDocumentPart ?? throw new InvalidOperationException("Document has no MainDocumentPart.");
        var commentsPart = main.WordprocessingCommentsPart;
        if (commentsPart is null)
        {
            commentsPart = main.AddNewPart<WordprocessingCommentsPart>();
            commentsPart.Comments = new Comments();
        }
        else if (commentsPart.Comments is null)
        {
            commentsPart.Comments = new Comments();
        }

        return commentsPart;
    }

    private static int GetNextCommentId(WordprocessingDocument doc, WordprocessingCommentsPart commentsPart)
    {
        var ids = new List<int>();

        if (commentsPart.Comments is not null)
        {
            ids.AddRange(commentsPart.Comments.Elements<Comment>()
                .Select(c => c.Id?.Value)
                .Where(v => !string.IsNullOrWhiteSpace(v))
                .Select(v => int.TryParse(v, out var parsed) ? parsed : -1)
                .Where(v => v >= 0));
        }

        var main = doc.MainDocumentPart ?? throw new InvalidOperationException("Document has no MainDocumentPart.");
        ids.AddRange(main.Document?.Descendants<CommentRangeStart>()
            .Select(c => c.Id?.Value)
            .Where(v => !string.IsNullOrWhiteSpace(v))
            .Select(v => int.TryParse(v, out var parsed) ? parsed : -1)
            .Where(v => v >= 0) ?? []);

        return ids.Count == 0 ? 0 : ids.Max() + 1;
    }

    private static OpenXmlElement EnsureParagraphHasAnchorRun(Paragraph paragraph)
    {
        var firstRun = paragraph.Elements<Run>().FirstOrDefault();
        if (firstRun is not null)
        {
            return firstRun;
        }

        var run = new Run(new Text(string.Empty));
        paragraph.AppendChild(run);
        return run;
    }
}

static class Backup
{
    public static string CreateSiblingBackup(string path, string label)
    {
        var source = Path.GetFullPath(path);
        var dir = Path.GetDirectoryName(source) ?? throw new InvalidOperationException("Path has no directory.");
        var file = Path.GetFileNameWithoutExtension(source);
        var ext = Path.GetExtension(source);
        var stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
        var backup = Path.Combine(dir, $"{file}.{label}-{stamp}{ext}");
        File.Copy(source, backup, overwrite: false);
        Console.WriteLine($"backup={backup}");
        return backup;
    }
}
