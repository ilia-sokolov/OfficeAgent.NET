using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAgent.Abstractions;
using OfficeAgent.Core;

namespace OfficeAgent.Bridge;

/// <summary>
/// The <c>officeagent</c> command line: the library operations on local files, one command per
/// job, for a person at a shell or an agent with no MCP client configured.
/// </summary>
/// <remarks>
/// <para>
/// Every command runs the same operations the library bridge serves, in process, so a command
/// refuses, validates and writes exactly as the Python library does. Nothing is written on a
/// failure, and a command that writes needs <c>-o OUT</c> or <c>--in-place</c>, so a forgotten
/// flag cannot overwrite the input.
/// </para>
/// <para>
/// Exit codes: 0 done; 1 refused, nothing written; 2 usage error; 3 the file cannot be read
/// (missing, encrypted, macro-enabled, damaged or not an Office file); 4 the write failed and
/// nothing was written; 5 the write's outcome is unknown. With <c>--json</c> the result is one
/// JSON object on stdout. An error is always one JSON object on stderr with the wire code.
/// </para>
/// </remarks>
internal static class CliHost
{
    /// <summary>Exit code: the command did what it was asked.</summary>
    public const int Done = 0;

    /// <summary>Exit code: validation refused the change; nothing was written.</summary>
    public const int Refused = 1;

    /// <summary>Exit code: the command line was wrong.</summary>
    public const int Usage = 2;

    /// <summary>Exit code: an input file could not be read.</summary>
    public const int Unreadable = 3;

    /// <summary>Exit code: the write failed and nothing was written.</summary>
    public const int Failed = 4;

    /// <summary>Exit code: the write began and its outcome is unknown.</summary>
    public const int OutcomeUnknown = 5;

    internal const string HelpText = """
        officeagent: edit existing Word, PowerPoint and Excel files from the command line.

        Common jobs:
          officeagent replace contract.docx "30 days" "45 days" --track -o contract-v2.docx
          officeagent fill letter.dotx --set ClientName="Northwind" --set Date=2026-12-08 -o letter.docx
          officeagent comment contract.docx "indemnify" "Check with Legal." --in-place
          officeagent refresh report.docx numbers.xlsx -o report-december.docx

        Commands:
          inspect FILE                          paragraphs with their ids, fields, sheets and slides
          find FILE TEXT [--whole-word] [--case-sensitive] [--regex]
          replace FILE FIND WITH [--all] [--track] [--author NAME]   (-o OUT | --in-place) [--dry-run]
          comment FILE FIND TEXT [--author NAME]                     (-o OUT | --in-place) [--dry-run]
          fill FILE --set FIELD=VALUE ...                            (-o OUT | --in-place) [--dry-run]
          apply FILE PLAN.json|- [--track] [--author NAME]           (-o OUT | --in-place) [--dry-run]
          preview FILE PLAN.json|-              what apply would change; writes nothing
          refresh DOC WORKBOOK                                       (-o OUT | --in-place) [--dry-run]
          compare OLD NEW                       differences between two Word documents
          create OUT [--template FILE]          a new document, blank or from a template
          list FOLDER [--recursive]             the Word, PowerPoint and Excel files in a folder
          templates FOLDER [--recursive]        the .dotx, .potx and .xltx templates in a folder
          ops [NAME]                            the plan operations, or one operation's fields

        Every command takes --json for one JSON object on stdout. Nothing is written on a failure.
        Exit codes: 0 done, 1 refused, 2 usage, 3 unreadable file, 4 write failed, 5 outcome unknown.
        Plans: docs/document-plans.md. The same plans work in apply as in the MCP edit_document tool.
        """;

    /// <summary>JSON for people and agents to read: quotes and accents as they are.</summary>
    private static readonly JsonSerializerOptions Output = new()
    {
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };

    private static readonly string[] OfficeExtensions =
        { ".docx", ".dotx", ".pptx", ".potx", ".xlsx", ".xltx" };

    /// <summary>Runs one command and returns its exit code.</summary>
    public static async Task<int> RunAsync(string[] args, TextWriter stdout, TextWriter stderr, TextReader? stdin = null)
    {
        if (args.Length == 0 || args[0] is "help" or "--help" or "-h")
        {
            stdout.WriteLine(HelpText);
            return args.Length == 0 ? Usage : Done;
        }

        CommandLine line;
        try
        {
            line = CommandLine.Parse(args);
        }
        catch (UsageException ex)
        {
            return Error(stderr, Usage, "usage", ex.Message);
        }

        using var operations = new BridgeOperations(new BridgeWriter(Stream.Null), legacy: true);
        var session = new Session(operations);
        try
        {
            return line.Command switch
            {
                "inspect" => await InspectAsync(line, session, stdout).ConfigureAwait(false),
                "find" => await FindAsync(line, session, stdout).ConfigureAwait(false),
                "replace" => await EditAsync(line, session, stdout, stderr, ReplacePlan(line), track: line.Has("--track")).ConfigureAwait(false),
                "comment" => await EditAsync(line, session, stdout, stderr, CommentPlan(line), track: false).ConfigureAwait(false),
                "fill" => await EditAsync(line, session, stdout, stderr, FillPlan(line), track: false).ConfigureAwait(false),
                "apply" => await EditAsync(line, session, stdout, stderr, ReadPlan(line, stdin), track: line.Has("--track")).ConfigureAwait(false),
                "preview" => await EditAsync(line.WithFlag("--dry-run"), session, stdout, stderr, ReadPlan(line, stdin), track: line.Has("--track")).ConfigureAwait(false),
                "refresh" => await RefreshAsync(line, session, stdout, stderr).ConfigureAwait(false),
                "compare" => await CompareAsync(line, session, stdout, stderr).ConfigureAwait(false),
                "create" => await CreateAsync(line, operations, stdout).ConfigureAwait(false),
                "list" => List(line, stdout, templatesOnly: false),
                "templates" => List(line, stdout, templatesOnly: true),
                "ops" => Operations(line, stdout),
                _ => throw new UsageException($"'{line.Command}' is not a command. Run officeagent --help for the list.")
            };
        }
        catch (UsageException ex)
        {
            return Error(stderr, Usage, "usage", ex.Message);
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            var (code, message, details) = BridgeErrors.Classify(ex);
            return Error(stderr, ExitCodeFor(code), code, message, details);
        }
    }

    /// <summary>The exit code an error code means.</summary>
    internal static int ExitCodeFor(string code) => code switch
    {
        ToolErrorCodes.OutcomeUnknown => OutcomeUnknown,
        ToolErrorCodes.NotFound or BridgeErrorCodes.UnsupportedFile or EncryptedDocumentException.Code
            or MacroEnabledDocumentException.Code or OpenXmlPackageRejectedException.Code
            or OpenXmlIngestionLimitException.Code => Unreadable,
        ToolErrorCodes.IOError or ToolErrorCodes.InternalError or ToolErrorCodes.VersionConflict
            or ToolErrorCodes.AlreadyExists or ToolErrorCodes.WriteRejected or ToolErrorCodes.AccessDenied => Failed,
        _ => Refused
    };

    // ── Commands ─────────────────────────────────────────────────────────

    private static async Task<int> InspectAsync(CommandLine line, Session session, TextWriter stdout)
    {
        var file = line.Positional(0, "FILE");
        line.Expect(1);
        var handle = await session.OpenAsync(file).ConfigureAwait(false);
        var inspected = await session.CallAsync("inspect", new JsonObject
        {
            ["handle"] = handle,
            ["options"] = new JsonObject { ["fidelity"] = "Content", ["maximumCells"] = 200 }
        }).ConfigureAwait(false);
        if (line.Json)
        {
            stdout.WriteLine(inspected.ToJsonString(Output));
            return Done;
        }

        var text = new StringBuilder();
        text.AppendLine($"{Path.GetFileName(file)} ({(string?)inspected["format"]})");
        foreach (var paragraph in (inspected["paragraphs"] as JsonArray ?? new JsonArray()).Take(500))
        {
            var content = (string?)paragraph?["text"];
            if (string.IsNullOrEmpty(content)) continue;
            text.AppendLine($"  {(string?)paragraph?["paraId"],-24} {Shorten(content, 100)}");
        }
        var fields = (inspected["structuralAnchors"] as JsonArray ?? new JsonArray())
            .Select(anchor => (string?)anchor?["tag"])
            .Where(tag => !string.IsNullOrEmpty(tag))
            .Distinct()
            .ToList();
        if (fields.Count > 0) text.AppendLine($"Fields: {string.Join(", ", fields)}");
        foreach (var sheet in inspected["worksheets"] as JsonArray ?? new JsonArray())
            text.AppendLine($"Sheet {(string?)sheet?["name"]} ({(string?)sheet?["dimension"] ?? "empty"})");
        foreach (var cell in (inspected["cells"] as JsonArray ?? new JsonArray()).Take(200))
        {
            var value = (string?)cell?["formattedValue"] ?? (string?)cell?["displayValue"] ?? (string?)cell?["rawValue"];
            if (!string.IsNullOrEmpty(value)) text.AppendLine($"  {(string?)cell?["anchor"]?["address"],-8} {Shorten(value!, 100)}");
        }
        stdout.Write(text.ToString());
        return Done;
    }

    private static async Task<int> FindAsync(CommandLine line, Session session, TextWriter stdout)
    {
        var file = line.Positional(0, "FILE");
        var pattern = line.Positional(1, "TEXT");
        line.Expect(2);
        var handle = await session.OpenAsync(file).ConfigureAwait(false);
        var found = await session.CallAsync("find", new JsonObject
        {
            ["handle"] = handle,
            ["query"] = new JsonObject
            {
                ["pattern"] = pattern,
                ["options"] = new JsonObject
                {
                    ["wholeWord"] = line.Has("--whole-word"),
                    ["caseSensitive"] = line.Has("--case-sensitive"),
                    ["regex"] = line.Has("--regex")
                }
            }
        }).ConfigureAwait(false);
        if (line.Json)
        {
            stdout.WriteLine(found.ToJsonString(Output));
            return Done;
        }
        var hits = found["hits"] as JsonArray ?? new JsonArray();
        stdout.WriteLine(hits.Count == 1 ? "1 match" : $"{hits.Count} matches");
        foreach (var hit in hits)
            stdout.WriteLine($"  {(string?)hit?["location"] ?? (string?)hit?["anchor"]?["paraId"]}: {Shorten((string?)hit?["context"] ?? string.Empty, 120)}");
        return Done;
    }

    /// <summary>Opens, previews or applies a plan, and saves unless it is a dry run.</summary>
    private static async Task<int> EditAsync(
        CommandLine line, Session session, TextWriter stdout, TextWriter stderr, JsonObject plan, bool track)
    {
        var file = line.Positional(0, "FILE");
        var dryRun = line.Has("--dry-run");
        var (output, inPlace) = Destination(line, dryRun);
        var author = line.Value("--author");

        var handle = await session.OpenAsync(file, track, author).ConfigureAwait(false);
        var outcome = await session.CallAsync(dryRun ? "preview" : "apply", new JsonObject
        {
            ["handle"] = handle,
            ["plan"] = plan
        }).ConfigureAwait(false);
        var report = outcome["report"] as JsonObject ?? new JsonObject();
        var valid = (bool?)report["isValid"] == true;
        if (!valid)
            return Refusal(stderr, report);

        JsonNode? saved = null;
        if (!dryRun)
            saved = await session.CallAsync("save", new JsonObject
            {
                ["handle"] = handle,
                ["path"] = inPlace ? null : output
            }).ConfigureAwait(false);

        if (line.Json)
        {
            stdout.WriteLine(new JsonObject
            {
                ["done"] = true,
                ["dryRun"] = dryRun,
                ["report"] = report.DeepClone(),
                ["saved"] = saved?.DeepClone()
            }.ToJsonString(Output));
            return Done;
        }

        foreach (var change in report["changes"] as JsonArray ?? new JsonArray())
            stdout.WriteLine(Describe(change));
        stdout.WriteLine(dryRun ? "Dry run: nothing was written." : $"Saved {(string?)saved?["path"]}");
        return Done;
    }

    private static async Task<int> RefreshAsync(CommandLine line, Session session, TextWriter stdout, TextWriter stderr)
    {
        var file = line.Positional(0, "DOC");
        var workbook = line.Positional(1, "WORKBOOK");
        line.Expect(2);
        var dryRun = line.Has("--dry-run");
        var (output, inPlace) = Destination(line, dryRun);

        var handle = await session.OpenAsync(file).ConfigureAwait(false);
        if (dryRun)
        {
            // A preview of a refresh is the binding list: what each marker would take.
            var preview = await session.CallAsync("refresh", new JsonObject
            {
                ["handle"] = handle,
                ["workbook"] = new JsonObject { ["path"] = Path.GetFullPath(workbook) }
            }).ConfigureAwait(false);
            return Bindings(line, stdout, stderr, preview, dryRun: true, saved: null);
        }

        var refreshed = await session.CallAsync("refresh", new JsonObject
        {
            ["handle"] = handle,
            ["workbook"] = new JsonObject { ["path"] = Path.GetFullPath(workbook) }
        }).ConfigureAwait(false);
        if ((bool?)refreshed["committed"] != true)
            return Bindings(line, stdout, stderr, refreshed, dryRun: false, saved: null);
        var saved = await session.CallAsync("save", new JsonObject
        {
            ["handle"] = handle,
            ["path"] = inPlace ? null : output
        }).ConfigureAwait(false);
        return Bindings(line, stdout, stderr, refreshed, dryRun: false, saved);
    }

    private static int Bindings(CommandLine line, TextWriter stdout, TextWriter stderr, JsonNode result, bool dryRun, JsonNode? saved)
    {
        var bindings = result["bindings"] as JsonArray ?? new JsonArray();
        var failed = bindings.Where(binding => (string?)binding?["errorCode"] is { Length: > 0 }).ToList();
        if (!dryRun && saved is null)
        {
            var errors = new JsonArray(failed.Select(binding => (JsonNode?)new JsonObject
            {
                ["code"] = (string?)binding?["errorCode"],
                ["message"] = (string?)binding?["message"]
            }).ToArray());
            if (errors.Count == 0)
                errors.Add(new JsonObject { ["code"] = DataRefreshErrorCodes.NoBindings, ["message"] = "The document has no bindings to refresh." });
            return Error(stderr, Refused, (string?)errors[0]?["code"] ?? "refused",
                "The refresh was refused; nothing was written.", new JsonObject { ["errors"] = errors });
        }

        if (line.Json)
        {
            stdout.WriteLine(new JsonObject
            {
                ["done"] = failed.Count == 0,
                ["dryRun"] = dryRun,
                ["bindings"] = bindings.DeepClone(),
                ["saved"] = saved?.DeepClone()
            }.ToJsonString(Output));
            return failed.Count == 0 ? Done : Refused;
        }
        foreach (var binding in bindings)
            stdout.WriteLine($"{(string?)binding?["kind"]} {(string?)binding?["marker"]} <- {(string?)binding?["reference"]}: " +
                             ((string?)binding?["errorCode"] is { Length: > 0 } code ? $"{code}: {(string?)binding?["message"]}" : (string?)binding?["summary"]));
        stdout.WriteLine(dryRun ? "Dry run: nothing was written." : $"Saved {(string?)saved?["path"]}");
        return failed.Count == 0 ? Done : Refused;
    }

    private static async Task<int> CompareAsync(CommandLine line, Session session, TextWriter stdout, TextWriter stderr)
    {
        var original = line.Positional(0, "OLD");
        var revised = line.Positional(1, "NEW");
        line.Expect(2);
        var compared = await session.CallAsync("compare", new JsonObject
        {
            ["original"] = new JsonObject { ["path"] = Path.GetFullPath(original) },
            ["revised"] = new JsonObject { ["path"] = Path.GetFullPath(revised) }
        }).ConfigureAwait(false);
        var diagnostics = compared["diagnostics"] as JsonArray ?? compared["Diagnostics"] as JsonArray ?? new JsonArray();
        var isComplete = compared["isComplete"]?.GetValue<bool?>() ?? compared["IsComplete"]?.GetValue<bool?>() ?? diagnostics.Count == 0;
        if (line.Json)
        {
            stdout.WriteLine(compared.ToJsonString(Output));
            return isComplete ? Done : Refused;
        }

        var changes = compared["changes"] as JsonArray ?? compared["differences"] as JsonArray ?? new JsonArray();
        if (!isComplete)
        {
            if (changes.Count == 0)
            {
                var message = DiagnosticMessage(diagnostics) ?? "The comparison did not run.";
                return Error(stderr, Refused,
                    (string?)diagnostics.FirstOrDefault()?["code"] ?? (string?)diagnostics.FirstOrDefault()?["Code"] ?? "refused",
                    message,
                    new JsonObject { ["diagnostics"] = diagnostics.DeepClone() });
            }

            stdout.WriteLine(changes.Count == 1 ? "1 difference" : $"{changes.Count} differences");
            foreach (var change in changes.Take(200))
                stdout.WriteLine(Describe(change));
            stdout.WriteLine("Comparison incomplete:");
            foreach (var message in DiagnosticMessages(diagnostics))
                stdout.WriteLine($"- {message}");
            return Refused;
        }

        stdout.WriteLine(changes.Count == 1 ? "1 difference" : $"{changes.Count} differences");
        foreach (var change in changes.Take(200))
            stdout.WriteLine(Describe(change));
        return Done;
    }

    private static async Task<int> CreateAsync(CommandLine line, BridgeOperations operations, TextWriter stdout)
    {
        var output = Path.GetFullPath(line.Positional(0, "OUT"));
        line.Expect(1);
        if (File.Exists(output))
            throw new BridgeException(ToolErrorCodes.AlreadyExists, $"{output} already exists. Nothing was written. Choose another name.");

        var template = line.Value("--template");
        var bytes = await operations.NewDocumentAsync(Path.GetFileName(output), template is null ? null : Path.GetFullPath(template))
            .ConfigureAwait(false);
        using (var stream = new FileStream(output, FileMode.CreateNew, FileAccess.Write))
            stream.Write(bytes, 0, bytes.Length);
        if (line.Json)
            stdout.WriteLine(new JsonObject { ["done"] = true, ["path"] = output, ["size"] = bytes.LongLength }.ToJsonString(Output));
        else
            stdout.WriteLine($"Created {output}");
        return Done;
    }

    private static int List(CommandLine line, TextWriter stdout, bool templatesOnly)
    {
        var folder = Path.GetFullPath(line.Positional(0, "FOLDER"));
        line.Expect(1);
        if (!Directory.Exists(folder))
            throw new BridgeException(ToolErrorCodes.NotFound, $"{folder} is not a folder.");
        var files = Directory.EnumerateFiles(folder, "*", line.Has("--recursive") ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly)
            .Where(path => OfficeExtensions.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase))
            .Where(path => !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
            .Where(path => !templatesOnly || IsTemplate(path))
            .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
            .ToList();
        if (line.Json)
        {
            stdout.WriteLine(new JsonObject
            {
                ["folder"] = folder,
                ["files"] = new JsonArray(files.Select(path => (JsonNode?)new JsonObject
                {
                    ["path"] = path,
                    ["name"] = Path.GetFileName(path),
                    ["size"] = new FileInfo(path).Length,
                    ["isTemplate"] = IsTemplate(path)
                }).ToArray())
            }.ToJsonString(Output));
            return Done;
        }
        foreach (var path in files) stdout.WriteLine(Path.GetRelativePath(folder, path));
        return Done;
    }

    private static bool IsTemplate(string path) =>
        Path.GetExtension(path).ToLowerInvariant() is ".dotx" or ".potx" or ".xltx";

    private static int Operations(CommandLine line, TextWriter stdout)
    {
        var name = line.Optional(0);
        line.Expect(name is null ? 0 : 1);
        if (name is null)
        {
            var verbs = PlanOperationJsonConverter.ByVerb.Keys.OrderBy(verb => verb, StringComparer.Ordinal).ToList();
            if (line.Json) stdout.WriteLine(new JsonArray(verbs.Select(verb => (JsonNode?)verb).ToArray()).ToJsonString(Output));
            else foreach (var verb in verbs) stdout.WriteLine(verb);
            return Done;
        }

        var match = PlanOperationJsonConverter.ByVerb.FirstOrDefault(pair => string.Equals(pair.Key, name, StringComparison.OrdinalIgnoreCase));
        if (match.Key is null)
            throw new UsageException($"'{name}' is not an operation. Run officeagent ops for the list.");
        var fields = match.Value.GetProperties()
            .Where(property => property.CanRead && property.DeclaringType != typeof(object))
            .Select(property => new { name = JsonNamingPolicy.CamelCase.ConvertName(property.Name), type = TypeName(property.PropertyType) })
            .ToList();
        if (line.Json)
        {
            stdout.WriteLine(JsonSerializer.Serialize(new { op = match.Key, fields }, Output));
            return Done;
        }
        stdout.WriteLine(match.Key);
        foreach (var field in fields) stdout.WriteLine($"  {field.name}: {field.type}");
        return Done;
    }

    // ── Plans the shortcut commands build ────────────────────────────────

    private static JsonObject ReplacePlan(CommandLine line)
    {
        var find = line.Positional(1, "FIND");
        var with = line.Positional(2, "WITH");
        line.Expect(3);
        var target = new JsonObject { ["find"] = find, ["caseSensitive"] = true };
        if (line.Has("--all")) target["match"] = "all";
        return Operations(new JsonObject { ["op"] = "changeText", ["target"] = target, ["with"] = with });
    }

    private static JsonObject CommentPlan(CommandLine line)
    {
        var find = line.Positional(1, "FIND");
        var text = line.Positional(2, "TEXT");
        line.Expect(3);
        var operation = new JsonObject
        {
            ["op"] = "comment",
            ["target"] = new JsonObject { ["find"] = find, ["caseSensitive"] = true },
            ["text"] = text
        };
        if (line.Value("--author") is { } author) operation["author"] = author;
        return Operations(operation);
    }

    private static JsonObject FillPlan(CommandLine line)
    {
        line.Expect(1);
        var values = line.Values("--set");
        if (values.Count == 0)
            throw new UsageException("fill needs at least one --set FIELD=VALUE. Run officeagent inspect FILE for the fields.");
        var operations = new List<JsonObject>();
        foreach (var pair in values)
        {
            var equals = pair.IndexOf('=');
            if (equals <= 0)
                throw new UsageException($"--set {pair} is not FIELD=VALUE.");
            operations.Add(new JsonObject
            {
                ["op"] = "fill",
                ["target"] = new JsonObject { ["tag"] = pair.Substring(0, equals) },
                ["value"] = pair.Substring(equals + 1)
            });
        }
        return Operations(operations.ToArray());
    }

    private static JsonObject ReadPlan(CommandLine line, TextReader? stdin)
    {
        var source = line.Positional(1, "PLAN.json");
        line.Expect(2);
        var json = source == "-"
            ? (stdin ?? Console.In).ReadToEnd()
            : File.ReadAllText(Path.GetFullPath(source));
        var node = JsonNode.Parse(json);
        return node switch
        {
            JsonObject plan => plan,
            JsonArray operations => new JsonObject { ["operations"] = operations.DeepClone() },
            _ => throw new JsonException("A plan is a JSON object with operations, or an array of operations.")
        };
    }

    private static JsonObject Operations(params JsonObject[] operations) =>
        new() { ["operations"] = new JsonArray(operations.Select(operation => (JsonNode?)operation).ToArray()) };

    // ── Output ───────────────────────────────────────────────────────────

    private static (string? Output, bool InPlace) Destination(CommandLine line, bool dryRun)
    {
        var output = line.Value("-o") ?? line.Value("--output");
        var inPlace = line.Has("--in-place");
        if (output is not null && inPlace)
            throw new UsageException("Give -o OUT or --in-place, not both.");
        if (!dryRun && output is null && !inPlace)
            throw new UsageException("This command writes a file: give -o OUT for a new file, or --in-place to change FILE itself. Add --dry-run to see the changes first.");
        return (output is null ? null : Path.GetFullPath(output), inPlace);
    }

    private static int Refusal(TextWriter stderr, JsonObject report)
    {
        var errors = report["errors"] as JsonArray ?? new JsonArray();
        var first = errors.FirstOrDefault();
        return Error(stderr, Refused,
            (string?)first?["code"] ?? "refused",
            (string?)first?["message"] ?? "The change was refused; nothing was written.",
            new JsonObject { ["errors"] = errors.DeepClone() });
    }

    private static int Error(TextWriter stderr, int exitCode, string code, string message, JsonNode? details = null)
    {
        stderr.WriteLine(new JsonObject
        {
            ["code"] = code,
            ["message"] = message,
            ["exitCode"] = exitCode,
            ["details"] = details?.DeepClone()
        }.ToJsonString(Output));
        return exitCode;
    }

    private static string Describe(JsonNode? change)
    {
        var verb = (string?)change?["verb"] ?? (string?)change?["kind"] ?? "change";
        var before = Shorten((string?)change?["before"] ?? string.Empty, 80);
        var after = Shorten((string?)change?["after"] ?? string.Empty, 80);
        return before.Length > 0 && after.Length > 0 ? $"{verb}: \"{before}\" -> \"{after}\""
            : after.Length > 0 ? $"{verb}: \"{after}\""
            : before.Length > 0 ? $"{verb}: \"{before}\" removed"
            : verb;
    }

    private static string? DiagnosticMessage(JsonArray diagnostics) =>
        DiagnosticMessages(diagnostics).FirstOrDefault();

    private static IEnumerable<string> DiagnosticMessages(JsonArray diagnostics)
    {
        foreach (var diagnostic in diagnostics)
        {
            var message = (string?)diagnostic?["message"] ?? (string?)diagnostic?["Message"];
            if (!string.IsNullOrWhiteSpace(message))
                yield return message;
        }
    }

    private static string Shorten(string text, int maximum)
    {
        var flat = text.Replace("\r", " ").Replace("\n", " ");
        return flat.Length <= maximum ? flat : flat.Substring(0, maximum) + "…";
    }

    private static string TypeName(Type type)
    {
        var underlying = Nullable.GetUnderlyingType(type) ?? type;
        if (underlying == typeof(string)) return "string";
        if (underlying == typeof(int) || underlying == typeof(long) || underlying == typeof(uint)) return "integer";
        if (underlying == typeof(double) || underlying == typeof(decimal)) return "number";
        if (underlying == typeof(bool)) return "boolean";
        if (underlying.IsEnum) return string.Join(" | ", Enum.GetNames(underlying));
        if (underlying.IsGenericType && underlying.GetGenericArguments().Length == 1 &&
            typeof(System.Collections.IEnumerable).IsAssignableFrom(underlying))
            return $"array of {TypeName(underlying.GetGenericArguments()[0])}";
        return underlying.Name;
    }

    // ── Plumbing ─────────────────────────────────────────────────────────

    /// <summary>The bridge operations, called in process with the same requests the protocol carries.</summary>
    private sealed class Session
    {
        private readonly BridgeOperations _operations;
        private readonly Dictionary<string, BridgeOperation> _byName =
            BridgeOperation.All.ToDictionary(operation => operation.Name, StringComparer.Ordinal);

        internal Session(BridgeOperations operations) => _operations = operations;

        internal async Task<JsonNode> CallAsync(string method, JsonObject parameters)
        {
            var result = await _byName[method].InvokeAsync(_operations, parameters).ConfigureAwait(false);
            return result is null
                ? new JsonObject()
                : JsonSerializer.SerializeToNode(result, result.GetType(), BridgeJson.Write) ?? new JsonObject();
        }

        internal async Task<string> OpenAsync(string path, bool track = false, string? author = null)
        {
            var request = new JsonObject
            {
                ["source"] = new JsonObject { ["path"] = Path.GetFullPath(path) },
                ["trackChanges"] = track
            };
            if (author is not null) request["author"] = author;
            var opened = await CallAsync("open", request).ConfigureAwait(false);
            return (string)opened["handle"]!;
        }
    }

    private sealed class UsageException : Exception
    {
        internal UsageException(string message) : base(message) { }
    }

    /// <summary>A parsed command line: the command, its positional arguments, and its options.</summary>
    private sealed class CommandLine
    {
        private static readonly HashSet<string> Valued = new(StringComparer.Ordinal)
        {
            "-o", "--output", "--author", "--set", "--template"
        };

        private static readonly HashSet<string> Switches = new(StringComparer.Ordinal)
        {
            "--json", "--dry-run", "--in-place", "--all", "--track", "--whole-word", "--case-sensitive", "--regex", "--recursive"
        };

        private readonly List<string> _positional = new();
        private readonly Dictionary<string, List<string>> _values = new(StringComparer.Ordinal);
        private readonly HashSet<string> _switches = new(StringComparer.Ordinal);

        internal string Command { get; private set; } = string.Empty;

        internal bool Json => Has("--json");

        internal static CommandLine Parse(string[] args)
        {
            var line = new CommandLine { Command = args[0].ToLowerInvariant() };
            for (var i = 1; i < args.Length; i++)
            {
                var arg = args[i];
                if (Valued.Contains(arg))
                {
                    if (i + 1 >= args.Length) throw new UsageException($"{arg} needs a value.");
                    if (!line._values.TryGetValue(arg, out var list)) line._values[arg] = list = new List<string>();
                    list.Add(args[++i]);
                }
                else if (Switches.Contains(arg)) line._switches.Add(arg);
                else if (arg.StartsWith("--", StringComparison.Ordinal)) throw new UsageException($"{arg} is not an option. Run officeagent --help.");
                else line._positional.Add(arg);
            }
            return line;
        }

        internal CommandLine WithFlag(string flag)
        {
            _switches.Add(flag);
            return this;
        }

        internal bool Has(string flag) => _switches.Contains(flag);

        internal string? Value(string option) => _values.TryGetValue(option, out var list) ? list[list.Count - 1] : null;

        internal IReadOnlyList<string> Values(string option) => _values.TryGetValue(option, out var list) ? list : Array.Empty<string>();

        internal string Positional(int index, string name) =>
            index < _positional.Count ? _positional[index] : throw new UsageException($"{Command} needs {name}. Run officeagent --help.");

        internal string? Optional(int index) => index < _positional.Count ? _positional[index] : null;

        internal void Expect(int count)
        {
            if (_positional.Count > count)
                throw new UsageException($"{Command} takes {count} argument{(count == 1 ? "" : "s")}; '{_positional[count]}' is one too many. Quote text that has spaces.");
        }
    }
}
