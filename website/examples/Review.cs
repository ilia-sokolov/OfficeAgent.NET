#:property PublishAot=false
#:package OfficeAgent.Core@1.4.1
#:package OfficeAgent.Word@1.4.1

using OfficeAgent.Abstractions;
using OfficeAgent.Core;
using OfficeAgent.Word;

const string source = "services-agreement.docx";
const string destination = "reviewed.docx";
using var stream = new MemoryStream(await File.ReadAllBytesAsync(source), writable: false);
var file = new StreamHandle(stream, source);
var client = new OfficeAgentClient(new WordModule());
var inspection = await client.InspectAsync(file);

async Task<Anchor> Unique(string phrase)
{
    var hits = await client.FindAsync(file, new FindQuery(phrase));
    if (hits.Count != 1)
        throw new InvalidOperationException($"Expected one match for '{phrase}', found {hits.Count}.");
    return hits.Single().Anchor;
}

var plan = new DocumentPlan
{
    Snapshot = inspection.Snapshot,
    Revision = new RevisionMetadata { Author = "Legal review" },
    Operations = new PlanOperation[]
    {
        new ChangeTextOp
        {
            Target = await Unique("thirty days"),
            With = "forty-five days",
            Mode = ChangeMode.Tracked
        },
        new CommentOp
        {
            Target = await Unique("each undisputed invoice"),
            Author = "Legal review",
            Text = "Can we agree on 45 days?"
        }
    }
};

var preview = await client.PreviewAsync(file, plan);
if (!preview.IsValid)
    throw new InvalidOperationException(string.Join("\n", preview.Errors.Select(e => e.Message)));
foreach (var change in preview.Changes)
    Console.WriteLine($"{change.Verb}: {change.Before} -> {change.After}");

using var result = await client.CommitAsync(file, plan);
if (!result.Committed)
    throw new InvalidOperationException(string.Join("\n", result.Report.Errors.Select(e => e.Message)));

var bytes = result.ToBytes();
await using (var output = new FileStream(destination, FileMode.CreateNew, FileAccess.Write))
    await output.WriteAsync(bytes);
Console.WriteLine($"Saved {destination}");
