using ModelContextProtocol.Server;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class ReviewTools(WordSession word)
{
    [McpServerTool(Name = "list_comments", ReadOnly = true)]
    [Description("List comments with their author, date, the text they are attached to, resolved state and replies. Numbers match comment:N locations.")]
    public Task<string> ListComments(
        [Description("Only comments inside this location.")] string? location = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var scope = location == null ? null : new Locator(d).Resolve(location).Range;
            var items = new List<object>();
            var comments = d.Comments;
            for (var i = 1; i <= comments.Count; i++)
            {
                var c = comments[i];
                if (Wd.Try(() => c.Ancestor) != null)
                {
                    continue;
                }

                var anchor = c.Scope;
                if (scope != null && (anchor.End < scope.Start || anchor.Start > scope.End))
                {
                    continue;
                }

                var replies = new List<object>();
                var children = Wd.Try(() => c.Replies);
                for (var r = 1; r <= (children?.Count ?? 0); r++)
                {
                    var reply = children![r];
                    replies.Add(new { comment = reply.Index, author = reply.Author, date = reply.Date.ToString("yyyy-MM-dd HH:mm"), text = Wd.CleanText(reply.Range.Text) });
                }

                items.Add(new
                {
                    comment = i,
                    author = c.Author,
                    date = c.Date.ToString("yyyy-MM-dd HH:mm"),
                    paragraph = Wd.ParagraphIndexAt(d, anchor.Start),
                    on = Wd.Truncate(Wd.CleanText(anchor.Text), 200),
                    text = Wd.CleanText(c.Range.Text),
                    resolved = Wd.Try(() => c.Done) ? true : (bool?)null,
                    replies = replies.Count > 0 ? replies : null,
                });
            }

            return Json.Serialize(new { count = items.Count, comments = items });
        }, cancellationToken);

    [McpServerTool(Name = "add_comment")]
    [Description("Attach a comment to text (e.g. text:\"exact words\", p:12, table:1). Use it to suggest changes without editing.")]
    public Task<string> AddComment(
        [Description(Params.Location)] string location,
        [Description("Comment text.")] string text,
        [Description("Author name shown in Word (default: Word's user name).")] string? author = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var targets = new Locator(d).ResolveAll(location);
            var numbers = new List<int>();
            foreach (var target in targets)
            {
                var comment = d.Comments.Add(target.Range, text);
                if (author != null)
                {
                    comment.Author = author;
                    comment.Initial = new string(author.Where(char.IsLetterOrDigit).Take(2).ToArray());
                }

                numbers.Add(comment.Index);
            }

            Wd.Reveal(targets[0].Range);
            return $"Added comment {string.Join(", ", numbers)} on {targets[0].Label}{(targets.Count > 1 ? $" and {targets.Count - 1} more" : "")}.";
        }, cancellationToken, undo: "add comment");

    [McpServerTool(Name = "update_comment")]
    [Description("Reply to, edit, resolve/reopen or delete a comment (comment number from list_comments or read_document); comment=\"all\" with delete=true removes every comment.")]
    public Task<string> UpdateComment(
        [Description("Comment number, or \"all\" (delete/resolve only).")] string comment,
        [Description("Add a reply with this text.")] string? reply = null,
        [Description("Replace the comment's text.")] string? text = null,
        [Description("true marks it resolved, false reopens it.")] bool? resolved = null,
        [Description("Delete the comment and its replies.")] bool delete = false,
        [Description("Author for the reply (default: Word's user name).")] string? author = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var comments = d.Comments;
            if (comment.Trim().Equals("all", StringComparison.OrdinalIgnoreCase))
            {
                var count = comments.Count;
                if (delete)
                {
                    d.DeleteAllComments();
                    return $"Deleted all {count} comment(s).";
                }

                if (resolved is { } all)
                {
                    for (var i = 1; i <= count; i++)
                    {
                        Wd.Try(() => comments[i].Done = all);
                    }

                    return $"Marked {count} comment(s) {(all ? "resolved" : "open")}.";
                }

                throw new McpException("comment=\"all\" works with delete=true or resolved.");
            }

            if (!int.TryParse(comment, out var number) || number < 1 || number > comments.Count)
            {
                throw new McpException($"Comment {comment} does not exist; the document has {comments.Count}.");
            }

            var c = comments[number];
            var done = new List<string>();
            if (delete)
            {
                c.DeleteRecursively();
                return $"Deleted comment {number}.";
            }

            if (text != null)
            {
                c.Range.Text = text;
                done.Add("edited");
            }

            if (reply != null)
            {
                var added = c.Replies.Add(c.Scope, reply);
                if (author != null)
                {
                    added.Author = author;
                }

                done.Add($"replied (comment {added.Index})");
            }

            if (resolved is { } r)
            {
                c.Done = r;
                done.Add(r ? "resolved" : "reopened");
            }

            return done.Count == 0 ? "Nothing to change." : $"Comment {number}: {string.Join(", ", done)}.";
        }, cancellationToken, undo: "comment");

    [McpServerTool(Name = "track_changes")]
    [Description("Turn tracked changes (revision marks) on or off. While on, every edit — including this server's — is recorded for review.")]
    public Task<string> TrackChanges(
        [Description("true = start tracking, false = stop.")] bool enabled,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            d.TrackRevisions = enabled;
            return $"Track changes is {(enabled ? "on" : "off")}; the document has {d.Revisions.Count} revision(s).";
        }, cancellationToken);

    [McpServerTool(Name = "list_revisions", ReadOnly = true)]
    [Description("List tracked changes: type (insert, delete, format …), author, date, paragraph and the changed text.")]
    public Task<string> ListRevisions(
        [Description("Only revisions inside this location.")] string? location = null,
        [Description("Maximum number to list.")] int maxResults = 200,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var revisions = location == null ? d.Revisions : new Locator(d).Resolve(location).Range.Revisions;
            var items = new List<object>();
            var count = revisions.Count;
            for (var i = 1; i <= count && items.Count < maxResults; i++)
            {
                var r = revisions[i];
                items.Add(new
                {
                    revision = i,
                    type = r.Type.ToString().Replace("wdRevision", "").Replace("wd", "").ToLowerInvariant(),
                    author = r.Author,
                    date = Wd.Try(() => r.Date.ToString("yyyy-MM-dd HH:mm")),
                    paragraph = Wd.ParagraphIndexAt(d, r.Range.Start),
                    text = Wd.Truncate(Wd.CleanText(r.Range.Text), 200),
                    format = Wd.Try(() => r.FormatDescription) is { Length: > 0 } f ? f : null,
                });
            }

            return Json.Serialize(new { count, revisions = items, truncated = count > items.Count ? true : (bool?)null });
        }, cancellationToken);

    [McpServerTool(Name = "review_revisions", Destructive = true)]
    [Description("Accept or reject tracked changes: all of them, those in a location, those by one author, or specific revision numbers from list_revisions.")]
    public Task<string> ReviewRevisions(
        [Description("accept | reject")] string action,
        [Description("Only inside this location (default: whole document).")] string? location = null,
        [Description("Only this author's changes.")] string? author = null,
        [Description("Specific revision numbers (from list_revisions).")] int[]? revisions = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var accept = action.Trim().ToLowerInvariant() switch
            {
                "accept" => true,
                "reject" => false,
                _ => throw new McpException($"Invalid action '{action}'. Use accept or reject."),
            };
            var all = location == null ? d.Revisions : new Locator(d).Resolve(location).Range.Revisions;
            var chosen = new List<Word.Revision>();
            if (revisions != null)
            {
                chosen.AddRange(revisions.Select(n => n >= 1 && n <= all.Count ? all[n] : throw new McpException($"Revision {n} does not exist; there are {all.Count}.")));
            }
            else if (author != null)
            {
                for (var i = 1; i <= all.Count; i++)
                {
                    if (string.Equals(all[i].Author, author, StringComparison.OrdinalIgnoreCase))
                    {
                        chosen.Add(all[i]);
                    }
                }
            }
            else
            {
                var count = all.Count;
                if (accept)
                {
                    all.AcceptAll();
                }
                else
                {
                    all.RejectAll();
                }

                return $"{(accept ? "Accepted" : "Rejected")} {count} revision(s); {d.Revisions.Count} left in the document.";
            }

            // 倒序处理，前面的编号不受影响
            foreach (var revision in chosen.AsEnumerable().Reverse())
            {
                if (accept)
                {
                    revision.Accept();
                }
                else
                {
                    revision.Reject();
                }
            }

            return $"{(accept ? "Accepted" : "Rejected")} {chosen.Count} revision(s); {d.Revisions.Count} left in the document.";
        }, cancellationToken, undo: "review revisions");
}
