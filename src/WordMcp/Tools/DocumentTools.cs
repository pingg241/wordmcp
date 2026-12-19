using System.Runtime.InteropServices;
using System.Text;
using ModelContextProtocol.Server;
using WordMcp.Com;
using WordMcp.OpenXml;

namespace WordMcp.Tools;

[McpServerToolType]
public sealed class DocumentTools(WordSession word)
{
    [McpServerTool(Name = "list_documents", ReadOnly = true)]
    [Description("List the documents open in Word (all Word windows), with page counts and which one is current.")]
    public Task<string> ListDocuments(CancellationToken cancellationToken = default)
    {
        if (!WordInstances.IsRunning())
        {
            return Task.FromResult("Word is not running. Use open_document or create_document.");
        }

        return word.RunAsync(app =>
        {
            var documents = WordSession.AllDocuments();
            if (documents.Count == 0)
            {
                return "Word is running but no document is open.";
            }

            var list = documents.Select((d, i) => new
            {
                index = i + 1,
                name = Wd.Name(d) is { Length: > 0 } name ? name : $"#{i + 1} (unnamed; pass document=\"#{i + 1}\")",
                path = string.IsNullOrEmpty(d.Path) ? null : d.FullName,
                current = word.IsCurrent(d) ? true : (bool?)null,
                saved = d.Saved,
                readOnly = d.ReadOnly ? true : (bool?)null,
                pages = Wd.Try(() => d.ComputeStatistics(Word.WdStatistic.wdStatisticPages)),
            });
            return Json.Serialize(new { documents = list });
        }, cancellationToken, launch: false);
    }

    [McpServerTool(Name = "open_document")]
    [Description("Open a document (.docx, .doc, .rtf, .odt, .txt, .html, .pdf …) in Word and make it current. If it is already open it is just made current.")]
    public Task<string> OpenDocument(
        [Description("File path.")] string path,
        [Description("Open read-only.")] bool readOnly = false,
        [Description("Password for an encrypted document.")] string? password = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(app =>
        {
            var full = Wd.FullPath(path);
            var existing = WordSession.AllDocuments().FirstOrDefault(d => string.Equals(d.FullName, full, StringComparison.OrdinalIgnoreCase));
            var document = existing ?? app!.Documents.Open(full, ConfirmConversions: false, ReadOnly: readOnly, AddToRecentFiles: false,
                PasswordDocument: password ?? (object)Type.Missing, Visible: true);
            document.Application.Visible = true;
            Wd.Try(() =>
            {
                document.Activate();
                return true;
            });
            word.SetCurrent(document);
            return $"{(existing != null ? "Already open" : "Opened")}: {document.FullName} ({Summary(document)}).";
        }, cancellationToken, timeout: TimeSpan.FromSeconds(120));

    [McpServerTool(Name = "create_document")]
    [Description("Create a new document (optionally from a .dotx/.docx template) and make it current. Give `path` to save it right away. New to this server? Read get_guide first (notation, locations).")]
    public Task<string> CreateDocument(
        [Description("Template file (.dotx/.dotm/.docx) to base the document on; default is Normal.")] string? template = null,
        [Description("Save the new document to this path (.docx).")] string? path = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(app =>
        {
            var document = template == null ? app!.Documents.Add() : app!.Documents.Add(Wd.FullPath(template, "Template"));
            document.Application.Visible = true;
            Wd.Try(() =>
            {
                document.Activate();
                return true;
            });
            if (path != null)
            {
                var full = Path.GetFullPath(path);
                Directory.CreateDirectory(Path.GetDirectoryName(full)!);
                document.SaveAs2(full, Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
            }

            word.SetCurrent(document);
            return $"Created {document.FullName}.";
        }, cancellationToken);

    [McpServerTool(Name = "save_document")]
    [Description("Save the document. Without `path` saves in place. With `path` saves as / exports by extension: .docx .docm .doc .dotx .rtf .odt .txt .html " +
        ".xml (flat) keep editing the new file; .pdf .xps .md are exports and the document keeps its current file.")]
    public Task<string> SaveDocument(
        [Description("Target path; the extension picks the format.")] string? path = null,
        [Description("For PDF: create PDF bookmarks from headings.")] bool bookmarks = true,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            if (path == null)
            {
                if (string.IsNullOrEmpty(d.Path))
                {
                    throw new McpException("The document has never been saved; pass `path`.");
                }

                d.Save();
                return $"Saved {d.FullName}.";
            }

            var full = Path.GetFullPath(path);
            Directory.CreateDirectory(Path.GetDirectoryName(full)!);
            var extension = Path.GetExtension(full).ToLowerInvariant();
            switch (extension)
            {
                case ".pdf" or ".xps":
                    d.ExportAsFixedFormat(full, extension == ".pdf" ? Word.WdExportFormat.wdExportFormatPDF : Word.WdExportFormat.wdExportFormatXPS,
                        OpenAfterExport: false, OptimizeFor: Word.WdExportOptimizeFor.wdExportOptimizeForPrint,
                        CreateBookmarks: bookmarks ? Word.WdExportCreateBookmarks.wdExportCreateHeadingBookmarks : Word.WdExportCreateBookmarks.wdExportCreateNoBookmarks,
                        DocStructureTags: true, BitmapMissingFonts: true);
                    return $"Exported {full} ({new FileInfo(full).Length / 1024} KB).";
                case ".md" or ".markdown":
                    var model = Wd.Read(d);
                    var markdown = MarkdownExport.Render(model, new MarkdownExport.Options(MaxChars: int.MaxValue, Tags: false)).Text;
                    File.WriteAllText(full, markdown + "\n", new UTF8Encoding(false));
                    return $"Exported {full} as markdown ({markdown.Length} characters; images and charts are left as placeholders).";
            }

            var format = extension switch
            {
                ".docx" => Word.WdSaveFormat.wdFormatXMLDocument,
                ".docm" => Word.WdSaveFormat.wdFormatXMLDocumentMacroEnabled,
                ".doc" => Word.WdSaveFormat.wdFormatDocument97,
                ".dotx" => Word.WdSaveFormat.wdFormatXMLTemplate,
                ".dotm" => Word.WdSaveFormat.wdFormatXMLTemplateMacroEnabled,
                ".rtf" => Word.WdSaveFormat.wdFormatRTF,
                ".txt" => Word.WdSaveFormat.wdFormatUnicodeText,
                ".htm" or ".html" => Word.WdSaveFormat.wdFormatFilteredHTML,
                ".mht" or ".mhtml" => Word.WdSaveFormat.wdFormatWebArchive,
                ".odt" => Word.WdSaveFormat.wdFormatOpenDocumentText,
                ".xml" => Word.WdSaveFormat.wdFormatFlatXML,
                _ => throw new McpException($"Unsupported extension '{extension}'. Use .docx .docm .doc .dotx .rtf .odt .txt .html .xml .pdf .xps or .md."),
            };
            d.SaveAs2(full, format, AddToRecentFiles: false, Encoding: extension == ".txt" ? Microsoft.Office.Core.MsoEncoding.msoEncodingUTF8 : Type.Missing);
            return $"Saved as {d.FullName}.";
        }, cancellationToken, timeout: TimeSpan.FromSeconds(180));

    [McpServerTool(Name = "close_document", Destructive = true)]
    [Description("Close the document. Refuses to drop unsaved changes unless save=true (save first) or discard=true.")]
    public Task<string> CloseDocument(
        [Description("Save before closing.")] bool save = false,
        [Description("Close without saving, losing unsaved changes.")] bool discard = false,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var name = string.IsNullOrEmpty(d.Path) ? Wd.Name(d) : d.FullName;
            name = name.Length > 0 ? name : "the unnamed document";
            if (!d.Saved && !save && !discard)
            {
                throw new McpException($"'{Wd.Name(d)}' has unsaved changes. Pass save=true to save them or discard=true to drop them.");
            }

            if (save && string.IsNullOrEmpty(d.Path))
            {
                throw new McpException("The document has never been saved; call save_document with a path first.");
            }

            d.Close(save ? Word.WdSaveOptions.wdSaveChanges : Word.WdSaveOptions.wdDoNotSaveChanges);
            return $"Closed {name}.";
        }, cancellationToken);

    [McpServerTool(Name = "get_document_info", ReadOnly = true)]
    [Description("Statistics and settings of the document: pages, words, sections, tables, images, comments, revisions, track changes, page setup, properties.")]
    public Task<string> GetDocumentInfo(
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var setup = d.Sections[1].PageSetup;
            string? Property(string name) => Wd.Try(() =>
            {
                dynamic properties = d.BuiltInDocumentProperties;
                return properties[name].Value?.ToString() as string;
            });

            var info = new
            {
                name = Wd.Name(d),
                path = string.IsNullOrEmpty(d.Path) ? null : d.FullName,
                saved = d.Saved,
                pages = d.ComputeStatistics(Word.WdStatistic.wdStatisticPages),
                words = d.ComputeStatistics(Word.WdStatistic.wdStatisticWords),
                characters = d.ComputeStatistics(Word.WdStatistic.wdStatisticCharacters),
                paragraphs = d.Paragraphs.Count,
                sections = d.Sections.Count,
                tables = d.Tables.Count,
                inlineShapes = d.InlineShapes.Count,
                floatingShapes = d.Shapes.Count,
                equations = d.OMaths.Count,
                comments = d.Comments.Count,
                footnotes = d.Footnotes.Count,
                endnotes = d.Endnotes.Count,
                bookmarks = d.Bookmarks.Count,
                fields = d.Fields.Count,
                revisions = d.Revisions.Count,
                trackChanges = d.TrackRevisions,
                tablesOfContents = d.TablesOfContents.Count,
                pageSetup = new
                {
                    paper = $"{Wd.Round(setup.PageWidth)}×{Wd.Round(setup.PageHeight)}pt",
                    orientation = setup.Orientation == Word.WdOrientation.wdOrientLandscape ? "landscape" : "portrait",
                    margins = new { top = Wd.Round(setup.TopMargin), bottom = Wd.Round(setup.BottomMargin), left = Wd.Round(setup.LeftMargin), right = Wd.Round(setup.RightMargin) },
                    columns = setup.TextColumns.Count,
                },
                properties = new
                {
                    title = Property("Title"),
                    subject = Property("Subject"),
                    author = Property("Author"),
                    keywords = Property("Keywords"),
                    company = Property("Company"),
                },
                template = Wd.Try(() => ((Word.Template)d.get_AttachedTemplate()).Name),
                compatibilityMode = Wd.Try(() => d.CompatibilityMode),
            };
            return Json.Serialize(info);
        }, cancellationToken);

    [McpServerTool(Name = "set_document_properties")]
    [Description("Set document properties shown in File > Info and in PDF metadata: title, subject, author, keywords, comments, category, company, manager.")]
    public Task<string> SetDocumentProperties(
        string? title = null,
        string? subject = null,
        string? author = null,
        string? keywords = null,
        string? comments = null,
        string? category = null,
        string? company = null,
        string? manager = null,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            dynamic properties = d.BuiltInDocumentProperties;
            var changed = new List<string>();
            foreach (var (name, value) in new[]
                     {
                         ("Title", title), ("Subject", subject), ("Author", author), ("Keywords", keywords), ("Comments", comments),
                         ("Category", category), ("Company", company), ("Manager", manager),
                     })
            {
                if (value != null)
                {
                    properties[name].Value = value;
                    changed.Add(name.ToLowerInvariant());
                }
            }

            return changed.Count == 0 ? "Nothing to change." : $"Set {string.Join(", ", changed)}.";
        }, cancellationToken, undo: "document properties");

    [McpServerTool(Name = "undo")]
    [Description("Undo (or redo) the last changes in Word. Every tool call that changes the document is one undo step, so times=1 reverts the last call.")]
    public Task<string> Undo(
        [Description("How many steps.")] int times = 1,
        [Description("Redo instead of undo.")] bool redo = false,
        [Description(Params.Document)] string? document = null,
        CancellationToken cancellationToken = default) =>
        word.RunAsync(document, d =>
        {
            var count = 0;
            for (var i = 0; i < Math.Max(1, times); i++)
            {
                if (!(redo ? d.Redo() : d.Undo()))
                {
                    break;
                }

                count++;
            }

            return count == 0 ? $"Nothing to {(redo ? "redo" : "undo")}." : $"{(redo ? "Redid" : "Undid")} {count} step(s). Now {Summary(d)}.";
        }, cancellationToken);

    internal static string Summary(Word.Document d) =>
        $"{Wd.Try(() => d.ComputeStatistics(Word.WdStatistic.wdStatisticPages))} pages, {d.Paragraphs.Count} paragraphs, {d.Tables.Count} tables";
}
