using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Microsoft.Office.Interop.OneNote;
using Serilog;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml.Linq;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    /// <summary>
    /// Base class for Export Service.
    /// Contains all shared logic between exporter of different formats.
    /// Abstract methods needs to be implemented by each exporter
    /// </summary>
    public abstract class ExportServiceBase : IExportService
    {
        protected abstract string ExportFormatCode { get; }

        protected static string GetNotebookFolderPath(Notebook notebook)
            => Path.Combine(notebook.ExportFolder, notebook.GetNotebookPath());

        /// <summary>
        /// Return location in the export folder of an attachment file
        /// </summary>
        /// <param name="page"></param>
        /// <param name="attachId">Id of the attachment</param>
        /// <param name="oneNoteFilePath">Original file path of the file in OneNote</param>
        /// <returns></returns>
        protected abstract string GetAttachmentFilePath(Attachement attachment);

        /// <summary>
        /// Get the md reference to the attachment
        /// </summary>
        /// <param name="attachment"></param>
        /// <returns></returns>
        protected abstract string GetAttachmentMdReference(Attachement attachment);

        protected abstract string GetResourceFolderPath(Page node);

        protected abstract string GetPageMdFilePath(Page page);


        public NotebookExportResult ExportNotebook(Notebook notebook, string sectionNameFilter = "", string pageNameFilter = "")
        {
            notebook.ExportFolder = @$"{Localizer.GetString("ExportFolder")}\{ExportFormatCode}\{notebook.GetNotebookPath()}-{DateTime.Now:yyyyMMdd HH-mm}";
            CleanUpFolder(notebook);

            // Initialize hierarchy of the notebook from OneNote APIs
            try
            {
                OneNoteApp.Instance.FillNodebookTree(notebook);
            }
            catch (Exception ex)
            {
                return new NotebookExportResult
                {
                    NoteBookExportErrorCode = "ErrorDuringNotebookProcessingNbTree",
                    NoteBookExportErrorMessage = string.Format(Localizer.GetString("ErrorDuringNotebookProcessingNbTree"),
                        notebook.Title, notebook.Id, ex.Message)
                };
            }

            return ExportNotebookInTargetFormat(notebook, sectionNameFilter, pageNameFilter);
        }

        public abstract NotebookExportResult ExportNotebookInTargetFormat(Notebook notebook, string sectionNameFilter = "", string pageNameFilter = "");

        private static void CleanUpFolder(Notebook notebook)
        {
            // Cleanup Notebook export folder
            DirectoryHelper.ClearFolder(GetNotebookFolderPath(notebook));

            // Cleanup temp folder
            DirectoryHelper.ClearFolder(GetTmpFolder(notebook));
        }

        protected abstract void PrepareFolders(Page page);

        protected static string GetTmpFolder(Node node)
            => Path.Combine(Path.GetTempPath(), node.GetNotebookPath());

        /// <summary>
        /// Export a Page and its attachments
        /// </summary>
        /// <param name="page"></param>
        /// <param name="retry">True if the execution is caused by a retry after an error on the page</param>
        /// <returns>True if the export finished with success</returns>
        protected bool ExportPage(Page page, bool retry = false)
        {
            try
            {
                string xmlPageContentStr;
                try
                {
                    OneNoteApp.Instance.GetPageContent(page.OneNoteId, out xmlPageContentStr, PageInfo.piBinaryDataFileType);
                }
                catch (COMException exGpc)
                {
                    // Some pages contain embedded objects (e.g. file printouts / scanned documents) whose binary
                    // content OneNote refuses to return (0x80042014 hrObjectDoesNotExist / 0x8004202B). In that case,
                    // retry without binaries so the page text and structure are still exported (embedded files lost).
                    Log.Warning($"{page.OneNoteId}: GetPageContent(piBinaryDataFileType) failed ({exGpc.Message}). Retrying without binaries (piBasic).");
                    OneNoteApp.Instance.GetPageContent(page.OneNoteId, out xmlPageContentStr, PageInfo.piBasic);
                }

                var xmlPageContent = XDocument.Parse(xmlPageContentStr).Root;
                var ns = xmlPageContent.Name.Namespace;
                page.Author = xmlPageContent.Element(ns + "Title")?.Element(ns + "OE")?.Attribute("author")?.Value ?? "unknown";
                ProcessPageAttachments(ns, page, xmlPageContent);

                // AppSettings.UseHtmlPublish hybrid fallback: OneNote's HTML export (PublishFormat.pfHTML) is much
                // faster than DocX/Word, but has two confirmed content-loss issues on specific page shapes -
                // (1) attachment placeholders inside a table cell with rowspan/colspan get dropped by PanDoc's
                // HTML-to-GFM table conversion, and (2) "file printout" / embedded-object pages get their
                // attachment rasterised into a plain image instead of a file reference. Detect both up front and
                // fall back to the well-tested pfWord path for just this page rather than disabling the setting
                // notebook-wide.
                var pageHasTable = xmlPageContent.Descendants(ns + "Table").Any();
                var pageHasEmbeddedObjectCloneFailure = false;

                // Suffix page title
                EnsurePageUniquenessPerSection(page);

                if (!AppSettings.DisablePageXmlPreProcessing)
                {
                    try
                    {
                        // Make various OneNote XML fixes before page export
                        page.OverrideOneNoteId = PageXmlPreProcessing(xmlPageContent);
                    }
                    catch (COMException exPre)
                    {
                        // Cloning the pre-processed page into the temporary notebook fails for pages containing
                        // embedded objects such as file printouts / scanned documents (0x80042014 hrObjectDoesNotExist).
                        // Fall back to exporting the original page without pre-processing so its content is not lost.
                        // Same signal used above to steer away from pfHTML for this page (see comment above).
                        Log.Warning($"{page.OneNoteId}: page pre-processing/clone failed ({exPre.Message}). Exporting original page without pre-processing.");
                        page.OverrideOneNoteId = null;
                        pageHasEmbeddedObjectCloneFailure = true;
                    }
                }

                var useHtmlForPage = AppSettings.UseHtmlPublish && !pageHasTable && !pageHasEmbeddedObjectCloneFailure;
                if (AppSettings.UseHtmlPublish && !useHtmlForPage)
                {
                    Log.Information($"{page.OneNoteId}: falling back to Word/DocX publish for this page ({(pageHasTable ? "contains a table" : "embedded-object page")}), UseHtmlPublish would risk losing attachment links here.");
                }

                // Register page and section mappings for link conversion
                var pagePath = page.GetPageFileAbsolutePath(AppSettings.MdMaxFileLength);

                // Generate programmatic ID for the page (OneNote links replacement feature
                var oneNoteLinkTranslatorService = new OneNoteLinkTranslatorService();
                oneNoteLinkTranslatorService.initializePage(page, pagePath);


                // useHtmlForPage (computed above): publish via OneNote's native HTML export instead of DocX/Word
                // where it is safe to do so. Measured ~6.6x faster per full export since it skips OneNote's Word
                // rendering engine entirely; the resulting layout <div> noise is stripped in ConverterService
                // post-processing.
                var publishFormat = useHtmlForPage ? PublishFormat.pfHTML : PublishFormat.pfWord;
                var docxFileTmpFile = Path.Combine(GetTmpFolder(page), page.Id + (useHtmlForPage ? ".htm" : ".docx"));

                if (File.Exists(docxFileTmpFile))
                    File.Delete(docxFileTmpFile);

                PrepareFolders(page);

                Log.Debug($"{page.OneNoteId}: start OneNote docx publish");
                if (page.OverrideOneNoteId != null)
                    Log.Debug($"Actually using temporary page ${page.OverrideOneNoteId}");

                // Request OneNote to export the page into a DocX (or HTML) file
                OneNoteApp.Instance.Publish(page.OverrideOneNoteId ?? page.OneNoteId, Path.GetFullPath(docxFileTmpFile), publishFormat);

                Log.Debug($"{page.OneNoteId}: success");

                if (AppSettings.Debug || AppSettings.KeepOneNoteTempFiles)
                {
                    // If debug mode enabled, copy the page docx/htm file next to the page md file
                    var docxFilePath = Path.ChangeExtension(GetPageMdFilePath(page), useHtmlForPage ? "htm" : "docx");
                    File.Copy(docxFileTmpFile, docxFilePath);
                }

                // Convert docx file into Md using PanDoc
                var pageMd = ConverterService.ConvertDocxToMd(page, docxFileTmpFile, GetTmpFolder(page), useHtmlForPage);

                if (AppSettings.Debug)
                {
                    // And write Pandoc markdown file
                    var mdPanDocFilePath = Path.ChangeExtension(GetPageMdFilePath(page), "pandoc.md");
                    File.WriteAllText(mdPanDocFilePath, pageMd);
                }

                File.Delete(docxFileTmpFile);

                // Copy images extracted from DocX to Export folder and add them in the list of attachments of the page
                try
                {
                    ExtractImagesToResourceFolder(page, ref pageMd, useHtmlForPage);
                }
                catch (COMException ex)
                {
                    if (ex.Message.Contains("0x800706BE"))
                    {
                        LogError(page, ex, Localizer.GetString("ErrorWhileStartingOnenote"));
                    }
                    else
                        LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringOneNoteExport"), ex.Message));
                }
                catch (Exception ex)
                {
                    LogError(page, ex, Localizer.GetString("ErrorImageExtract"));
                }

                // Export all file attachments and get updated page markdown including md reference to attachments
                ExportPageAttachments(page, ref pageMd);

                // Apply post processing to Page Md content
                ConverterService.PageMdPostConversion(ref pageMd, useHtmlForPage);

                // Convert OneNote:// links to markdown links
                pageMd = oneNoteLinkTranslatorService.ConvertOneNoteLinks(pageMd, GetPageWikilink);

                // Apply post processing specific to an export format
                pageMd = FinalizePageMdPostProcessing(page, pageMd);

                WritePageMdFile(page, pageMd);

                return true;
            }
            catch (Exception ex)
            {
                if (ex.Message.Contains("0x800706BE"))
                {
                    LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessingIsOneNoteRunning"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                }
                else if (ex.Message.Contains("0x800706BA")) // Server RPC not available, occurs after a crash of OneNote
                {
                    if (!retry)
                    {
                        // 1st attempt, reinit OneNote connector and make a 2nd try

                        var delayBeforeRetrySeconds = 10;
                        LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessingRetryInProgress"), page.TitleWithPageLevelTabulation, page.Id, ex.Message, delayBeforeRetrySeconds));

                        // Recreate OneNote COM component to avoid "Server RPC not available" errors
                        OneNoteApp.CleanUp();
                        Thread.Sleep(delayBeforeRetrySeconds * 1000);
                        OneNoteApp.RenewInstance();

                        var retrySuccess = ExportPage(page, true);
                        if (retrySuccess)
                        {
                            Log.Information($"Page '{page.GetPageFileRelativePath(AppSettings.MdMaxFileLength)}': {Localizer.GetString("SuccessPageExportAfterRetry")}");
                            return true;
                        }
                        else
                            LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                    }
                    else
                    {
                        LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                    }
                }
                else
                {
                    LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                }

                return false;
            }
        }

        protected abstract string GetPageWikilink(string linkText, string mdFilePath, string pageId);

        /// <summary>
        /// Pre-process OneNote XML page for: Sections unfold, Convert OneNote tags to #hash-tags, Keep checkboxes, etc.
        //  To avoid any modification on OneNote original page, if page XML content was changed due pre-processing 
        //  the modified page is stored in a temporary notebook that will be used to export page in replacement to the original page
        // /!\ Copy a page in the temporary notebook is resource intensive and should be avoided when possible /!\
        /// </summary>
        /// <param name="xmlPageContent">Page to pre-process</param>
        /// <returns>Temporary OneNote ID of changed pre-processed page or NULL if pre-processing do not changed page XML</returns>
        private string PageXmlPreProcessing(XElement xmlPageContent)
        {
            // Trigger on any XML tree changes so we know that this page should be cloned to temporary notebook
            var isXmlChanged = false;
            void ChangesHandler(object _, XObjectChangeEventArgs __)
            {
                isXmlChanged = true;
                xmlPageContent.Changed -= ChangesHandler;
            }
            xmlPageContent.Changed += ChangesHandler;

            var ns = xmlPageContent.Name.Namespace;

            /// Unfold page content by removing all OneNote XML attribute "collapsed" everywhere
            foreach (var xmlOutline in xmlPageContent.Descendants(ns + "OE"))
            {
                xmlOutline.Attribute("collapsed")?.Remove();
            }

           /// Keep "OneNote tag information" by adding custom tags in text content
            ConvertOnenoteTags(xmlPageContent, ns);

            /// Make indenting explicit in content by adding empty lines before text blocks
            /// NB: this has to be AFTER the ConvertOnenoteTags method, otherwise the tabs come in between the tags and the text
            if (AppSettings.IndentingStyle != IndentingStyleEnum.LeaveAsIs)
                ConvertIndentation(xmlPageContent, ns, AppSettings.IndentingStyle);

            /// Add horizontal bar before text blocks
            AddHorizontalBarBeforeTextblocks(xmlPageContent, ns);

            if (AppSettings.UseHtmlStyling) /// Keep HTML highlighting (using span elements)
            {
                // Escape HTML span elements for style attributes not handled by pandoc / not supported by markdown
                EscapeStylingSpan(xmlPageContent, ns);
            }

            if (isXmlChanged)
                return TemporaryNotebook.ClonePage(xmlPageContent);
            else
                return null;
        }

        /// <summary>
        /// Escape html tag not translated in markdown by PanDoc and that should be 
        /// included in markdown output
        /// </summary>
        /// <param name="xmlPageContent"></param>
        /// <param name="ns"></param>
        private static void EscapeStylingSpan(XElement xmlPageContent, XNamespace ns)
        {
            var styleRegexSearchStr = @"\s*[a-zA-Z0-9\s\.\#;:-]*((?:color|background)[^']*)";
            var styleRegexReplaceStr = @"\s*([^']*)";

            var htmlRegex = new Regex(@"<span\s+style='" + styleRegexSearchStr + @"'>(.*?)<\/span>");
            var styleRegex = new Regex(styleRegexSearchStr);

            foreach (var xmlText in xmlPageContent.Descendants(ns + "T"))
            {
                if (xmlText.FirstNode is not XCData cdataNode)
                {
                    // Only log if the tag is one we expect to handle
                    Log.Warning($"Found T-element but no CDATA-element, with Value: '{xmlText?.Value}'");
                    continue;
                }
                XCData innerNode = xmlText.FirstNode as XCData;
                var styleAttribute = xmlText.Attribute("style") ?? xmlText.Parent?.Attribute("style");

                // Case 1 - Style attribute is defined in a span html tag => Escape span tag
                if (htmlRegex.IsMatch(innerNode.Value))
                {

                    var htmlRegexReplace = new Regex(@"<span\s+style='" + styleRegexReplaceStr + @"'>(.*?)<\/span>");

                    innerNode.Value = htmlRegexReplace.Replace(innerNode.Value, match =>
                    {
                        // Remove \n in style tag to prevent PanDoc to replace them by <BR /> tags
                        return $"«span style='{match.Groups[1].ToString().Replace('\n', ' ')}'»{match.Groups[2]}«/span»";
                    });
                }
                // Case 2 - Style attribute is defined in the parent html tag => Add span tag 
                else if (styleRegex.IsMatch(styleAttribute?.Value ?? ""))
                {
                    var match = styleRegex.Match(styleAttribute?.Value ?? "");
                    if (match.Success)
                    {
                        // Remove \n in style tag to prevent PanDoc to replace them by <BR /> tags
                        var newValue = $"«span style='{match.Groups[1].ToString().Replace('\n', ' ') }'»{innerNode.Value}«/span»";
                        innerNode.Value = newValue;
                    };
                }
            }
        }


        private static readonly string HorizontalBar = "---" + Environment.NewLine + Environment.NewLine;
        private void AddHorizontalBarBeforeTextblocks(XElement xmlPageContent, XNamespace ns)
        {
            // Skip the first outline element
            foreach (var outline in xmlPageContent.Descendants(ns + "Outline").Skip(1))
            {
                // Find the first <T> element with a CDATA node (to be sure)
                var textElement = outline
                    .Descendants(ns + "T")
                    .FirstOrDefault(e => e.LastNode != null && e.LastNode.NodeType.ToString() == "CDATA");

                if (textElement == null)
                    continue;

                // Add a new line with the horizontal bar before the text element
                var emptyLineXml = new XElement(ns + "OE", new XAttribute("alignment", "left"),
                    new XElement(ns + "T", 
                    new XCData($"{HorizontalBar}")));
                textElement.Parent?.Parent?.AddFirst(emptyLineXml);
            }
        }

        const int EmSpacesPerIndent = 2;
        private void ConvertIndentation(XElement xmlPageContent, XNamespace ns, IndentingStyleEnum indentStyle)
        {
            string defaultFontSize = getQuickStyleFontsize(xmlPageContent, ns);
            foreach (var textElement in xmlPageContent.Descendants(ns + "T"))
            {
                // Determine indentation level and skip if not indented
                int indentLevel = textElement.Ancestors(ns + "OEChildren").Count() - 1;
                if (indentLevel <= 0)
                    continue;

                // If already a list, we can skip it
                var prevEl = textElement.PreviousNode as XElement;
                if (prevEl?.Name.LocalName == "List")
                    continue;

                // If inside a table, we skip it
                if (textElement.Ancestors(ns + "Table").Count() > 0)
                    continue;

                // TODO: check of in tabel!
                switch (indentStyle)
                {
                    case IndentingStyleEnum.ConvertToEmSpaces:
                        textElement.Value = Repeat("&emsp;", indentLevel * EmSpacesPerIndent) + textElement.Value;
                        break;
                    case IndentingStyleEnum.ConvertToBullets:
                        var bulletList = CreateListElement(ns, indentLevel, defaultFontSize);
                        textElement.AddBeforeSelf(bulletList);
                        break;
                }
            }
        }

        // Create list element with bullet:
        //      <one:List>
        //          <one:Bullet bullet = "13" fontSize = "11.0"/>
        //      </one:List>
        private XElement CreateListElement(XNamespace ns, int indentLevel, string fontSize)
        {
            return new XElement(ns + "List",
                new XElement(ns + "Bullet",
                    new XAttribute("bullet", indentLevel.ToString()),
                    new XAttribute("fontSize", fontSize)));
        }

        public string Repeat(string text, int n)
        {
            var textAsSpan = text.AsSpan();
            var span = new Span<char>(new char[textAsSpan.Length * n]);
            for (var i = 0; i < n; i++)
            {
                textAsSpan.CopyTo(span.Slice((int)i * textAsSpan.Length, textAsSpan.Length));
            }

            return span.ToString();
        }

        private Dictionary<string, string[]> GetTagDefDict(XElement xmlPageContent, XNamespace ns) {
            // Get all tag definitions from the page content
            Dictionary<string, string[]> tags = [];

            foreach (var tagDef in xmlPageContent.Descendants(ns + "TagDef"))
            {
                if (!string.IsNullOrEmpty(tagDef.Attribute("symbol")?.Value) && !string.IsNullOrEmpty(tagDef.Attribute("index")?.Value))
                {
                    if(TagsDefMap.Map.TryGetValue(tagDef.Attribute("symbol")?.Value, out var value))
                    {
                        tags[tagDef.Attribute("index")?.Value] = value;
                    }
                    else
                    {
                        Log.Debug("GetTagDefDict: tag symbol " + tagDef.Attribute("symbol")?.Value + " ("+ tagDef.Attribute("name")?.Value + ") not found");
                    }

                }
            }
            return tags;
        }



        /// <summary>
        /// Convert Onenote tags to custom tags/emoticons in the text content so the tag information is conveyed to end result.
        /// In theory you could try and replace the custom tags with markdown compatible elements (e.g. for tasks), but this has too many edge cases (e.g. task in table).
        /// If you want to do this, you could use the "FinalizePageMdPostProcessing" method for this.
        /// </summary>
        /// <param name="xmlPageContent"></param>
        /// <param name="ns"></param>
        private void ConvertOnenoteTags(XElement xmlPageContent, XNamespace ns)
        {
            var tagsDef = GetTagDefDict(xmlPageContent, ns);

            // Find occurances and replace
            foreach (var tagElement in xmlPageContent.Descendants(ns + "Tag"))
            {
                // Get the corresponding text element
                XElement textElement = tagElement.Parent.Descendants(ns + "T").First() as XElement;
                if (textElement.FirstNode is not XCData)
                {
                    Log.Warning($"Found tag, but couldn't add custom tag. No CDATA-field found for element with content: '{textElement?.Value}'");
                    continue;
                }

                var tagIndex = tagElement.Attribute("index")?.Value;
                if (!tagsDef.ContainsKey(tagIndex))
                    continue;

                // Determine which custom tag to use
                var customTagSymbols = tagsDef[tagElement.Attribute("index")?.Value];
                string customTag = customTagSymbols.Length > 1 && tagElement.Attribute("completed")?.Value == "true" ? customTagSymbols[1] : customTagSymbols[0];

                // Add custom tag right before the tasks inner content
                XCData innerNode = textElement.FirstNode as XCData;
                var endtag = customTag == "==" ? "==" : "";
                var spacer = customTag == "==" ? "" : " ";

                innerNode.Value = $"{customTag}{spacer}{innerNode.Value}{endtag}";
                if (!innerNode.Value.EndsWith("\n&nbsp;\n")) innerNode.Value += "\n&nbsp;\n";
            }
        }

        private static string getQuickStyleFontsize(XElement xmlPageContent, XNamespace ns)
        {
            return getElementAttributeValue(xmlPageContent, ns, "QuickStyleDef", "p", "fontSize", "11.0");
        }
        private static string getElementAttributeValue(XElement xmlPageContent, XNamespace ns, string elementLabel, string elementName, string attributeLabel, string defaultValue)
        {
            return xmlPageContent
                .Descendants(ns + elementLabel)
                .FirstOrDefault(e => e.Attribute("name")?.Value == elementName)
                ?.Attribute(attributeLabel)?.Value ?? defaultValue;
        }

        protected abstract string FinalizePageMdPostProcessing(Page page, string md);

        private static void LogError(Page p, Exception ex, string message)
        {
            Log.Warning($"Page '{p.GetPageFileRelativePath(AppSettings.MdMaxFileLength)}': {message}");
            Log.Debug(ex, ex.Message);
        }

        /// <summary>
        /// Final class needs to implement logic to write the md file of the page in the export folder
        /// </summary>
        /// <param name="page">The page</param>
        /// <param name="pageMd">Markdown content of the page</param>
        protected abstract void WritePageMdFile(Page page, string pageMd);


        /// <summary>
        /// Create attachment files in export folder, and update page's markdown to insert md reference that link to the attachment files
        /// </summary>
        /// <param name="page"></param>
        /// <param name="pageMdFileContent">Markdown content of the page</param>
        private void ExportPageAttachments(Page page, ref string pageMdFileContent)
        {
            // OneNote concatenates consecutive attachment tags without any separator (\<\<A\>\>\<\<B\>\>),
            // which is hard to read once converted to links. Put each one on its own line.
            pageMdFileContent = pageMdFileContent.Replace("\\>\\>\\<\\<", "\\>\\>\n\\<\\<");

            foreach (Attachement attach in page.Attachements)
            {
                if (attach.Type == AttachementType.File)
                {
                    EnsureAttachmentFileIsNotUsed(page, attach);

                    var exportFilePath = GetAttachmentFilePath(attach);

                    Directory.CreateDirectory(Path.GetDirectoryName(exportFilePath));

                    // Copy attachment file into export folder
                    File.Copy(attach.ActualSourceFilePath, exportFilePath);
                    //File.SetAttributes(exportFilePath, FileAttributes.Normal); // Prevent exception during removing of export directory

                    // Update page markdown to insert md references to attachments
                    AttachmentReferenceHelper.InsertPageMdAttachmentReference(ref pageMdFileContent, attach, GetAttachmentMdReference);
                }

                FinalizeExportPageAttachments(page, attach);
            }

            // Any \<\<name\>\> placeholder still present could not be extracted (file not available in the OneNote
            // cache, e.g. file printouts). Convert the raw OneNote tag into readable bold text instead of leaving it.
            pageMdFileContent = Regex.Replace(pageMdFileContent, "(\\\\<){2}(?<fileName>.*?)(\\\\>){2}", m =>
            {
                var name = Regex.Replace(m.Groups["fileName"].Value, @"\\(.)", "$1");
                return $"**{name}**";
            });
        }


        /// <summary>
        /// Final class needs to implement logic to write the md file of the attachment file in the export folder (if needed)
        /// </summary>
        /// <param name="page">The page</param>
        /// <param name="attachment">The attachment</param>
        protected abstract void FinalizeExportPageAttachments(Page page, Attachement attachment);


        /// <summary>
        /// Replace PanDoc IMG HTML tag by markdown reference and copy image file into notebook export directory
        /// </summary>
        /// <param name="page">Section page</param>
        /// <param name="mdFileContent">Content of the MD file</param>
        /// <param name="useHtmlPublish">Whether THIS page was actually published via PublishFormat.pfHTML (may
        /// differ from AppSettings.UseHtmlPublish due to the per-page table/embedded-object fallback)</param>
        public void ExtractImagesToResourceFolder(Page page, ref string mdFileContent, bool useHtmlPublish)
        {
            
            string processImgTag(string tag, bool outputHtmlTag)
            {
                // http://regexstorm.net/tester
                string regexImgAttributes = "<img src=\"(?<src>[^\"]+)\".* />";

                MatchCollection matches = Regex.Matches(tag, regexImgAttributes, RegexOptions.IgnoreCase);
                Match imgMatch = matches[0];

                var panDocHtmlImgTagPath = Path.GetFullPath(imgMatch.Groups["src"].Value);
                panDocHtmlImgTagPath = WebUtility.HtmlDecode(panDocHtmlImgTagPath);
                Attachement imgAttach = page.ImageAttachements.Where(img => PathExtensions.PathEquals(img.ActualSourceFilePath, panDocHtmlImgTagPath)).FirstOrDefault();

                // Only add a new attachment if this is the first time the image is referenced in the page
                if (imgAttach == null)
                {
                    // Add a new attachment to current page
                    imgAttach = new Attachement(page)
                    {
                        Type = AttachementType.Image,
                        ActualSourceFilePath = Path.GetFullPath(panDocHtmlImgTagPath),
                        OriginalUserFilePath = Path.GetFullPath(panDocHtmlImgTagPath) // Not really a user file path but a PanDoc temp file
                    };

                    page.Attachements.Add(imgAttach);

                    EnsureAttachmentFileIsNotUsed(page, imgAttach);
                }

                var attachRef = GetAttachmentMdReference(imgAttach);
                var refLabel = Path.GetFileNameWithoutExtension(imgAttach.ActualSourceFilePath);

                if (outputHtmlTag)
                    return $"<img src=\"{attachRef}\" alt=\"{refLabel}\" />"; // raw path (image names are GUIDs)
                else
                    return $"![{refLabel}](<{attachRef}>)"; // angle-bracket the markdown image target
            }

            // Match <IMG> tags and any html cell tags arround
            string pattern = @"(?<cellTagStart><(?:td|th)\b[^>]*>(?:(?!<\/(?:td|th)>)[\s\S])*?)?(?<imgTag><img\b[^>]*>)(?<cellTagEnd>(?:(?!<\/(?:td|th)>)[\s\S])*?<\/(?:td|th)>)?";

            var pageTxtModified = Regex.Replace(mdFileContent, pattern, delegate (Match match)
            {
                string imageTag = match.ToString();

                Group cellTagStart = match.Groups["cellTagStart"];
                Group imgTag = match.Groups["imgTag"];
                Group cellTagEnd = match.Groups["cellTagEnd"];

                var imgNestedInHtmlTable = cellTagStart.Success || cellTagEnd.Success;

                var newImg = processImgTag(imageTag, imgNestedInHtmlTable);

                return $"{cellTagStart.Value}{newImg}{cellTagEnd.Value}";
            });

            // Only when this page was actually published as HTML: OneNote's HTML export (PublishFormat.pfHTML)
            // represents embedded images as accessibility placeholder spans instead of <img> tags - PanDoc passes
            // them through as raw HTML since it doesn't recognise them. The actual image files are written by
            // OneNote next to the published .htm file, in a "<hash>-Dateien" folder referenced by the placeholder's
            // relative (data-)?original-image-src path; resolve and copy them the same way as regular <img>-tag
            // images above. The attribute name's "data-" prefix varies between pages (observed both, seemingly
            // depending on which OneNote client version last synced the page) - keep it optional rather than
            // picking one.
            var htmlPlaceholderDirs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (useHtmlPublish)
            {
                string placeholderPattern = "<span class=\"image placeholder\"[^>]*(?:data-)?original-image-src=\"(?<src>[^\"]+)\"[^>]*>.*?</span>";

                pageTxtModified = Regex.Replace(pageTxtModified, placeholderPattern, delegate (Match match)
                {
                    var relSrc = WebUtility.HtmlDecode(match.Groups["src"].Value).Replace('/', Path.DirectorySeparatorChar);
                    var sourcePath = Path.Combine(GetTmpFolder(page), relSrc);

                    if (!File.Exists(sourcePath))
                    {
                        Log.Warning($"{page.OneNoteId}: HTML image placeholder points to a missing file '{sourcePath}'. Image dropped.");
                        return string.Empty;
                    }

                    htmlPlaceholderDirs.Add(Path.GetDirectoryName(sourcePath));

                    var imgAttach = new Attachement(page)
                    {
                        Type = AttachementType.Image,
                        ActualSourceFilePath = sourcePath,
                        OriginalUserFilePath = sourcePath
                    };
                    page.Attachements.Add(imgAttach);
                    EnsureAttachmentFileIsNotUsed(page, imgAttach);

                    var attachRef = GetAttachmentMdReference(imgAttach);
                    var refLabel = Path.GetFileNameWithoutExtension(sourcePath);
                    return $"![{refLabel}](<{attachRef}>)";
                }, RegexOptions.Singleline);
            }

            // Move attachments file into output resource folder and delete tmp file
            // In case of duplicate files, suffix attachment file name
            foreach (var attach in page.ImageAttachements)
            {
                var attachFilePath = GetAttachmentFilePath(attach);
                Directory.CreateDirectory(Path.GetDirectoryName(attachFilePath));
                File.Copy(attach.ActualSourceFilePath, attachFilePath);
                File.Delete(attach.ActualSourceFilePath);
            }

            // Clean up the "-Dateien" companion folder(s) OneNote created for this page's HTML publish - all images
            // inside have already been copied to the resource folder above.
            foreach (var dir in htmlPlaceholderDirs)
            {
                try { if (Directory.Exists(dir)) Directory.Delete(dir, true); }
                catch (IOException) { /* best-effort cleanup of a temp folder; leftover is harmless */ }
            }

            if (AppSettings.PostProcessingMdImgRef)
            {
                mdFileContent = pageTxtModified;
            }
        }

        /// <summary>
        /// Suffix the attachment file name if it conflicts with an other attachment previously attached to the notebook export
        /// </summary>
        /// <param name="page">The parent Page</param>
        /// <param name="attach">The attachment</param>
        // Notebook-wide set of attachment paths already assigned, for O(1) duplicate detection.
        private readonly HashSet<string> _usedAttachmentPaths = new(StringComparer.OrdinalIgnoreCase);

        private void EnsureAttachmentFileIsNotUsed(Page page, Attachement attach)
        {
            // Original names (instead of GUIDs) can collide across the notebook. Find the next free name by checking
            // a notebook-wide set in O(1) instead of rescanning every attachment of the notebook (previously O(A^2)).
            var basePath = GetAttachmentFilePath(attach);
            var candidateFilePath = basePath;
            var cmpt = 0;

            while (_usedAttachmentPaths.Contains(candidateFilePath))
            {
                cmpt++;
                candidateFilePath = $"{Path.ChangeExtension(basePath, null)}-{cmpt}{Path.GetExtension(basePath)}";
            }

            if (cmpt > 0)
                attach.OverrideExportFilePath = candidateFilePath;

            _usedAttachmentPaths.Add(candidateFilePath);
        }


        /// <summary>
        /// Suffix the page file name if it conflicts with an other page previously attached to the notebook export
        /// </summary>
        /// <param name="page">The parent Page</param>
        /// <param name="attach">The attachment</param>
        private void EnsurePageUniquenessPerSection(Page page)
        {
            var notUseFileNameFound = false;
            var cmpt = 0;
            var pageFilePath = GetPageMdFilePath(page);

            while (!notUseFileNameFound)
            {
                var candidateFilePath = cmpt == 0 ? pageFilePath :
                    $"{Path.ChangeExtension(pageFilePath, null)}-{cmpt}.md";

                var attachmentFileNameAlreadyUsed = page.Parent.Childs.OfType<Page>().Any(p => p != page && PathExtensions.PathEquals(GetPageMdFilePath(p), candidateFilePath));

                if (!attachmentFileNameAlreadyUsed)
                {
                    if (cmpt > 0)
                        page.OverridePageFilePath = candidateFilePath;

                    notUseFileNameFound = true;
                }
                else
                    cmpt++;
            }
        }

        private static void ProcessPageAttachments(XNamespace ns, Page page, XElement xmlPageContent)
        {
            foreach (var xmlAttachment in xmlPageContent.Descendants(ns + "InsertedFile").Concat(xmlPageContent.Descendants(ns + "MediaFile")))
            {
                var fileAttachment = new Attachement(page)
                {
                    ActualSourceFilePath = xmlAttachment.Attribute("pathCache")?.Value,
                    OriginalUserFilePath = xmlAttachment.Attribute("pathSource")?.Value,
                    OneNotePreferredFileName = AttachmentReferenceHelper.RemoveInvisibleChars(xmlAttachment.Attribute("preferredName")?.Value),
                    Type = AttachementType.File
                };

                if (fileAttachment.ActualSourceFilePath != null)
                {
                    page.Attachements.Add(fileAttachment);
                }
            }
        }
    }
}
