using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Text.RegularExpressions;
using System.Web;
using System.Linq;

namespace alxnbl.OneNoteMdExporter.Services
{
    public static class ConverterService
    {

        /// <summary>
        /// Convert DocX/HTML file into MD using PanDoc
        /// </summary>
        /// <param name="page">OneNote  page to convert</param>
        /// <param name="inputFilePath">docx or htm file exported from OneNote page</param>
        /// <param name="tmpFolderPath">path to the folder container attachments</param>
        /// <param name="useHtmlPublish">Whether this page was published as HTML (PublishFormat.pfHTML). If true
        /// and pandoc-server is running, conversion is routed through it instead of spawning pandoc.exe (see
        /// PandocServerClient) - safe here because pfHTML pages never need "--extract-media" (their embedded
        /// images are recovered separately from OneNote's temp folder). Falls back to the pandoc.exe CLI on any
        /// server failure so a transient issue never loses page content.</param>
        public static string ConvertDocxToMd(Page page, string inputFilePath, string tmpFolderPath, bool useHtmlPublish)
        {
            if (useHtmlPublish && PandocServerClient.IsAvailable)
            {
                try
                {
                    return ConvertViaPandocServer(page, inputFilePath);
                }
                catch (Exception ex)
                {
                    Log.Warning($"{page.Id} : pandoc-server conversion failed ({ex.Message}), falling back to pandoc.exe for this page.");
                }
            }

            return ConvertViaPandocCli(page, inputFilePath, tmpFolderPath);
        }

        private static string ConvertViaPandocServer(Page page, string inputFilePath)
        {
            Log.Debug($"{page.Id} : Start Pandoc (server)");

            var htmlContent = File.ReadAllText(inputFilePath);
            var mdFileContent = PandocServerClient.ConvertHtmlToMd(htmlContent, AppSettings.PanDocMarkdownFormat, "none");

            File.Delete(inputFilePath);

            Log.Debug($"{page.Id} : Pandoc (server) success");

            return mdFileContent;
        }

        private static string ConvertViaPandocCli(Page page, string inputFilePath, string tmpFolderPath)
        {
            var tmpDir = Path.Combine(tmpFolderPath, "pandoc");
            if (Directory.Exists(tmpDir))
                Directory.Delete(tmpDir, true);
            Directory.CreateDirectory(tmpDir);

            var pandocPath = @"pandoc\pandoc.exe";
            if (!File.Exists(pandocPath))
                pandocPath = "pandoc.exe";

            var mdFilePath = Path.Combine(tmpDir, page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength) + ".md");
 
            var arguments = $"\"{Path.GetFullPath(inputFilePath)}\" " +
                            $"--to={AppSettings.PanDocMarkdownFormat} " +
                            $"-o \"{Path.GetFullPath(mdFilePath)}\" " +
                            $"--wrap=none " + // Mandatory to avoid random quote block to be added to markdown
                            $"--extract-media=\"{tmpDir}\"";

            var startInfo = new ProcessStartInfo
            {
                FileName = pandocPath,
                Arguments = arguments,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };

            Log.Debug($"{page.Id} : Start Pandoc");

            try
            {
                using Process exeProcess = Process.Start(startInfo);
                exeProcess.WaitForExit();

                if (exeProcess.ExitCode == 0)
                {
                    Log.Debug($"{page.Id} : Pandoc success");


                    if (AppSettings.Debug)
                        Log.Debug($"Pandoc output: {exeProcess.StandardOutput.ReadToEnd()}");

                    File.Delete(inputFilePath);

                    var mdFileContent = File.ReadAllText(mdFilePath);

                    return mdFileContent;
                }
                else
                {
                    Log.Error($"{page.Id} : Pandoc error");
                    var pandocError = exeProcess.StandardError.ReadToEnd();
                    Log.Error("Pandoc error output: {0}", pandocError);

                    throw new Exception("Error during PanDoc execution");
                }
            }
            catch (System.ComponentModel.Win32Exception)
            {
                throw new Exception(@"pandoc.exe not found in \pandoc\ subfolder. Have you unzip the pandoc archive ?");
            }
        }

        /// <summary>
        /// Apply post-conversion to md file
        /// </summary>
        /// <param name="mdFileContent"></param>
        /// <param name="useHtmlPublish">Whether THIS page was actually published via PublishFormat.pfHTML (may
        /// differ from AppSettings.UseHtmlPublish due to the per-page table/embedded-object fallback)</param>
        public static void PageMdPostConversion(ref string mdFileContent, bool useHtmlPublish)
        {
            if (useHtmlPublish)
            {
                // Must run first: strips the layout <div> wrapper OneNote's HTML export adds around every
                // page, so the title/date/time header below it lines up with what RemoveOneNoteHeader expects.
                mdFileContent = RemoveHtmlPublishLayoutDivs(mdFileContent);
            }

            if (AppSettings.DeduplicateLinebreaks)
            {
                mdFileContent = DeduplicateLinebreaks(mdFileContent);
            }

            mdFileContent = RemoveHtmlCommentBlocks(mdFileContent);

            mdFileContent = RemoveUTF8NonBreakingSpace(mdFileContent);

            if (AppSettings.PostProcessingRemoveQuotationBlocks)
            {
                mdFileContent = RemoveQuotationBlocks(mdFileContent);
            }

            if (AppSettings.MaxTwoLineBreaksInARow)
            {
                mdFileContent = MaxTwoLineBreaksInARow(mdFileContent);
            }

            if (AppSettings.PostProcessingRemoveOneNoteHeader)
            {
                mdFileContent = RemoveOneNoteHeader(mdFileContent);
            }

            if (AppSettings.UseHtmlStyling)
                mdFileContent = UnEscapeStylingSpan(mdFileContent);

            mdFileContent = InsertMdHighlight(mdFileContent);

            mdFileContent = InsertMdTodoMarks(mdFileContent);
        }

        internal static string InsertMdTodoMarks(string mdFileContent)
        {
            return mdFileContent.Replace("«☐»", "- [ ] ").Replace("«☑»", "- [x] ");
           
        }

        internal static string RemoveOneNoteHeader(string pageTxt)
        {
            var pageTxtModified = Regex.Replace(pageTxt, @"^.+(\n|\r|\r\n){1,2}.+(\n|\r|\r\n){1,2}\d{2}:\d{2}\s+", "");

            return pageTxtModified;
        }

        internal static string RemoveUTF8NonBreakingSpace(string pageTxt)
        {
            // Max 2 consecutive linebreaks
            var pageTxtModified = Regex.Replace(pageTxt, @"(\xa0|\xc2|\xc2\xa0)", string.Empty);

            return pageTxtModified;
        }

        internal static string RemoveHtmlCommentBlocks(string pageTxt)
        {
            // Pandoc produce <!-- --> tags
            var pageTxtModified = Regex.Replace(pageTxt, @"(\n|\r|\r\n)( )*\<!--( )*--\>( )*", "");

            return pageTxtModified;
        }

        

        internal static string DeduplicateLinebreaks(string pageTxt)
        {
            // PanDoc seems to produce 2 linebreaks characters for each linebreak in original DocX file
            // Replace all pair of linebreak by a single linebreak
            var pageTxtModified = Regex.Replace(pageTxt, @"(\n>?\n|\r>?\r|\r\n>?\r\n)", Environment.NewLine);

            return pageTxtModified;
        }

        /// <summary>
        /// Strip OneNote's HTML-publish (PublishFormat.pfHTML) layout wrapper: every page is wrapped in
        /// absolute-positioned &lt;div style="direction:ltr;..."&gt; elements with no semantic meaning, which
        /// PanDoc passes through as raw HTML (gfm has no markdown equivalent for them). Removes only the tags,
        /// keeping their text content (title, date, page content) in place, then trims the leading blank lines
        /// this leaves behind so the title/date/time header lines up at the start for RemoveOneNoteHeader.
        /// KNOWN LIMITATION: a trailing "Created with OneNote" style footer (wording depends on OneNote's UI
        /// language) is left in place - not yet handled.
        /// </summary>
        internal static string RemoveHtmlPublishLayoutDivs(string pageTxt)
        {
            var pageTxtModified = Regex.Replace(pageTxt, "<div[^>]*>", string.Empty);
            pageTxtModified = Regex.Replace(pageTxtModified, "</div>", string.Empty);
            return pageTxtModified.TrimStart('\r', '\n', ' ', '\t');
        }

        internal static string MaxTwoLineBreaksInARow(string pageTxt)
        {
            // Max 2 consecutive linebreaks
            var pageTxtModified = Regex.Replace(pageTxt, @"((\n[ \t]*\n+)|(\r[ \t]*\r+)|(\r\n[ \t]*(\r\n)+))",
                Environment.NewLine + Environment.NewLine, RegexOptions.Multiline);

            return pageTxtModified;
        }

        internal static string RemoveQuotationBlocks(string pageTxt)
        {
            string regex = @"(\n|\r|\r\n)>(\n|\r|\r\n)";
            var pageTxtModified = Regex.Replace(pageTxt, regex, delegate (Match match)
            {
                return Environment.NewLine;
            });

            string regex2 = @"(\n|\r|\r\n)>[ ]?";
            pageTxtModified = Regex.Replace(pageTxtModified, regex2, delegate (Match match)
            {
                return Environment.NewLine;
            });


            return pageTxtModified;
        }

        /// <summary>
        /// Replace PanDoc html tags <span class="mark">text</span> by ==text== 
        /// </summary>
        /// <param name="pageTxt"></param>
        /// <returns></returns>
        internal static string InsertMdHighlight(string pageTxt)
        {
            // match and replace each span block of a row
            string regex = @"\<span class=\""mark\""\>(?<text>((?!\</span\>).)*)\</span\>"; // https://stackoverflow.com/questions/406230/regular-expression-to-match-a-line-that-doesnt-contain-a-word
            var pageTxtModified = Regex.Replace(pageTxt, regex, delegate (Match match)
            {
                return "==" + (match.Groups["text"]?.Value ?? "") + "==";
            });

            return pageTxtModified;
        }

        internal static string UnEscapeStylingSpan(string pageTxt)
        {
            // Unescape the highlighting span tags (after Pandoc conversion)
            string highlightRegex = @"«span\s+style='(\s*[a-zA-Z0-9\s\.\#;:-]*)'»(.*?)«\/span»";
            var pageTxtModified = Regex.Replace(pageTxt, highlightRegex, delegate (Match match)
            {
                return $"<span style='{match.Groups[1]}'>{match.Groups[2]}</span>";
            });

            return pageTxtModified;
        }
    }
}
