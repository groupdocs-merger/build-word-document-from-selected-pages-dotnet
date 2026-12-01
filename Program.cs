// Topic: Build one Word document from selected pages of other Word files.
// Uses GroupDocs.Merger for .NET 26.11: Join with PageJoinOptions and WordJoinOptions,
// RangeMode.OddPages, ExtractPages and GetDocumentInfo.

using GroupDocs.Merger;
using GroupDocs.Merger.Domain.Options;
using GroupDocs.Merger.Exceptions;

namespace Demo.WordFromPages;

internal static class Program
{
    private const string InputFolder = "resources";
    private const string ResultFolder = "output";

    private static readonly string Cover = Path.Combine(InputFolder, "cover.docx");
    private static readonly string Catalogue =
        Path.Combine(InputFolder, "parts-catalogue.docx");
    private static readonly string Handbook = Path.Combine(InputFolder, "handbook.docx");

    private static int Main()
    {
        Directory.CreateDirectory(ResultFolder);
        ApplyLicense();

        foreach (string input in new[] { Cover, Catalogue, Handbook })
        {
            if (!File.Exists(input))
            {
                Console.Error.WriteLine($"Missing input: {Path.GetFullPath(input)}");
                return 1;
            }
        }

        Console.WriteLine("1. Cover + catalogue pages 2-3 + handbook pages 2-3:");
        int briefing = JoinPageRanges(
            Cover, Catalogue, Handbook, ResultPath("briefing.docx"));
        Console.WriteLine($"   pages: {briefing}");

        Console.WriteLine("2. Catalogue pages 1-2 + handbook pages 2-3:");
        int digest = StartFromSelectedPages(Catalogue, Handbook, ResultPath("digest.docx"));
        Console.WriteLine($"   pages: {digest}");

        Console.WriteLine("3. Cover + the odd pages among handbook pages 1-3:");
        int oddPages = JoinOddPages(Cover, Handbook, ResultPath("odd-pages.docx"));
        Console.WriteLine($"   pages: {oddPages}");

        Console.WriteLine("4. Cover + catalogue pages 2-3 without section breaks:");
        int flowing = JoinPagesWithoutSectionBreaks(
            Cover, Catalogue, ResultPath("briefing-one-section.docx"));
        Console.WriteLine($"   pages: {flowing}");

        Console.WriteLine("5. Handbook pages 12-13 requested from a 10-page document:");
        string? rejection = JoinRangeOutsideDocument(
            Cover, Handbook, ResultPath("out-of-range.docx"));
        Console.WriteLine(rejection == null ? "   accepted" : "   rejected");

        Console.WriteLine($"Output folder: {Path.GetFullPath(ResultFolder)}");
        bool asExpected = briefing > 0 && digest > 0 && oddPages > 0 && flowing > 0
            && rejection != null;
        return asExpected ? 0 : 2;
    }

    private static string ResultPath(string fileName) =>
        Path.Combine(ResultFolder, fileName);

    private static void ApplyLicense()
    {
        // Point this at your .lic file to remove evaluation limits.
        // Get a free temporary licence: https://purchase.groupdocs.com/temporary-license
        const string licensePath = "REPLACE_WITH_YOUR_LICENSE_PATH";
        if (File.Exists(licensePath))
        {
            new License().SetLicense(licensePath);
            Console.WriteLine("[license] applied");
        }
        else
        {
            Console.WriteLine("[license] no licence set - running in evaluation mode");
        }
    }

    /// <summary>
    /// Appends chosen page ranges of two Word files to a cover document.
    /// </summary>
    /// <remarks>
    /// The Merger is opened on the cover, and every Join call appends the pages that its
    /// PageJoinOptions name, from the first to the last page inclusive. Since version 26.11
    /// the pages are taken from the real Word layout, so pages 2-3 of the catalogue bring
    /// the same table rows that splitting the catalogue page by page writes for pages 2
    /// and 3. Returns the page count of the saved document.
    /// </remarks>
    private static int JoinPageRanges(string coverPath, string cataloguePath,
        string handbookPath, string outputPath)
    {
        using (var merger = new Merger(coverPath))
        {
            merger.Join(cataloguePath, new PageJoinOptions(2, 3));
            merger.Join(handbookPath, new PageJoinOptions(2, 3));
            merger.Save(outputPath);
        }

        using var result = new Merger(outputPath);
        return result.GetDocumentInfo().PageCount;
    }

    /// <summary>
    /// Keeps only some pages of the first document, then appends pages of another one.
    /// </summary>
    /// <remarks>
    /// PageJoinOptions apply to the joined files only, so the pages of the document the
    /// Merger was opened on are chosen with ExtractPages first. The Join that follows
    /// appends to what is left. Returns the page count of the saved document.
    /// </remarks>
    private static int StartFromSelectedPages(string cataloguePath, string handbookPath,
        string outputPath)
    {
        using (var merger = new Merger(cataloguePath))
        {
            merger.ExtractPages(new ExtractOptions(1, 2));
            merger.Join(handbookPath, new PageJoinOptions(2, 3));
            merger.Save(outputPath);
        }

        using var result = new Merger(outputPath);
        return result.GetDocumentInfo().PageCount;
    }

    /// <summary>
    /// Appends every odd page of a range, such as the right-hand pages of a manual.
    /// </summary>
    /// <remarks>
    /// The third PageJoinOptions argument is a RangeMode: OddPages keeps the odd pages of
    /// the range, so 1-3 brings pages 1 and 3, EvenPages the even ones, and AllPages, the
    /// default, every page. Returns the page count of the saved document.
    /// </remarks>
    private static int JoinOddPages(string coverPath, string handbookPath,
        string outputPath)
    {
        using (var merger = new Merger(coverPath))
        {
            merger.Join(handbookPath, new PageJoinOptions(1, 3, RangeMode.OddPages));
            merger.Save(outputPath);
        }

        using var result = new Merger(outputPath);
        return result.GetDocumentInfo().PageCount;
    }

    /// <summary>
    /// Appends a page range so that its content flows on from the cover in one section.
    /// </summary>
    /// <remarks>
    /// WordJoinOptions takes the same page range as PageJoinOptions and adds a Word join
    /// mode. WordJoinMode.DisableSectionBreaks joins the pages without section breaks, so
    /// the appended table starts right under the cover text instead of on a new page, and
    /// the whole document is one section. Returns the page count of the saved document.
    /// </remarks>
    private static int JoinPagesWithoutSectionBreaks(string coverPath, string cataloguePath,
        string outputPath)
    {
        using (var merger = new Merger(coverPath))
        {
            var options = new WordJoinOptions(2, 3)
            {
                Mode = WordJoinMode.DisableSectionBreaks
            };
            merger.Join(cataloguePath, options);
            merger.Save(outputPath);
        }

        using var result = new Merger(outputPath);
        return result.GetDocumentInfo().PageCount;
    }

    /// <summary>
    /// Shows what happens when a page range lies outside the joined document.
    /// </summary>
    /// <remarks>
    /// Join only records the range. The range is checked when Save runs the joins, which
    /// throws GroupDocsMergerException and writes no output file. Read the page count with
    /// GetDocumentInfo first when the range comes from user input. Returns the message,
    /// or null when the join is accepted.
    /// </remarks>
    private static string? JoinRangeOutsideDocument(string coverPath, string handbookPath,
        string outputPath)
    {
        try
        {
            using var merger = new Merger(coverPath);
            merger.Join(handbookPath, new PageJoinOptions(12, 13));
            merger.Save(outputPath);
            return null;
        }
        catch (GroupDocsMergerException exception)
        {
            Console.WriteLine($"   {exception.Message}");
            return exception.Message;
        }
    }
}
