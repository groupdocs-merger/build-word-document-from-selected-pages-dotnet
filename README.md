# Word Documents from Selected Pages with GroupDocs.Merger for .NET

[![Product Page](https://img.shields.io/badge/Product%20Page-2865E0?style=for-the-badge&logo=appveyor&logoColor=white)](https://products.groupdocs.com/merger/net/) 
[![Docs](https://img.shields.io/badge/Docs-2865E0?style=for-the-badge&logo=Hugo&logoColor=white)](https://docs.groupdocs.com/merger/net/) 
[![Blog](https://img.shields.io/badge/Blog-2865E0?style=for-the-badge&logo=WordPress&logoColor=white)](https://blog.groupdocs.com/categories/groupdocs.merger-product-family/) 
[![Free Support](https://img.shields.io/badge/Free%20Support-2865E0?style=for-the-badge&logo=Discourse&logoColor=white)](https://forum.groupdocs.com/c/merger/) 
[![Temporary License](https://img.shields.io/badge/Temporary%20License-2865E0?style=for-the-badge&logo=rocket&logoColor=white)](https://purchase.groupdocs.com/temporary-license)

## What this sample builds

build-word-document-from-selected-pages-dotnet is a runnable C# console sample that assembles one Word document from chosen pages of three DOCX files with GroupDocs.Merger for .NET. It targets .NET 8.0 and GroupDocs.Merger 26.11.0 and runs five joins: page ranges after a cover, a trimmed first document, odd pages only, a range joined without section breaks, and a range that lies outside the source. It is written for developers who build briefing packs, digests and excerpts from existing Word files.

## Stack

- Platform: .NET 8.0 console application, implicit usings and nullable reference types enabled
- Product: GroupDocs.Merger for .NET 26.11.0 from NuGet
- Language: C#

## Why page numbers need care

A DOCX file stores paragraphs, tables and section settings, not pages, so "pages 2 to 3" only means something against a page layout. The sample's parts catalogue makes the point: it has a title, an intro and three sections of long tables (140, 120 and 160 rows, 420 in all), a page break before sections 2 and 3, and a header row marked to repeat.

The [26.11 release notes](https://releases.groupdocs.com/merger/net/release-notes/2026/groupdocs-merger-for-net-26-11-release-notes/) describe the change that makes such ranges usable: page operations on Word documents, Join with page ranges included, follow the real Word page layout, tables that span pages included. Before, in the notes' words, "a table spanning several pages came back whole as one page, and the remaining pages were copies of the first page or empty documents."

### Do I get the table rows of a page, or a slice of the whole table?

You get the rows of the page. Joining catalogue pages 2-3 brought the rows PV-027 to PV-088, the same rows that splitting the catalogue page by page writes for page 2 (PV-027 to PV-057) and page 3 (PV-058 to PV-088). Each of those pages starts with the repeated table header row.

## Which pages each method keeps

- `JoinPageRanges`: pages 2-3 of the catalogue and 2-3 of the handbook, after the cover.
- `StartFromSelectedPages`: pages 1-2 of the catalogue, then pages 2-3 of the handbook.
- `JoinOddPages`: the odd pages among handbook pages 1-3, behind the cover.
- `JoinPagesWithoutSectionBreaks`: pages 2-3 of the catalogue, joined to the cover without section breaks.
- `JoinRangeOutsideDocument`: pages 12-13 of a 10-page handbook, which must fail.

## Before you run it

- .NET 8.0 SDK, the target framework of `WordFromSelectedPages.csproj`
- The three DOCX files in `resources/`, copied next to the executable on build
- A licence is optional. Without one GroupDocs.Merger runs in evaluation mode and evaluation limits apply, so use a [temporary licence](https://purchase.groupdocs.com/temporary-license) for output you intend to keep

## Run it

```bash
dotnet add package GroupDocs.Merger --version 26.11.0
```

The version is already set in the project file, so `dotnet run` from the project folder restores the package and runs the five joins. To apply a licence, set `licensePath` in `ApplyLicense` ([Program.cs, lines 67-81](https://github.com/groupdocs-merger/build-word-document-from-selected-pages-dotnet/blob/main/Program.cs#L67-L81)). Results land in `output/`. The page counts in this README come from a run on GroupDocs.Merger 26.11.0 with a licence applied.

## Project layout

```
build-word-document-from-selected-pages-dotnet/
│
├── Program.cs
├── WordFromSelectedPages.csproj
└── resources/
    ├── cover.docx
    ├── handbook.docx
    └── parts-catalogue.docx
```

- `Program.cs` holds the five documented methods and a `Main` that runs them in order and prints the page count of each join, then whether the last range was rejected.
- `WordFromSelectedPages.csproj` is the net8.0 project that references GroupDocs.Merger 26.11.0 and copies `resources` to the output folder.
- `resources/cover.docx` is a one-page document showing "SAMPLE DOCUMENT 2" and "Page 1", and `resources/handbook.docx` is the 10-page Word sample from the GroupDocs.Merger examples.
- `resources/parts-catalogue.docx` is the 15-page catalogue described above, made for this sample.

## The five methods

The methods receive the paths they need under the names `coverPath`, `cataloguePath`, `handbookPath` and `outputPath`. The four joins return the page count read back from the saved file; `JoinRangeOutsideDocument` returns the exception message instead, or null when the join is accepted. `Main` creates the `output` folder before it calls them.

### Page ranges after a cover

```csharp
using (var merger = new Merger(coverPath))
{
    merger.Join(cataloguePath, new PageJoinOptions(2, 3));
    merger.Join(handbookPath, new PageJoinOptions(2, 3));
    merger.Save(outputPath);
}

using var result = new Merger(outputPath);
return result.GetDocumentInfo().PageCount;
```

Two `Join` calls queue two appends on one open `Merger`, and `Save` runs them. The result, `briefing.docx`, has 5 pages: the cover and two pages from each source.

### A trimmed first document

```csharp
using (var merger = new Merger(cataloguePath))
{
    merger.ExtractPages(new ExtractOptions(1, 2));
    merger.Join(handbookPath, new PageJoinOptions(2, 3));
    merger.Save(outputPath);
}

using var result = new Merger(outputPath);
return result.GetDocumentInfo().PageCount;
```

The call order carries the meaning. `ExtractPages` shrinks the catalogue to its pages 1-2 first, and the join then appends to that. A range on the first file would never be reached by `PageJoinOptions`, which only describe joined files. `digest.docx` has 4 pages.

### Odd pages only

```csharp
using (var merger = new Merger(coverPath))
{
    merger.Join(handbookPath, new PageJoinOptions(1, 3, RangeMode.OddPages));
    merger.Save(outputPath);
}

using var result = new Merger(outputPath);
return result.GetDocumentInfo().PageCount;
```

The range 1-3 with `OddPages` brings handbook pages 1 and 3, and `odd-pages.docx` has 3 pages with the cover. `RangeMode` also has the values `EvenPages` and `AllPages`.

### A range without section breaks

```csharp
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
```

`WordJoinOptions` is the Word-specific form of the same range. With `DisableSectionBreaks` the document is one section, and in the rendered result the table header row and PV-027 start right under the cover text. The page count, 3, is the same as the default join of this range, which gave 3 sections, each joined page its own, so the mode removes breaks without saving pages.

### A range outside the document

```csharp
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
```

Nothing fails at `Join`. `Save` throws `GroupDocs.Merger.Exceptions.GroupDocsMergerException` with `Specified argument was out of the range of valid values. (Parameter 'startPageNumber')` and writes no `out-of-range.docx`. Read the source's page count with `GetDocumentInfo` before accepting a range from a user.

## Three habits this sample settles

- Name pages, not rows. Catalogue pages 2-3 returned the rows of those two pages, each starting with the header row.
- Put `ExtractPages` before the first `Join` whenever the first file should not stay whole.
- Validate user-supplied ranges against `GetDocumentInfo().PageCount` first, because the failure surfaces only at `Save`.

## Related reading

- [Step-by-step use case guide in the documentation](https://docs.groupdocs.com/merger/net/getting-started/use-cases/build-word-document-from-selected-pages/) for choosing between the five methods by the inputs you have
- [In-depth blog article about this project](https://blog.groupdocs.com/merger/build-word-document-from-selected-pages-net/)
- [Merge pages from various documents](https://docs.groupdocs.com/merger/net/merge-pages-from-various-documents/) in the GroupDocs.Merger for .NET documentation
- [Extract pages](https://docs.groupdocs.com/merger/net/extract-pages/) in the GroupDocs.Merger for .NET documentation

## Keywords

`GroupDocs.Merger`, `.NET`, `C#`, `merge Word page ranges`, `build Word document from pages`, `PageJoinOptions`, `WordJoinOptions`, `RangeMode.OddPages`, `extract pages from Word`, `combine selected pages DOCX`, `DisableSectionBreaks`, `ExtractPages`, `GetDocumentInfo`, `DOCX page selection`, `Word briefing pack`

## Support

- [Free Support Forum](https://forum.groupdocs.com/c/merger/)
- [Product Documentation](https://docs.groupdocs.com/merger/net/)
- [Get Temporary License](https://purchase.groupdocs.com/temporary-license)

## Next step

Run `dotnet run`, open `output/briefing.docx`, and compare its pages 2 and 3 with pages 2 and 3 of `resources/parts-catalogue.docx`: both should start with the table header row.
