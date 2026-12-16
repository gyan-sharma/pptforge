# Notes on the PowerPoint format

A `.pptx` file is a ZIP archive with XML files. PowerPoint is strict about them, and often only says that it "found a problem with content". These notes list what matters when changing PPTForge, and where to read more.

## Checking a file

| What | How |
| --- | --- |
| Structure: element order, relationships, content types, unique ids | `npm test`, see `exportDeck()` in [`test/helpers.mjs`](../test/helpers.mjs) |
| Schema and semantic rules of Office 2013, 2019 and Microsoft 365 | `npm run decks`, then `dotnet run --project tools/validate -- tools/decks` (needs .NET 8). CI does this for every push |
| Looks | `soffice --headless --convert-to pdf file.pptx` with LibreOffice, and PowerPoint itself |

[`tools/validate`](../tools/validate/Program.cs) uses [`OpenXmlValidator`](https://learn.microsoft.com/dotnet/api/documentformat.openxml.validation.openxmlvalidator) of the [Open XML SDK](https://github.com/dotnet/Open-XML-SDK), also for the workbooks inside charts. A file without errors is not guaranteed to open: the validator does not know every rule of PowerPoint, such as the one about chart labels below.

[`tools/decks/create.mjs`](../tools/decks/create.mjs) creates files using as many options as possible. Add new options there, so that CI validates them.

## Parts of a presentation

`presentation.xml` lists the slides and the slide master. Every slide refers to a layout, and every layout to the master, through relationship files (`_rels`). Charts are separate files with their own embedded workbook. See [Structure of a PresentationML document](https://learn.microsoft.com/office/open-xml/presentation/structure-of-a-presentationml-document).

Newer features are stored as extensions (`extLst`) or as [alternate content](https://learn.microsoft.com/office/open-xml/presentation/how-to-add-transitions-between-slides-in-a-presentation), which has a fallback for apps that do not know them:

```xml
<mc:AlternateContent>
  <mc:Choice Requires="p159"><p:transition><p159:morph option="byObject"/></p:transition></mc:Choice>
  <mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback>
</mc:AlternateContent>
```

## Things that are easy to get wrong

- **Order matters.** Elements have to be in the order of the schema. `ORDER` in `test/helpers.mjs` has the ones PPTForge uses.
- **Chart labels belong to a series.** Office does not allow styles, number formats or individual labels in the `c:dLbls` of a whole chart, although the standard does. See [`dLbls`](https://learn.microsoft.com/openspecs/office_standards/ms-oi29500/953e5879-8008-4d14-a8bc-fbe39d848e0a) in the notes of Microsoft about its implementation.
- **Label positions depend on the chart type.** Area, 3D bar, doughnut and radar charts must not have one. See [`dLblPos`](https://learn.microsoft.com/openspecs/office_standards/ms-oi29500/e2b1697c-7adc-463d-9081-3daef72f656f).
- **Connectors are stored twice.** `a:stCxn` and `a:endCxn` say which objects are attached, but PowerPoint draws the line from its own position, flips and rotation until an object is moved. LibreOffice routes attached lines again, so it hides mistakes. `test/features.test.mjs` follows the path of each line instead.
- **LibreOffice crops too much** when an image with a `shape` is in a rotated group: its content stays upright. The file is fine, but rotate the image itself if this matters.
- **Radial gradients end in the corners** of a shape. The edge of a circle is at 71%, so colors after that are not visible.
- **Connection sites are numbered per shape**, counterclockwise from the top. A rectangle has 4, an ellipse has 8.
- **Decorative objects** have an [extension](https://learn.microsoft.com/openspecs/office_standards/ms-odrawxml/6146d89f-9146-415b-99e2-39e694b5a980), and no description.
- **Shades of theme colors** are `lumMod` and `lumOff`. 40% lighter is `lumMod` 60% plus `lumOff` 40%, 25% darker is `lumMod` 75%.
- **Slides are ordered by section** once there are sections, so the list of slides has to have the same order.

## Reading list

| Topic | Source |
| --- | --- |
| How Office differs from the standard | [MS-OI29500](https://learn.microsoft.com/openspecs/office_standards/ms-oi29500/a9247126-8b23-4297-b15b-fef61d56a43d) |
| PowerPoint extensions, such as morph | [MS-PPTX](https://learn.microsoft.com/openspecs/office_standards/ms-pptx/22ebe6b5-2ade-43d9-977a-98fa194725c2) |
| Accessibility rules | [Rules for the Accessibility Checker](https://support.microsoft.com/office/rules-for-the-accessibility-checker-651e08f2-0fc3-4e10-aaca-74b4a67101c1), [Accessible presentations](https://support.microsoft.com/office/make-your-powerpoint-presentations-accessible-to-people-with-disabilities-6f7772b2-2f33-4bd2-8ca7-dae3b2b3ef25) |
| XML samples created by PowerPoint, with analysis | [python-pptx analysis pages](https://python-pptx.readthedocs.io/en/latest/dev/analysis/index.html) |
| How LibreOffice reads these files | [`oox`](https://github.com/LibreOffice/core/tree/master/oox) and [`sd`](https://github.com/LibreOffice/core/tree/master/sd) modules |
| What gets lost between Microsoft Office and LibreOffice | [Converting Microsoft Office documents](https://help.libreoffice.org/latest/en-US/text/shared/guide/ms_import_export_limitations.html) |
