# Compare saved browser document versions

Open **Version history** in the Word, Excel or PowerPoint browser editor. Choose **Compare versions**, select the two saved revisions in **Before** and **After**, then choose **Compare saved versions**. The first older version and the current saved version are selected by default. From a historical preview, the previewed version is selected if it appears on the first page of history. Use **Show older versions** to add older choices.

The comparison reads both saved revisions through the authenticated history endpoints. You can compare while you have a draft open. Comparing leaves the workspace and your edits in place. If the current version changes during a comparison that uses it, reload history and try again. Cancel or close the pane to stop loading a comparison.

| Editor | Differences shown |
| --- | --- |
| Word | Added, removed or changed paragraph text. Matching paragraphs help keep insertions from shifting later changes. |
| Excel | Added, removed or reordered visible sheets and changes to projected cell values, types and formulas. Sheets are matched by name, so a rename appears as a removal and an addition. A formula result may be a value calculated by the browser editor or a cached value from the saved workbook. |
| PowerPoint | Added, removed or reordered slides and changes to projected text in shapes, tables and speaker notes. Slides are matched by their saved IDs. |

Results cover the listed content available to the browser editor. Formatting, layout, images, charts, hidden sheets, review metadata and other package data can differ even when the comparison finds no differences. This view shows up to 200 differences and may shorten long excerpts. Large changed text blocks may be matched by position. The comparison accepts up to 8 MiB of editor response data per revision and up to 100,000 projected records across the pair. Browser editor package limits also apply.
