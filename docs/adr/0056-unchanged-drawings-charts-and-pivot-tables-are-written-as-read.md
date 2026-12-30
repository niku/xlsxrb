# ADR 0056: A Drawing, a Chart, and a Pivot Table That Are Not Changed Are Written as They Were Read

* Status: Superseded by [ADR 0063](0063-a-loaded-drawing-that-is-only-moved-keeps-what-was-read.md)
* Date: 2026-12-29
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb.load` and `Xlsxrb.write`](../../lib/xlsxrb.rb), `Xlsxrb::Elements::Image`, `Xlsxrb::Elements::Shape`, `Xlsxrb::Elements::Chart`, `Xlsxrb::Elements::PivotTable`

---

## Context

`Xlsxrb.write(target, workbook)` writes a new file from the model. An image, a shape, a chart, and a pivot table were written from the attributes of their classes, so what a class does not hold was not in the new file. A caller who loaded a workbook, changed one cell, and wrote it lost, without a message:

* the theme style of a shape (`xdr:style`), groups of shapes, and connectors;
* a chart title that is linked to a cell, a second category axis that is shown, the style and color parts of a chart, and the other content of a chart that has no keyword;
* the settings of a pivot table that `pivot_table` has no keyword for, and the records of its cache.

These losses were found one at a time, and each fix added attributes to a class. The files that callers load come from Excel, which uses more of DrawingML and of the pivot table schema than a builder does.

A cell, a style, a table, and the settings of a sheet are different: the model holds what the file has for them, and contract tests compare a loaded workbook with the one read back from its copy.

## Options Considered

### Option A: Add attributes until the classes hold everything

Rejected. The schemas of DrawingML charts and of pivot tables are larger than the rest of SpreadsheetML together. Each attribute needs a keyword, a reader, a check, and a test, and a file from a newer Excel has elements that no release of xlsxrb knows.

### Option B: Keep every part of a loaded file and write it back unless the model changed

Rejected for now. It would also keep macros, external connections, and parts whose meaning depends on parts that did change, such as a calculation chain. That a part the model does not hold is not written keeps the content of a file from an unknown source from passing through xlsxrb unread ([ADR 0021](0021-hyperlink-uri-scheme-validation-boundary.md)).

### Option C: Keep the source of these objects next to their attributes, and write it when the attributes are those that were read (Selected)

These are the classes that hold the least of what a file has, and each object is a closed piece of the file: an anchor in a drawing part, a chart part, a pivot table part with its cache. Three choices were made within this option:

* A changed object is written from its attributes. Merging the change into the source was rejected: it has to know where each attribute lives in a source that the class does not model, and a wrong place gives a file that shows neither the old object nor the new one.
* An object whose source has a relationship of a kind that xlsxrb does not write is written from its attributes. Keeping the source and leaving the relationship out was rejected: the source goes on naming the relationship, and Excel refuses a file with such a name.
* Images are included, although their class holds nearly all of a picture. They share the drawing part with shapes and charts, and one rule covers every anchor of a drawing.

## Principles and Rules

1. An image, a shape, a chart, and a pivot table of a loaded workbook that are not changed are written as they were read:
   What their classes do not hold is in the new file as it was in the old one. Ids and the names of parts are given anew, so that they are unique in the new file.
2. Changed means given other attributes:
   An object that `with` returns with an attribute that differs is written from its attributes, as a built one is, and what its class does not hold is not written for it. This stays so if the attribute is set back later. `with` that changes nothing returns an object that is still written as read.
3. One object does not decide for another:
   A changed chart leaves the other charts, shapes, and pivot tables of its sheet as they were read. A drawing object that no class stands for, such as a connector, stays in its place among the others as long as its sheet is in the workbook. A connector whose shape is no longer in the drawing is written without the connection.
4. A group is one object:
   It is written as read while everything that was read from it is in the workbook and unchanged. Otherwise the rest of its members are written from their attributes, without the group.
5. The frame and the content of a chart are separate:
   Moving or resizing a chart writes a new frame and keeps the chart as read, and a changed title keeps the frame.
6. Equality, `hash`, `to_h`, `inspect`, and pattern matching do not see the source:
   A loaded object is equal to a built one with the same attributes ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)). Two files written from equal workbooks can differ in what the classes do not hold.
7. The source is kept only when every relationship in it is of a kind that xlsxrb writes itself:
   These are a picture, a hyperlink, the style and the colors of a chart, and the cache of a pivot table with its records. An object with another one, such as an OLE object, a link of a chart to another workbook, or the external connection of a pivot cache, is written from its attributes. So is one in a part that declares a document type. The target of a hyperlink is passed on as [ADR 0021](0021-hyperlink-uri-scheme-validation-boundary.md) says. The limits on the size of a loaded file count the source.
8. A reference inside the source is not rewritten:
   A chart that is written as read names its cells as the file did. A sheet that is renamed leaves it pointing at the old name, as it does for a formula. The attributes hold the same name, so an object written from them would point there too.
9. Values that Excel stores from cells are not left stale:
   The values cached in a chart are taken from the cells of the workbook when it has them. The cache of a pivot table whose source sheet has other rows than the file is marked to be refreshed when Excel opens the file.
10. An object given to another workbook is written from its attributes:
    The source belongs to the file it was read from, and so do the formats and the parts that it names.
11. `Xlsxrb.read` and a stream are not concerned:
    A stream does not hold the parts of a file.
12. The rest of the file follows the rule it had:
    A part that the model does not hold, such as a macro or a chart sheet, is not written.

## Consequences

* A caller can load a workbook from Excel, change cells, and write it without losing the look of its charts and shapes.
* A loaded workbook holds the source text of these parts, which takes memory in proportion to their size. Pictures are held once, and writing a chart as it was read takes less time than building it from its attributes.
* A defect in how a class writes an object does not show for a file that is loaded and written without a change of that object. A test of what the attributes hold has to leave the source out, or it compares the source with itself.
* A part that breaks the schema in the loaded file breaks it in the new one.
* A relationship type that is not in rule 7 costs the object its source, not the file its safety.
