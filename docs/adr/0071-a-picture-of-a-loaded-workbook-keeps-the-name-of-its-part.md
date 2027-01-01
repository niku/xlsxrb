# ADR 0071: A Loaded Drawing, Chart, or Pivot Table Is Written as It Was Read, with the Names of Its Pictures

* Status: Accepted
* Date: 2027-01-01
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0063](0063-a-loaded-drawing-that-is-only-moved-keeps-what-was-read.md)
* Relevant Components: [`Xlsxrb.load` and `Xlsxrb.write`](../../lib/xlsxrb.rb), `Xlsxrb::Elements::Image`, `Xlsxrb::Elements::BackgroundImage`, `Xlsxrb::Elements::HeaderFooterImage`, `Xlsxrb::Elements::Shape`, `Xlsxrb::Elements::Chart`, `Xlsxrb::Elements::PivotTable`

---

## Context

`Xlsxrb.write(target, workbook)` writes a new file from the model. An image, a shape, a chart, and a pivot table were written from the attributes of their classes, so what a class does not hold was not in the new file. A caller who loaded a workbook, changed one cell, and wrote it lost, without a message:

* the theme style of a shape (`xdr:style`), groups of shapes, and connectors;
* a chart title that is linked to a cell, a second category axis that is shown, the style and color parts of a chart, and the other content of a chart that has no keyword;
* the settings of a pivot table that `pivot_table` has no keyword for, and the records of its cache.

These losses were found one at a time, and each fix added attributes to a class. The files that callers load come from Excel, which uses more of DrawingML and of the pivot table schema than a builder does.

A cell, a style, a table, and the settings of a sheet are different: the model holds what the file has for them, and contract tests compare a loaded workbook with the one read back from its copy.

ADR 0056 decided that an object that is not changed is written as it was read, and that a changed one is written from its attributes. A caller who moved a shape or gave a picture another size lost the theme style, the links, and the names that Excel gives to objects, although nothing of the look had changed. ADR 0063 took the place out of the attributes that decide, since a place is the one change that needs no knowledge of what is in the object: an anchor states it around the object.

ADR 0063 also gave every part a new name, so that the names are unique in the new file. The name of a picture is the one name of a part that a caller sees: `filename` of an image, of a background image, and of an image in a header or a footer returns it. A file of another application has names such as `image.png`, and in a file of Excel the numbers need not follow the order of the sheets. Such a workbook was not equal to the one loaded from its copy, in nothing but these names, while [ADR 0070](0070-what-stays-the-same-within-1-x.md) promises that it is.

## Options Considered

### Option A: Add attributes until the classes hold everything

Rejected. The schemas of DrawingML charts and of pivot tables are larger than the rest of SpreadsheetML together. Each attribute needs a keyword, a reader, a check, and a test, and a file from a newer Excel has elements that no release of xlsxrb knows.

### Option B: Keep every part of a loaded file and write it back unless the model changed

Rejected for now. It would also keep macros, external connections, and parts whose meaning depends on parts that did change, such as a calculation chain. That a part the model does not hold is not written keeps the content of a file from an unknown source from passing through xlsxrb unread ([ADR 0021](0021-hyperlink-uri-scheme-validation-boundary.md)).

### Option C: Keep the source of these objects next to their attributes, and write it when the attributes are those that were read (Selected)

These are the classes that hold the least of what a file has, and each object is a closed piece of the file: an anchor in a drawing part, a chart part, a pivot table part with its cache. Four choices were made within this option:

* A changed object is written from its attributes. Merging the change into the source was rejected: it has to know where each attribute lives in a source that the class does not model, and a wrong place gives a file that shows neither the old object nor the new one.
* A picture or a shape that is only moved keeps what was read, in a new anchor. Three other limits were weighed:
  * Its rotation, its name, and its description too: not chosen. They are in the content, each in its own place, and can be added later.
  * A member of a group: not chosen. The place of a member is a part of the group, and the attributes do not say where the group is.
  * The place and the size that the content states beside the anchor, left as they were read: not chosen. A picture would be read back with its old size. They are written as they are for an object that is written from its attributes, which Excel opens.
* An object whose source has a relationship of a kind that xlsxrb does not write is written from its attributes. Keeping the source and leaving the relationship out was rejected: the source goes on naming the relationship, and Excel refuses a file with such a name.
* Images are included, although their class holds nearly all of a picture. They share the drawing part with shapes and charts, and one rule covers every anchor of a drawing.

### The names of pictures

* Give them anew, as ADR 0063 did, and leave `filename` out of `==` or out of the promise: rejected. A caller who looks for a picture by its name would not find it in the copy, and a name that `to_h` shows and `==` does not see is a trap.
* Take every name as the file or the caller gives it: rejected. A name with a slash, or one that a package cannot have, makes a file that does not open or that unpacks to another place, and two pictures with one name cannot both have it.
* Keep a name that is valid and that no other picture of the workbook has, and give the others anew (Selected). The check is against the characters that the specification of packages allows in a name, and not against a list of what is dangerous.
* Do the same for built and streamed workbooks: rejected. Their pictures come as bytes, mostly without a name, and a stream writes a part before it knows the names of the later ones. Their files stay as they are.
* Keep the names of the other parts too, such as those of drawings and charts: not chosen. No attribute shows them, so nothing is gained for a caller.

## Principles and Rules

1. An image, a shape, a chart, and a pivot table of a loaded workbook that are not changed are written as they were read:
   What their classes do not hold is in the new file as it was in the old one. Ids and the names of parts are given anew, so that they are unique in the new file. The names of pictures are the exception of rule 13.
2. Changed means given other attributes than those of its place:
   An object that `with` returns with another attribute that differs is written from its attributes, as a built one is, and what its class does not hold is not written for it. This stays so if the attribute is set back later. `with` that changes nothing returns an object that is still written as read.
3. One object does not decide for another:
   A changed chart leaves the other charts, shapes, and pivot tables of its sheet as they were read. A drawing object that no class stands for, such as a connector, stays in its place among the others as long as its sheet is in the workbook. A connector whose shape is no longer in the drawing is written without the connection.
4. A group is one object:
   It is written as read while everything that was read from it is in the workbook and unchanged, also in its place. Otherwise the rest of its members are written from their attributes, without the group.
5. The place of an image, a shape, and a chart is separate from the rest:
   The place is the columns and rows with their offsets, the size, and `edit_as`. An object that is only moved or resized gets a new anchor and keeps the rest as read, however often it is moved. A rotation is not a part of the place. An object from an anchor with a position in the sheet instead of cells gets an anchor at a cell. An object that shares its anchor with something else, or whose anchor has other attributes than `editAs`, is written from its attributes in another place. A changed title of a chart keeps the frame of the chart.
6. Equality, `hash`, `to_h`, `inspect`, and pattern matching do not see the source:
   A loaded object is equal to a built one with the same attributes ([ADR 0058](0058-one-dsl-for-built-and-streamed-workbooks.md)). Two files written from equal workbooks can differ in what the classes do not hold.
7. The source is kept only when every relationship in it is of a kind that xlsxrb writes itself:
   These are a picture, a hyperlink, the style and the colors of a chart, and the cache of a pivot table with its records. An object with another one, such as an OLE object, a link of a chart to another workbook, or the external connection of a pivot cache, is written from its attributes. So is one in a part that declares a document type. The target of a hyperlink is passed on as [ADR 0021](0021-hyperlink-uri-scheme-validation-boundary.md) says. The limits on the size of a loaded file count the source.
8. A reference inside the source names what the attributes name:
   A chart that is written as read names its cells as the file did. A sheet that `with` gives another name leaves the source at the old name, as it leaves the formulas and the attributes, so an object written from them would point there too. What changes a reference in the attributes for a sheet that is renamed changes it in the source.
9. Values that Excel stores from cells are not left stale:
   The values cached in a chart are taken from the cells of the workbook when it has them. The cache of a pivot table whose source sheet has other rows than the file is marked to be refreshed when Excel opens the file.
10. An object given to another workbook is written from its attributes:
    The source belongs to the file it was read from, and so do the formats and the parts that it names.
11. `Xlsxrb.read` and a stream are not concerned:
    A stream does not hold the parts of a file.
12. The rest of the file follows the rule it had:
    A part that the model does not hold, such as a macro or a chart sheet, is not written.
13. A picture of a loaded workbook is written under the name that `filename` gives:
    This holds for the images on the sheets, behind them, and in their headers and footers, whether they are changed or not, for one that a caller puts into the workbook, and for a picture in a chart that is written as read. The folder is always the one for pictures. A name is given anew if it has a character that the name of a part cannot have, such as a space or a letter outside ASCII, or an extension that is not the one of the picture, and if another picture of the workbook has the name, without regard to case. The first picture keeps it. The same picture under one name is in the file once.
14. The pictures of a built, a streamed, and an assembled workbook have the names of this library:
    These are `image1.png` and so on, `sheet1_bg.png`, and `hf_image1.png`. An assembled workbook is one that `Elements::Workbook.new` made, also from the sheets of a loaded one.

## Consequences

* A caller can load a workbook from Excel, change cells, and write it without losing the look of its charts and shapes.
* A shape or a picture of a template can be put in another place without losing its look.
* A line that is connected with a moved shape keeps the connection and its own place. Excel does not draw it anew when it opens the file.
* A loaded workbook holds the source text of these parts, which takes memory in proportion to their size. Pictures are held once, and writing a chart as it was read takes less time than building it from its attributes.
* A defect in how a class writes an object does not show for a file that is loaded and written without a change of that object. A test of what the attributes hold has to leave the source out, or it compares the source with itself.
* A workbook that is loaded, written, and loaded again has the same `filename` for its pictures.
* A picture that is in the loaded file twice, under two names, is in the new file twice.
* The names that a file gives reach the new file, so what may be in them is a part of the safety of the writer.
* A part that breaks the schema in the loaded file breaks it in the new one.
* A relationship type that is not in rule 7 costs the object its source, not the file its safety.
