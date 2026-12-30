# ADR 0065: `with` That Loses a Format of the File Says So, and Takes `discard_unsupported: true` as Consent

* Status: Accepted
* Date: 2026-12-30
* Deciders: xlsxrb maintainers
* Relevant Components: `Xlsxrb::Elements::Image#with`, `Xlsxrb::Elements::Shape#with`, `Xlsxrb::Elements::Chart#with`, `Xlsxrb::Elements::PivotTable#with`

---

## Context

An image, a shape, a chart, and a pivot table of a loaded workbook are written as they were read until `with` changes them, and from their attributes after that ([ADR 0063](0063-a-loaded-drawing-that-is-only-moved-keeps-what-was-read.md)). What the class does not hold is then not in the new file: a caller who turns a shape by ten degrees loses its theme style, and one who changes the gap between the columns of a chart loses the data labels that are taken from cells.

The call that loses them succeeds, the object it returns looks complete, and the loss shows only when somebody opens the file and compares it with the old one. A value that a caller gives is written or rejected ([ADR 0053](0053-a-value-that-is-given-is-written-or-rejected.md)); nothing said the same for what a file had given.

## Options Considered

### Option A: Say it in the documentation only

Rejected. The README said it since these objects are kept. A caller who does not know that a shape has a theme style does not look for the sentence.

### Option B: Raise or warn at every change of a loaded object

Rejected. Most changes lose nothing. Excel states hundreds of defaults in a chart, and a message that is wrong most of the time is turned off.

### Option C: Compare the source with what the writer makes of the same attributes, and name what is lost (Selected)

The comparison needs no list of what each class holds, so a class that learns an attribute stops the message by itself. Three choices were made within this option:

* What is compared:
  * The two texts, limited to formats that are known to matter: chosen. A table names each format in words, and only these are reported.
  * Every difference: not chosen. Ids, languages, cached values, and defaults differ in every file from Excel.
  * What the reader leaves unread, noted while it reads: not chosen. It makes every load slower for a message that few calls need, and three readers would have to agree with the writer.
* When it is said:
  * At `with`: chosen. The line of the caller that loses the format is known, and the caller can still decide.
  * At `Xlsxrb.write`: not chosen. The line that is named there is not the one to change, and a program that writes for others cannot answer.
* How a caller agrees to the loss:
  * A keyword of `with`: chosen. It stands at the call that loses something, and nothing else is allowed by it.
  * A method that drops the source: not chosen. It loses the formats when it is called, also if nothing is changed later.
  * A switch of `Xlsxrb.load`: not chosen. It would silence every object of the file.

## Principles and Rules

1. `with` of a loaded image, shape, chart, or pivot table that makes the file lose a format says which:
   The message names the formats in words with their element, such as "the theme style (xdr:style)". In 0.4.x it is a warning through `Xlsxrb::Deprecation`. From 0.5.0 on it is an `ArgumentError`, and no object is returned.
2. `discard_unsupported: true` is the consent of the caller:
   The call then makes the same object without a message. It permits a loss and does not cause one: a call that changes only the place, or nothing, keeps what was read. The keyword takes true or false, and only these four classes have it.
3. A format is named only when the file has it, the new object does not, and the difference can be seen or changes what the object does:
   Ids, languages, cached values, and an attribute that states a default are not named. A format that has no effect in the file, such as the lines to data labels that stand at their points, is not either.
4. A format that the change replaces is not lost:
   A chart whose title shows a cell and that is given another title loses no link that the caller has not replaced.
5. A loss that is not in the table is a defect of the table:
   It gives no message. A test compares every object in the fixtures, which hold files saved by Excel, and fails for a loss that has neither a name nor a reason for having none.
6. The formats are gone after the first change:
   `with` of an object that was already changed gives no second message.
7. These ways of losing a format give no message, since no `with` of the object is called:
   A member of a group whose other member is changed or taken out, an object that is given to another workbook, a pivot table whose workbook was given other styles, and one whose source sheet was taken out ([ADR 0063](0063-a-loaded-drawing-that-is-only-moved-keeps-what-was-read.md)).

## Consequences

* A caller learns of the loss at the call that causes it, and can move the object, leave it as it is, or accept the loss.
* Shapes that Excel draws have a theme style, so nearly every change of one other than its place gives the message. The style gives such a shape its colors, and the loss is one that can be seen.
* A change of a loaded object writes it once to compare, if the source has one of the formats. Loading and writing take the time they took.
* A format that a class learns to hold needs no change of the table. The test of the table then fails for the format, and the entry is taken out.
