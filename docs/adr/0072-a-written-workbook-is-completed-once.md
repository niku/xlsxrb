# ADR 0072: What Stays the Same Within 1.x, with a Workbook That Is Completed Once When It Is Written

* Status: Accepted
* Date: 2027-01-02
* Deciders: xlsxrb maintainers
* Supersedes: [ADR 0070](0070-what-stays-the-same-within-1-x.md)
* Relevant Components: [`Xlsxrb`](../../lib/xlsxrb.rb), [`docs/ARCHITECTURE.md`](../ARCHITECTURE.md)

---

## Context

From 1.0.0 on, the version number says whether an upgrade can break a program. "Does not break the public API" leaves cases open that a library for a file format meets often:

* The text of an exception is corrected.
* The writer leaves out an attribute that has its default value, so the bytes of a file differ.
* A kind of input turns out to make Excel refuse the file.
* The reader learns an element that it kept as unmapped data before.
* A version of Ruby is no longer maintained.

Each of them changes something that a program can observe. Without a rule, each would be argued again when it comes up, and a user could not tell beforehand what to rely on.

The rules for deprecation warnings and for security fixes are in [`docs/ARCHITECTURE.md`](../ARCHITECTURE.md), and stay as they are.

ADR 0070 answered these cases. For the bytes of a file it promised that the written workbook and the loaded one are equal, with one exception: a workbook assembled with the `new` methods. This was too narrow. A loaded workbook that `with` changed is completed when it is written too. A chart gets the values that its cells have now, another sheet gets selected when the first one is moved, and an object made with `new` and put into a loaded sheet lacks the same things as in an assembled workbook. A file that Excel does not open, because it lacks a required attribute, can be loaded too, and the attribute is added when the workbook is written, also when nothing was changed. This ADR replaces that promise. Everything else of ADR 0070 is unchanged and repeated here.

## Options Considered

Each case can be allowed in a patch release, in a minor release, or only in a major release. They are weighed one by one.

### The text of an exception or a warning, and the bytes of a written file

* Promise them, so that they change only in a major release: rejected. A better message, a fix of the order of elements, or a faster way to write would wait for years. Programs that compare the bytes of files break with a new version of zlib too, which xlsxrb does not control.
* Allow changes in a minor release only: rejected. A fix of what is written changes the bytes by its nature, and has to be possible in a patch release.
* Do not promise them (Selected). The class of an exception and what a file holds are promised instead, which is what a program can use.

What a file holds is compared as workbooks: the one that was written, and the one loaded from the file. They cannot always be equal. A workbook that was changed with `with`, or that a caller assembled from `Elements::Workbook.new` and the other `new` methods, does not hold everything that a file needs, or holds what no longer fits the rest, such as the values of a chart whose cells were changed. A workbook that was loaded from a file without an attribute that the schema requires, such as `dataCaption` of a pivot table, lacks that attribute:

* Fill in what is missing in `new` and `with`: rejected. A cell does not know the date system and the styles of the workbook it will be in, a chart does not know the cells of another sheet, and an object that holds more than it was given no longer says what the caller set.
* Leave it out of the file, so that the loaded workbook lacks it too: rejected. Excel needs some of it, such as a stylesheet with the format of a date, and other programs need more, such as the values of a chart.
* Write the file without the attribute that the loaded file lacks, so that an unchanged workbook always loads equal: rejected. The written file would break the schema, as the loaded one does.
* Complete it when it is written, and list what the loaded workbook can differ in: rejected. ADR 0070 did this for an assembled workbook, and the list was incomplete soon after. Each correction of it would change a promise of 1.x.
* Complete it when it is written, and promise nothing about such a workbook: rejected. A caller could not tell a completed workbook from one that lost something, and a workbook that changes with each round of loading and writing could not be told from one that does not.
* Complete it when it is written, and promise that this happens once (Selected). What is loaded from the file is the completed form, and it stays equal however often it is written and loaded. A caller can compare with that form, and a test can check the promise without a list.

### Speed and memory

* Promise the numbers that were measured: rejected. They depend on the machine, the version of Ruby, and the data, and a fix can cost some of them. That reading and writing rows as a stream takes constant memory is documented behavior, and is promised as such. The numbers are not.

### What is tagged `@api private`, and `Xlsxrb::Ooxml`

* Promise what Ruby lets a caller call: rejected. The parts that read and write XML change with most features. A method that is kept internal can be made public later without breaking a caller, and the reverse needs a major release.

### Input with which Excel does not open the file

* Reject newly found cases only in a major release: rejected. Until then the library would write files that nobody can open, and the caller would learn of it from the person who gets the file.
* Reject them in a patch release: rejected. The call worked as far as the program could see, and a file may be read by another program than Excel. A patch release must not make a running program raise.
* Reject them in a minor release, after a warning in the minor release before (Selected).

### Input that Excel opens

* Reject it in a minor release, where it is misleading or has no effect: rejected. The file was useful to somebody. It can be warned about at any time, and rejected in a major release.

### New checks in `errors`

* Only in a major release: rejected. `errors` and `valid?` are asked on purpose, and a report that misses a known problem is of less use. Nothing raises because of them.
* In a patch release: rejected. A program that refuses a workbook with errors would refuse another set of files after a bug fix.
* In a minor release (Selected).

### A word that the reader has no Symbol for

* Return the String of the file for as long as 1.x lasts, and add the Symbol in a major release: rejected. Microsoft adds words between major releases of this library, and the writer could not take the Symbol either.
* Raise for a word that is not known: rejected, as such a file could not be loaded at all.
* A minor release may return a Symbol where a String was returned (Selected). A program that handles the String is told by the documentation that it stands for a word not known yet.

### An element that the library learns later

* Keep it in `unmapped_data` as well: rejected. The value would be there twice, and the writer would have to choose one when they differ.
* Only in a major release: rejected. Most features of the file format would wait for it.
* In a minor release, with new attributes and new keys of `to_h` (Selected). Attributes and keys that exist do not change.

### A version of Ruby that is not maintained

* Drop it only in a major release: rejected. The library would carry code for a Ruby without security fixes, or make a major release without a change to the API.
* Drop it in a patch release: rejected. A bug fix must be installable for everyone who has the minor release. RubyGems keeps an older Ruby on the last version that supports it.
* Drop it in a minor release (Selected).

## Principles and Rules

What is rejected or kept internal can be opened later without breaking a caller, and the reverse needs a major release. Where a rule was in doubt, the one that can be loosened later was taken.

1. Within 1.x the names, the arguments, the types of return values, the default values, the classes of exceptions, and the meaning of everything tagged `@api public` stay. New ones may be added in a minor release.
2. Not promised are:
   * the text of exceptions and warnings
   * the bytes of a written file. The promise is that Excel opens the file without a repair, and what rule 3 says about the workbook that is loaded from it
   * numbers for speed and memory
   * everything tagged `@api private`, and everything under `Xlsxrb::Ooxml`, also where Ruby lets a caller use it
3. What is loaded from a written file is equal to what was written, in two steps. This is about a workbook whose written file Excel opens, and not about one that `errors` reports as wrong, such as one with every sheet hidden:
   * A workbook made with `Xlsxrb.build` or a stream, and a workbook that was loaded from a file that Excel opens and not changed, load equal to what was written.
   * A workbook that was changed with `with`, assembled from `new`, or loaded from a file that Excel does not open, such as one that lacks a required attribute, is completed when it is written. This concerns the values that a chart holds of the cells it refers to, the selected sheet, what `new` leaves out, the raw value and the date system of cells, a required attribute that the loaded file lacks, and the like. What is loaded from the file is the completed form, and writing and loading it again gives an equal workbook every time.
4. Input with which Excel does not open the file may be rejected in a minor release, after a warning in the minor release before.
5. Input that Excel opens is newly rejected only in a major release.
6. `errors` may report more in a minor release.
7. A reader of an enumeration returns a String only for a word that xlsxrb does not know. A minor release may return a Symbol for it.
8. An element that xlsxrb learns to read may add attributes and keys of `to_h`, and leave `unmapped_data`, in a minor release. Attributes and keys that exist do not change.
9. Support for a version of Ruby whose maintenance has ended may be dropped in a minor release, and not in a patch release.

## Consequences

* A test that compares the text of a message, or the bytes of a file, can fail after a patch release. Compare the class of the exception, or the loaded workbook.
* To compare a workbook that was changed, assembled, or loaded from a file that Excel does not open with what is read back, a program writes and loads it once first, and compares with the result.
* A program that copies `unmapped_data` of its own accord has to look at the changelog of each minor release.
* These rules hold from 1.0.0 on. Until then a minor release may break the public API, after a warning.
