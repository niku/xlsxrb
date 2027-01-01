# ADR 0070: What Stays the Same Within 1.x

* Status: Superseded by [ADR 0072](0072-a-written-workbook-is-completed-once.md)
* Date: 2027-01-01
* Deciders: xlsxrb maintainers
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

## Options Considered

Each case can be allowed in a patch release, in a minor release, or only in a major release. They are weighed one by one.

### The text of an exception or a warning, and the bytes of a written file

* Promise them, so that they change only in a major release: rejected. A better message, a fix of the order of elements, or a faster way to write would wait for years. Programs that compare the bytes of files break with a new version of zlib too, which xlsxrb does not control.
* Allow changes in a minor release only: rejected. A fix of what is written changes the bytes by its nature, and has to be possible in a patch release.
* Do not promise them (Selected). The class of an exception and what a file holds are promised instead, which is what a program can use.

What a file holds is compared as workbooks: the one that was written, and the one loaded from the file. A workbook that a caller assembled from `Elements::Workbook.new` and the other `new` methods does not hold everything that a file needs:

* Fill in what is missing in `new`: rejected. A cell does not know the date system and the styles of the workbook it will be in, and an object that holds more than it was given no longer says what the caller set.
* Leave it out of the file, so that the loaded workbook lacks it too: rejected. Excel needs some of it, such as a stylesheet with the format of a date, and other programs need more.
* Complete it when it is written, and except such a workbook from the promise (Selected).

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
   * the bytes of a written file. The promise is that Excel opens the file without a repair, and that the file loads as a workbook equal to the one that was written.
     The one exception is a workbook that a caller assembled from `Elements::Workbook.new` and the other `new` methods. It is completed when it is written, such as with the raw value and the date system of its cells, the styles of the workbook and its sheets, and the selected first sheet, so the workbook that is loaded holds what the assembled one left out. To get the completed form, load what was written, or make the workbook with `Xlsxrb.build`
   * numbers for speed and memory
   * everything tagged `@api private`, and everything under `Xlsxrb::Ooxml`, also where Ruby lets a caller use it
3. Input with which Excel does not open the file may be rejected in a minor release, after a warning in the minor release before.
4. Input that Excel opens is newly rejected only in a major release.
5. `errors` may report more in a minor release.
6. A reader of an enumeration returns a String only for a word that xlsxrb does not know. A minor release may return a Symbol for it.
7. An element that xlsxrb learns to read may add attributes and keys of `to_h`, and leave `unmapped_data`, in a minor release. Attributes and keys that exist do not change.
8. Support for a version of Ruby whose maintenance has ended may be dropped in a minor release, and not in a patch release.

## Consequences

* A test that compares the text of a message, or the bytes of a file, can fail after a patch release. Compare the class of the exception, or the loaded workbook.
* A program that copies `unmapped_data` of its own accord has to look at the changelog of each minor release.
* These rules hold from 1.0.0 on. Until then a minor release may break the public API, after a warning.
