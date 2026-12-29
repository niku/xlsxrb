# ADR 0055: Streamed Shared Strings Are Held in Bounded Memory

* Status: Accepted
* Date: 2026-12-29
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb), [`Xlsxrb::Ooxml::SharedStringsWriter`](../../lib/xlsxrb/ooxml/shared_strings_writer.rb)

---

## Context

A workbook that is streamed writes each row to the target and forgets it, but it held every different text of its cells until the end, because `xl/sharedStrings.xml` was written last. The memory grew with the number of different texts: 1,000,000 rows of four different texts of 35 bytes took about 900 MB. A server that writes several such files at once runs out of memory, and the caller finds out only with the data of production.

`shared_strings: false` avoids this by writing each text into its cell. A caller had to know of it, and files with it take longer to read. The option should be a choice of the form of the file and not a condition for a large one.

[ADR 0022](0022-no-dedicated-shared-strings-count-limit.md) is about the table of a file that is read. It decided against a limit in the public API and left room for holding less in memory internally. This decision does that for writing. What ADR 0022 says about reading stays in force.

## Options Considered

### Option A: Compress the texts as they arrive, and know a text by a fingerprint (Selected)

The element of a new text is compressed at once, and what is compressed goes to a temporary file when it is large. To find a text that repeats, the writer keeps a hash and a checksum of it in place of the text. When the table of fingerprints is full, texts that are not in it are added again each time they occur.

It needs a constant amount of memory, writes the same form of file, and takes less time than before for many different texts, because fewer objects are made and collected. The price is that two different texts can be taken for one with the probability below.

### Option B: Write new texts into their cells once a limit is reached

Rejected. It needs no temporary file, but the index holds the texts themselves, so the same memory knows fewer of them, and a file whose second half has inline strings takes longer to read. The form of a file would change with its size.

### Option C: Read a text with an equal fingerprint back and compare it

Rejected. It excludes the error of Option A. But the text is in a compressed stream, so finding it again needs blocks that can be read on their own, an index of them, and a read from the disk for each cell whose text repeats, which is the common case. That cost is paid by every file for an error that is not expected to occur in any.

### Option D: Use a cryptographic digest as the fingerprint

Rejected. It makes the error less probable, which has no practical effect at the numbers below, takes longer for each cell, and knows fewer texts in the same memory.

### Option E: Document `shared_strings: false` for large files, or make it the default

Rejected. The documentation is read after the process has run out of memory. As the default it makes files that take longer to read, also where the texts repeat.

### Option F: Add an option for the limits

Rejected for the reason ADR 0022 gives: how a file stores its texts is a detail that the caller cannot be expected to tune.

## Probability of a Wrong Text

Two texts are taken for one if both their `String#hash` and their CRC-32 are equal. In a 64-bit Ruby the hash is an Integer of 63 bits, or of 62 in Ruby 4.1, where it is not negative. With the 32 bits of the checksum a fingerprint has at least 94. The hash is keyed anew in each process, so texts that collide cannot be prepared.

For a table of n = 1,048,576 fingerprints:

* That any two of them are equal: n² / 2 / 2⁹⁴ = 2⁻⁵⁵, about 2.8 × 10⁻¹⁷.
* That a further text is equal to one of them: n / 2⁹⁴ = 2⁻⁷⁴, about 5.3 × 10⁻²³ for each such text. For a file of 4,000,000 different texts the sum is about 1.9 × 10⁻¹⁶.

A program that writes one file of 4,000,000 different texts each second would write one wrong text in about 170 million years. These numbers assume that the hash is distributed evenly.

## Principles and Rules

1. The memory that a streamed workbook takes for its shared strings has a constant limit, whatever the number of texts, and no option is needed for it:
   What is held is at most about 40 MB: 34 MB of fingerprints, 2 MB of texts, and 4 MB of compressed texts. A process that writes one workbook of 4,000,000 different texts grew by 70 to 100 MB, with the objects that wait for the garbage collector. Workbooks that are written at the same time each have their own.
2. A text is stored once as long as the writer knows it:
   The first texts are held themselves, and compared as they are, so a small file does not depend on fingerprints. Later ones are known by their fingerprint. When 1,048,576 are known, other texts are added at each use. The cells read the same, and the file is larger.
3. Equal fingerprints are equal texts:
   The probability above is accepted. Where a hash has fewer bits, as in a 32-bit Ruby and in WebAssembly, no fingerprints are used, and the texts are held themselves up to about 32 MB.
4. A temporary file has no name in the file system:
   It is gone when the workbook is closed, when the block raises or is interrupted, and when the process is killed.
5. Nothing is written to a temporary file for a target that is itself in memory:
   This holds for a `StringIO`, for the String that `Xlsxrb.write` returns, and for a password. The texts of a workbook that is encrypted do not reach the disk in the clear.
6. A temporary file is not required:
   If none can be made, or if the disk becomes full, the compressed texts stay in memory, and the file that is written is the same.
7. `count` and `uniqueCount` are left out of the `sst` element of a streamed workbook:
   They precede the texts and are not known when the first one is compressed. The schema has both as optional.
8. `Xlsxrb.write` of an `Elements::Workbook` compares the texts themselves:
   The workbook holds them all, so a fingerprint would save little memory and add the possibility of an error.
9. `shared_strings: false` stays, for a program that needs the texts in the cells.
