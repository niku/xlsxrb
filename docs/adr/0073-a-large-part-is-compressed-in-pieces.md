# ADR 0073: A Large Part Is Compressed in Pieces

* Status: Accepted
* Date: 2027-01-02
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::Ooxml::ChunkedDeflate`](../../lib/xlsxrb/ooxml/chunked_deflate.rb), [`Xlsxrb::Ooxml::ZlibStream`](../../lib/xlsxrb/ooxml/zlib_stream.rb)

---

## Context

Each part of a file, such as a sheet, was one deflate stream that was made from its start to its end. At level 6, most of the time of a write is spent in zlib, in one thread, while other cores wait. Threads can only share this work if the data is cut into pieces that are compressed separately.

The deflate format allows this. Each piece but the last ends with a full flush, and the pieces that are put one after the other are one valid stream, which every reader takes. pigz has written such files since 2007.

How the data is cut decides the bytes and the size of every file with a large part. It also decides how much of the work can be done at the same time, which is the subject of ADR 0074. The aim is that the bytes of a file are the same everywhere: for every number of threads, and so on every machine.

## Options Considered

### When the data is cut

* Always, whether there are threads or not (Selected). Without threads, the caller's thread compresses each piece. This needs no special case for a machine with one core, nor for WebAssembly, where no thread can be made.
* Only if there are threads, with at least 1 by default so that the bytes match: rejected. xz does this with `-T0` since 5.4.2. On one core it needs two threads for no speed, and where no thread can be made the cutting has to be done without threads anyway.
* Only if there are threads, with the bytes of version 0.5.2 for none: rejected. With two formats, the bytes depend on the number of threads, and through its default on the machine. The bytes of 0.5.2 were not promised ([ADR 0072](0072-a-written-workbook-is-completed-once.md)).

### Whether a piece knows the data before it

* Each piece gets the last 32 KiB before it as a dictionary (Selected). Deflate refers to at most 32 KiB, so a piece loses almost nothing by being cut. pigz does the same. It costs a copy of 32 KiB for each piece and the code that hands it on. The time was within 1% of the one without it, and the memory was the same.
* No dictionary: rejected. A piece cannot refer to the text before it, and the file grows with the number of pieces. With 1 MiB, it was larger than one stream by up to 0.29, 0.45, and 0.61% at levels 1, 6, and 9. With the dictionary, this is 0.03, 0.04, and 0.02%.

### How large a piece is

The size was measured and is not derived. Small and large pieces both cost time, for different files:

* Each piece needs a call of zlib, for which Ruby gives its lock up. In a process whose other threads are busy with Ruby code, getting it back takes up to 100 ms for each of these threads. So such a write takes longer the more pieces there are.
* A part that is smaller than a piece, and what is left of a part after its last full piece, is compressed by the caller's thread. So large pieces leave threads without work.

These are the seconds of a write with the default of 7 threads on a machine with 8 cores, with Ruby 4.0 and YJIT, and the largest growth of five files against one stream at levels 1, 6, and 9. The large sheet has 57,000 rows of 140 cells. The 50 sheets have about 1.2 MB of XML each. The busy process writes 3,000 rows of 50 cells next to four threads that compute in Ruby, at level 6, with 7 threads for compression and with 1. From 8 MiB on, the growth is that of the large sheet only.

| Piece | Growth in % | Large sheet, level 1 | Level 6 | 50 sheets, level 6 | Busy process, 7 | 1 |
|---|---|---|---|---|---|---|
| 128 KiB | 0.31, 0.21, 0.29 | 1.01 | 1.00 | 0.39 | 24.3 | 55.8 |
| 256 KiB | 0.20, 0.05, 0.03 | 0.94 | 0.96 | 0.39 | 14.9 | 29.0 |
| 512 KiB | 0.12, 0.03, 0.03 | 0.88 | 0.94 | 0.47 | 10.9 | 17.1 |
| 1 MiB | 0.03, 0.04, 0.02 | 0.86 | 0.91 | 0.66 | 9.2 | 11.8 |
| 2 MiB | 0.02, 0.01, 0.02 | 0.82 | 0.91 | as without threads, 0.74 | 9.1 | 9.6 |
| 4 MiB | 0.01, 0.01, 0.01 | 0.81 | 0.92 | as without threads | 8.6 | 8.6 |
| 8 MiB | 0.00, 0.00, 0.00 | 0.84 | 0.96 | as without threads | not measured | not measured |
| 16 MiB | 0.00, 0.00, not measured | 0.84 | 1.03 | as without threads | not measured | not measured |

For large sheets the time is lowest at 2 to 4 MiB at level 1 and at 1 to 2 MiB at level 6, and for the 50 sheets at 128 to 512 KiB. From 512 KiB to 2 MiB, no large sheet took more than 10% longer than with its best size at level 1, and 3% at level 6.

* 1 MiB (Selected). Large sheets and a write in a busy process are close to their best time, and a sheet of more than 1 MiB still has work for a thread. The exact number is a compromise between the files that were measured.
* 512 KiB: rejected, as the closest one. The 50 sheets take 0.47 seconds in place of 0.66. But a write in a busy process takes 10.9 seconds in place of 9.2, and 17.1 in place of 11.8 with one thread, and that process is the case that version 0.5.3 set out to fix. The 50 sheets are faster with 1 MiB than with 0.5.2 too (0.66 and 0.83). At the default level 1, the file grows by 0.12% in place of 0.03%.
* 128 and 256 KiB: rejected. They are the fastest for the 50 sheets, at 0.39 seconds. But a write in a busy process takes 14.9 and 24.3 seconds, and large sheets take 9 to 18% longer at level 1.
* 2 MiB: rejected. Large sheets take up to 7% less time at level 1. But sheets of 1 to 2 MiB would get no thread.
* 4 MiB and more: rejected. Sheets of up to that size would get no thread, level 6 gets slower from there on, and from 8 MiB on it takes more memory: 233 MB in place of 193 for the large sheet, and 300 with 16 MiB.

What other products do:

| Product | Piece | Dictionary |
|---|---|---|
| pigz | 128 KiB | The 32 KiB before. It is a program in C, where no lock makes a small piece expensive. |
| klauspost/pgzip (Go) | 1 MiB. Its documentation gives its figures for 250 KB. | The 16 KiB before |

## Principles and Rules

1. A part of 1 MiB or more is cut after every 1 MiB, and each piece but the first gets the last 32 KiB of data before it as its dictionary. The result is one raw deflate stream.
2. A part below 1 MiB is one ordinary deflate stream.
3. Level 0 is not cut, as it compresses nothing.
4. The bytes of a part depend on its data, the level, and the version of zlib, and on nothing else. So they are the same on every machine with the same zlib.

## Consequences

* The size of a piece and the dictionary fix the bytes of every file with a part of 1 MiB or more. To change either of them later changes these bytes.
* Such a file has other bytes than in 0.5.2, and holds the same. It was larger by at most 0.03% at level 1, 0.17% at level 3, 0.04% at level 6, and 0.02% at level 9. No option writes the bytes of 0.5.2. Smaller parts, and all parts at level 0, keep their bytes.
* Cutting costs little time without threads. 57,000 rows of 140 cells took 1.15 seconds, and 1.13 as one stream, at level 1, and 3.54 and 3.53 at level 6. 28,500 rows took 11.2 and 11.3 at level 9.
