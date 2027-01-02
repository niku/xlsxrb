# ADR 0074: A File Is Compressed in Threads Next to the Caller's

* Status: Accepted
* Date: 2027-01-02
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb.write`](../../lib/xlsxrb.rb), [`Xlsxrb::Ooxml::ChunkedDeflate`](../../lib/xlsxrb/ooxml/chunked_deflate.rb), [`Xlsxrb::Ooxml::ZipWriter`](../../lib/xlsxrb/ooxml/zip_writer.rb)

---

## Context

Writing a large sheet has two kinds of work: making its XML, which is Ruby code and holds the lock that lets one thread at a time run Ruby (the GVL), and compressing it, which zlib does without that lock. They took turns in one thread. At level 6 most of the time of a write is spent in zlib while the other cores wait, and [ADR 0009](0009-default-zip-compression-level.md) chose level 1, whose files are larger, for that reason.

[ADR 0073](0073-a-large-part-is-compressed-in-pieces.md) cuts a large part into pieces that can be compressed at the same time, with the same bytes however many threads do it.

A library that makes threads does something that its caller may not expect: it uses other cores, takes more memory, and can fail in ways that a single thread does not. This needs rules that a caller can rely on. The first is that the number of threads changes the speed of a write, and nothing in the file.

## Options Considered

### Who compresses

* The caller's thread only, as before: rejected as the only way. It is what `compression_threads: 0` does. A write of 28,500 rows of 140 columns took 1.77 seconds at level 6, of which more than 1.3 were spent in zlib.
* One thread for each piece of 1 MiB, with a limit on how many are at work (Selected). The caller's thread makes the XML and hands over each full piece. When as many threads work as the limit allows, it waits for the oldest. Each thread ends with its piece. The write above takes 0.52 seconds with a limit of 3, and 0.43 in place of 0.59 at level 1.
* A fixed number of workers that take pieces from a queue: rejected. It was as fast. But a worker waits for its queue, so somebody has to end it. A write in an Enumerator that its consumer drops halfway never reaches its `ensure`, and would leave the workers waiting for the rest of the process.
* The caller compresses a piece itself when all threads are busy: rejected. It helps with one thread at level 6, and is slower with three, because no XML is made meanwhile and the threads run out of work.
* A pool of threads for the process: rejected. All writes would share it, so it needs a size that suits all of them and a way to set it, does not survive a fork, and cannot be used from several Ractors. Starting a thread costs little compared with the 2 ms or more that a piece takes.
* Ractors or processes: rejected. They could make the XML in parallel too, which is the larger part of the work at level 1. But each row would be copied to them, all rows share the tables of styles and strings, and Ractors are experimental.

### How the caller controls it

* A setting for the process: rejected. A web server and a batch job in one program want different numbers, and a library that changes what other calls do is hard to follow.
* A flag that turns threads on: rejected. The number is what a caller with little memory, or with many writes at once, wants to set.
* A keyword with the number of threads next to the caller's (Selected), named `compression_threads:` like `compression_level:`, which is taken in the same places.

### The default number

The limit does not hold a write back, without being a number that was tuned.

* As many as there are processors that the process may use besides the caller's (Selected). A user can be told this in one sentence. It is a limit and not a count: the XML comes from one thread, and threads are made as its data needs them. On 8 cores, with a limit of 7, 1.8 threads were at work on average at level 1, 4.3 at level 6, and 6.6 at level 9. With one processor there are none, as they would share it with the caller's thread for no speed.
* 0: rejected. Those who do not know of the feature would not use it.
* Always 3, or the processors less one and at most 3: rejected. A user cannot tell what 3 is. It is about what level 6 needs, more than level 1 needs, and too few for level 9, which took 4.06 seconds with 3 and 2.28 with 7.
* The processors less one, and at least 1: rejected. Its reason was that the bytes match, which they do without it now.
* A share of the processors with a cap, such as a quarter and at most 4: rejected. It has two more numbers to explain.

What other products do by default:

| Product | Number of threads | Followed |
|---|---|---|
| pigz | The number of online processors, in blocks of 128 KiB | In taking the processors. Its main thread compresses nothing, while the caller's thread makes the XML here, so one is left to it. |
| xz | Since 5.6, as many threads as processors, under a soft limit on memory. Since 5.4.2 the threaded encoder is used on one core too, so that the output is the same. | In the number, and in the aim that the output is the same, but not in the way: the data is always cut here. There is no limit on memory: a piece is 1 MiB here, and its thread takes little. |
| zstd 1.5.7 (command) | A quarter of the logical cores, at least 1 and at most 4 | No: two more numbers to explain. It is a choice for a command that runs next to other work. |
| pgzip (Go) | `GOMAXPROCS` blocks of 1 MB at a time | In the size of a piece and in taking the processors. |
| Apache Commons Compress, `ParallelScatterZipCreator` | A pool of as many threads as processors | In the number. The pool was rejected above. |
| Python, `ThreadPoolExecutor` | The processors and 4 more, at most 32, so that a machine with many cores does not use very large resources | No: its threads mostly wait for input and output. Here the data bounds the number, except at level 9. |
| Node.js, asynchronous zlib | A pool of 4 threads for the process on every machine | No: the pool is shared with other work, and its size was not chosen for compression. |
| Puma in Rails 7.2 | 3 threads, lowered from 5 because of waiting for the GVL | No: those threads run Ruby code, and these run zlib without the GVL. |

### What counts as a processor

`Etc.nprocessors` leaves out the cores that the process is not bound to, but does not know of a limit on CPU time, which is how most containers are limited. In a container with the time of one processor, on a machine with 8, a default of 7 threads took 3.62 seconds in place of 1.78 without threads at level 6, and 28.6 in place of 11.9 at level 9.

* The smaller one of `Etc.nprocessors` and the limit on the CPU time, rounded down and at least 1, as concurrent-ruby finds it (Selected). On Linux the limit is read from the files of cgroups, in version 2 or version 1. What cannot be read counts as no limit. It is read once, when the library is loaded.
* `Etc.nprocessors` alone, with the advice to pass `compression_threads: 1` in a container: rejected. Users who only upgraded would have writes that take 2.0 times as long at level 6, and 2.4 times at level 9.
* Depend on concurrent-ruby for `Concurrent.available_processor_count`: rejected. It would be a dependency at run time for a few lines.
* Round the limit up: rejected. More threads than the limit pays for is what was measured as slow.

concurrent-ruby came to this in three steps:

* [Pull request 1035](https://github.com/ruby-concurrency/concurrent-ruby/pull/1035) gave the reason. Rails took the number of Puma workers from the number of cores of the machine, which is too many in a container whose CPU time is limited by cgroups.
* [Pull request 1038](https://github.com/ruby-concurrency/concurrent-ruby/pull/1038), released in 1.3.0, replaced it. Its point is that a program has to ask "how many CPU cores are usable, not how many the machine has", and that only the files of cgroups tell, which differ between version 1 and version 2.
* [Pull request 1060](https://github.com/ruby-concurrency/concurrent-ruby/pull/1060), released in 1.3.4, handles the quota of -1, which means no limit. It had given the parallel gem a negative number.

The parallel gem and the parallel tests of Rails round the result down.

[Feature #21797](https://bugs.ruby-lang.org/issues/21797) of Ruby asks for `Etc.nprocessors` to do this itself. It has been open since December 2025. Once all versions of Ruby that xlsxrb supports do so, the reading can be removed.

## Principles and Rules

1. `compression_threads:` is the largest number of threads that a write makes for compression, next to the caller's. 0 makes none. nil, or leaving it out, selects `Xlsxrb::DEFAULT_COMPRESSION_THREADS`: the number of processors that the process may use less one, or 0 where the number is not known. A negative number, or anything else that is not an Integer, raises `ArgumentError`.
2. The threads belong to one write. None is left when it returns or raises, also when it is interrupted.
3. Only the caller's thread calls the block and the target. What is not safe for several threads stays correct.
4. An error that stops the write is the one that the caller sees, of the same class as without threads.
5. The bytes of a file do not depend on the number of threads. They depend on what is written, the level, and the version of zlib. So they are the same on every machine with the same zlib.
6. A part below 1 MiB, and level 0, start no thread.
7. The memory that the threads take has a limit for each of them and does not grow with the file.
8. Where no thread can be made, as in WebAssembly, or no further one, the write does not fail. The caller's thread compresses the piece, as with 0, and the bytes are the same.

## Does Using Every Core Stop Other Work?

No. These are ordinary threads, which the operating system schedules with everything else, so other work of the process or the machine gets slower at most and is not held. Four threads that compute in Ruby next to a write kept 0.98 to 1.00 of their speed. A caller who wants fewer threads passes a number.

Threads exist only while data waits to be compressed, 1.8 on average at level 1 and 4.3 at level 6 with a limit of 7, and they are gone when the write returns. So they last for one write at most. On the machine with 8 cores that the measurements were made on, a write of 57,000 rows of 140 columns took 0.84 seconds at level 1 and 0.96 at level 6, and one of 28,500 rows took 2.3 seconds at level 9. A larger file or a slower machine takes longer in proportion.

This was not measured with several writes at once in one process, each of which makes threads up to the limit, nor on a server whose threads mostly wait for input and output.

## Consequences

* More cores do not make a write faster without end. It levels off where compression keeps up with the one thread that makes the XML: with one or two threads at level 1, and about four at level 6. 57,000 rows of 140 cells took 1.15 seconds without threads at level 1, and 0.84 with one and with a limit of 7. At level 6 it was 3.54, 2.83, and 0.96. Version 0.5.2 took 1.51 and 3.95.
* A write takes more memory than with 0: 10 to 50 MB in the measurements at levels 1 and 6, whatever the limit and the number of rows. Level 9 uses as many threads as it may, at about 6 MB for each: 28,500 rows took 128 MB with 0, 163 with 1, 190 with 7, and 216 with 63 threads, on 8 cores. It can be more on a machine with more cores.
* In a container on a machine with 8 processors, 28,500 rows of 140 columns (14,000 at level 9) took these seconds without threads, and with the default:

  | Limit on CPU time | Default | Level 1 | Level 6 | Level 9 |
  |---|---|---|---|---|
  | 1 processor | 0 | 0.60 | 1.74 | 5.74 |
  | 2 processors | 1 | 0.57, 0.41 | 1.73, 1.40 | 5.69, 5.60 |
  | 4 processors | 3 | 0.58, 0.41 | 1.73, 0.52 | 5.69, 2.00 |
  | none | 7 | 0.58, 0.41 | 1.75, 0.48 | 5.71, 1.20 |

* Some limits are not seen. A Kubernetes request without a limit is none, and shows no quota. A quota on a parent cgroup is not visible in the container. A limit that changes while the process runs is not read again. A caller who knows better passes a number.
* The time of the CPU is spent all the same. A server whose cores are all busy does not write more files in an hour, and each write of it can make threads of its own.
* A write that is interrupted waits for the pieces that are being compressed: about 20 ms at level 6, and 150 ms at level 9.
