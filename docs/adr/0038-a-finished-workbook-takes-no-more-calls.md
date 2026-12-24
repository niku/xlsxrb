# ADR 0038: A Finished Workbook Takes No More Calls

* Status: Accepted
* Date: 2026-12-25
* Deciders: xlsxrb maintainers
* Relevant Components: [`Xlsxrb::WorkbookBuilder`](../../lib/xlsxrb/workbook_builder.rb), [`Xlsxrb::WorksheetBuilder`](../../lib/xlsxrb/worksheet_builder.rb), [`Xlsxrb::StreamWriter`](../../lib/xlsxrb/stream_writer.rb)

---

## Context

`Xlsxrb.build` and `Xlsxrb.write` give their block a writer for the workbook, and the writer gives out writers for sheets ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)). A caller can keep any of these objects and call them after the block has ended: the workbook that `Xlsxrb.build` returns is already made by then, and the file that `Xlsxrb.write` writes is already closed.

Such a late call was accepted:

* Setting document properties, a custom property, a defined name, or a style, and creating a sheet, returned as it does inside the block, on the builder and on the streaming writer alike. Nothing of it reached the workbook that had been returned or the file that had been written.
* Closing a streaming writer a second time was the exception: it raised `RuntimeError` from the layer that writes the archive.

A call that is accepted and has no effect is costly. The program runs, the file is written, and the property, the name, or the sheet is missing from it.

ADR 0010 says until when a sheet can be written. It does not say what happens to a call that comes after the workbook is finished.

## Options Considered

### Option A: Keep the behavior of each method

Rejected. Nothing tells the caller that a late call was dropped. It is found only by opening the file.

### Option B: Warn about a late call and ignore it

Rejected. The workbook is still missing what the call asked for. A warning is the right tool for behavior that is going to change, not for a call that can never take effect.

### Option C: Freeze the writers when the workbook is finished

Rejected. A late call would raise `FrozenError` from inside the library, naming an instance variable instead of the mistake, and only for the methods that happen to assign something. The writers also keep state that reading methods fill in on demand, which a frozen object could not do.

### Option D: Make a finished writer reject every call, including the ones that read

Rejected. Reading the sheet names or the styles of a finished builder does no harm and is useful in tests and in code that reports what was built. Rejecting it would break callers for no gain in safety.

### Option E: Every call that configures or writes raises once the workbook is finished (Chosen)

The calls that could change the workbook raise the library's own error and say where the call belongs. The calls that only report state keep working.

## Principles and Rules

1. A workbook is finished at one point:
   A built workbook is finished when the block given to `Xlsxrb.build` ends. A streamed workbook is finished when its writer is closed, which the end of the block given to `Xlsxrb.write` does.
2. After that point, a call that configures or writes raises `Xlsxrb::Error`:
   This holds for the writer of the workbook and for the writers of its sheets, in both modes, and for every method that would set a property, define a style or a name, create a sheet, or add content. The message says that the workbook is built or closed and that the call belongs inside the block.
3. A rejected call changes nothing:
   The check comes before any part of the call is applied.
4. A call that only reports state still answers:
   A finished builder and a closed stream writer answer for what they hold. A sheet writer of the streaming mode answers as it does for any sheet that is no longer the one being written ([ADR 0010](0010-one-dsl-for-built-and-streamed-workbooks.md)).
5. Closing a closed stream writer does nothing:
   Code that closes a writer in an `ensure` clause does not have to know whether it was closed already.

## Consequences

* A late call that was dropped in silence stops the program at the call, with a message that names the fix.
* Code that kept a builder or a writer and configured it after the block has to move those calls into the block. The upgrade guide lists this change.
* The rule adds a check to every configuring method, and a new method of the writers needs the same check. A contract test lists the methods of each writer and fails for one that neither raises on a finished workbook nor is listed as a reader.
* The methods the rule covers and the exact messages are kept in the contract tests and in YARD, not in this ADR.
