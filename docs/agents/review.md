# Before review

What to look for in your own change before anyone reviews it. Each entry is a kind of defect that reached review here in a pull request whose checks were green and whose acceptance criteria were met. The first four concern the read side, which reads files from strangers. The rest hold for any change.

## The read side

- **A reading no other tool gives.** The package reader once gave content from a second gzip member, which Python's `zipfile` and `unzip` do not read. The measure of a right answer is an independent reader of the same file: the application that wrote it (the corpus), LibreOffice headless, Python's `zipfile` with a namespace-aware XML parser, `openpyxl`. Run every file you have through the read side and through one of them. The same answer, or a refusal with a code.
- **A shorter answer.** The workbook reader once passed over anything in the sheet list that was not a sheet, and listed one sheet fewer than LibreOffice shows. Wherever the read side passes over an element on the path that decides the answer, something can hide. Each such place is refused or provably holds no part of the answer, and a test says which.
- **A small file that costs much.** Twice a package of a few kilobytes left the process holding more than a hundred mebibytes: a string built once per item from something the file states once. For every allocation and every loop, name what bounds it: the file's own size, a meter charged before the work, or nothing. Nothing is a defect. A product of two things the file controls is the usual shape.
- **Text built one piece at a time.** A string that grows by one piece per item of the file is a chain the engine flattens late. Join in batches as `decodeEscapes` in `src/shared-strings/read.ts` does, or say what bounds the pieces.

## Any change

- **A check no test holds.** Remove or weaken each refusal and each comparison you wrote. A test fails without it, or the check is not held.
- **A sentence that says more than the code.** In the README, an ADR, a TSDoc comment or the pull request. Claim what you measured, with the number and how it was measured.
- **A loss of speed called noise.** A lookup per cell once cost 4.5 % and was reported as noise. The five percent of the benchmark comment is what a shared runner can tell apart, not an allowance. Where a change adds work per row or per cell, measure it against `main` on one machine: alternating processes, ten rounds, the minimum of each.
- **A fix that goes too far.** A second round once corrected two format codes and broke two others. After a fix, rerun every stored case and every row of the tables, not only the ones the finding names.
- **A time bound that fails on a shared runner.** No absolute bound in a test tighter than about ten times what the test takes locally, and the defect it guards still fails it.
