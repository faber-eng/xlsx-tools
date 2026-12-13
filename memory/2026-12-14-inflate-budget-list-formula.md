# One inflate limit for all zip entries, and dropdown lists from a formula

**Context:** An app that reads files from users needs a guard against zip bombs. The reader stopped only an entry that inflates past its own header size, and the sender of a file controls that size. An import template also needs dropdown lists that point to a reference sheet.

**Decision:** The option `maxUncompressedBytes` is one budget for all entries of one open workbook. It counts the real inflated bytes. An entry with a header size above the remaining budget fails at once. The default is no limit, so files from a trusted source read as before. `listFormula` writes a dropdown list from a formula as it is. It has the formula limit of 8,192 characters, not the 255-character limit of `list`.
