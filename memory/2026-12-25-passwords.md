# The reader decrypts at each read

Date: 2026-12-25. The reader opens an encrypted `.xlsx` file with the option `password`.

## Decisions

- **D1. The reader writes no decrypted file.** It can decrypt each segment of 4,096 bytes alone, so `EncryptedSource` decrypts at each read. A process that stops suddenly leaves no plain text, and the disk needs no second copy.
- **D4. Without a password, the reader tries the fixed password of Excel, `VelvetSweatshop`.** Excel encrypts an `.xls` workbook that has a protected structure with it, and also the `.xlsx` that a person saves from it. A new `.xlsx` with a protected structure is not encrypted. The person never set a password to open the file. The reader also tries it after a wrong password, and only when the file asks for 100,000 key rounds or less.
- **D5. The reader refuses an agile file without `dataIntegrity`.** If not, an attacker removes the element and the HMAC check does not run. All agile files of Office have it.
- **D15. There is one new error code only, `WRONG_PASSWORD`.** A damaged encrypted file gives `BAD_ZIP`, so a `switch` over the codes needs one new case.

## The table of hashes

The HMAC check reads the full package before the first row. After that, another program can change the file, and the caller can change the `Buffer`. So the check pass also keeps 16 bytes of the SHA-256 of each block of 64 KiB. Each later read checks the full block before it decrypts. Thus no row comes from bytes that the HMAC did not cover.

The table has 256 bytes for each MiB. Block 0 starts at byte 8 of the stream, after the plain size, so each block has exactly 16 segments. Standard encryption has no HMAC, so it has no table.

## What the password does not do

The password does not prove who made the file. A file without encryption opens too, and a file with the fixed password opens too.
