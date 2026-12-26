# Files with a password

Date: 2026-12-25. The option `password` opens an encrypted file, and it makes one.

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

## `.xls` files (unit 3)

- A `FILEPASS` record stops the first pass over the globals. The reader checks the password and then reads the rest with a second pass through `XlsDecryptor`. A file without a password has one check at the open, and its blocks come from the same function as before.
- The decryptor follows the record headers and the position in the stream. It does not count records. Records before the end of `FILEPASS` stay plain, so a hostile order of records cannot make it decrypt plain bytes.
- The decryptor copies each piece, because a piece of a `Buffer` source is memory of the caller.
- After `close()`, `XlsKeys` throws `CLOSED` and gives no key. Without this, a loop that is still open would decrypt with a key of zeros and give wrong rows. A test with each microtask turn found this.
- RC4 is our own code, because OpenSSL 3 refuses `rc4`. The test builder has a second implementation.
- The password of an RC4 file has no key rounds, so the fixed password of Excel costs nothing.
- XOR obfuscation is `UNSUPPORTED`, not `ENCRYPTED`, because `ENCRYPTED` asks for a password.
- The command line has no `--password` option, because other users can read the arguments of a process. It reads the password before it opens the source. Its messages do not name the password file, because a user can give the password in place of the path.
- A conversion from CSV or JSON refuses `--password-file`. The user could think that the output gets a password.
- `xlsToXlsx` takes `sourcePassword`, and `password` is a `TypeError`. In a function that writes a workbook, `password` is the password of the output. A person could think that the new file has a password, and send it.

## The writer (unit 4)

- The writer has a sink in front of the output, so the zip writer does not change. Without a password, one check at the open is the only cost.
- The package goes to a temporary file encrypted, and the close reads it one time for the HMAC and the output. So the output needs no seek, and it gets its first byte only at the end.
- The writer refuses `VelvetSweatshop`, `null` and `''`. `undefined` means no password.
- The writer drops the password after the start of the key derivation. It also removes it from the options that it keeps, so a log of a writer object does not show it.
- The temporary picture and drawing files use AES-256-CTR with one key for each writer. Each picture has its own start value, because a refused or duplicate picture leaves a place that the next picture uses again.
- On the command line, an empty `XLSX_TOOLS_OUTPUT_PASSWORD` is an error. With the variable set, a CSV or JSON output is also an error. A user must never believe that a plain output has a password.
- `csvToXlsx`, `jsonToXlsx` and `xlsToXlsx` use `tempDir`. The `convert` functions and the templates have no such option, so their temporary package goes to the temporary folder of the system.
