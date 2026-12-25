# A failed export keeps the old output file

Date: 2026-12-23. The owner approved it for all writers.

`src/file-output.ts` writes to a temporary file in the folder of the output and renames it at the end.

- **Rename, not copy.** A copy at the end keeps access lists, but a full disk or a kill during the copy destroys the old file.
- **Privacy.** The new file does not keep access lists. The owner accepted this with a clear warning in the README. Node.js has no call for access lists. The way out is a stream.
- **The mode never grows.** When the group or the owner cannot stay, a class of users can move to another class, so the bits get smaller. The code reads the result from the open file. It does not use the error codes, because some mounts refuse the calls with different codes.
- **One mounted file.** The rename gives `EBUSY`, and the device number does not always show the mount. The code compares `mnt_id` in `/proc/self/fdinfo` for the old and the temporary file (measured on Linux).
- **One commit point.** The state changes directly before the rename. An abort before it wins. An abort after it waits and changes nothing.
- **`createStreamProcessor`** writes with sync calls, and an error removes the temporary file before the call returns. `finalize` is async, so the rename has the same retries as in the other writers.
- **Old temporary files stay.** The library cannot know if another process uses them.
- **Folders.** `path.join` removes `..` from the text, but the system follows a folder link first. The code puts the name behind the folder without a change.
- **Links in `/tmp`.** The code walks links by itself, so it needs the rule of `fs.protected_symlinks`. It does not follow a link of a different user in a sticky folder.
- `/proc/<pid>/fd/<n>`, `/dev/fd/<n>` and `/dev/stdout` name a file that is open already. A rename would put the new file beside the open one, so these paths get the bytes directly.
- Bun does not let a test replace a function of `fs`. Those tests run on Node.js only.
- **The check of the path, 2026-12-25.** `statIfPresent` calls `lstatSync` with `throwIfNoEntry: false` first, and `statSync` only for a link. On Linux, `statSync` with this option also hides `ENOTDIR`. The rename of a new file stays on a thread: a direct call gave no gain in a short test.
- **The disk wait (fsync), 2026-12-24.** `src/file-output.ts` waits only when an old file exists directly before the rename. The wait on each file made an export of many small files 2 to 5 times slower in 0.30.0. Instruction counts do not show this cost: measure the time and the processor time in pairs. Do not remove the wait for an old file: a power failure after the rename can leave an empty file.
