# The end of a writer

A model of the writers (TLA+) showed these faults before it ran. `test/writer-lifecycle.test.ts` has a test for each one. `test/writer-order.test.ts` makes calls in random order, with outputs that are slow, blocked, late or gone.

- **A closed writer refuses each call**, also an empty write. The check is one time for each call, in `runGuarded`.
- **An error listener stays on a destroyed stream until `close`.** The stream can send its error after `abort()`. Without a listener, Node.js stops the process. The template writer listens from `createWriter`, not from the first write.
- **`abort()` ends each wait**: for the output (`endWait` in `WritableSink`) and for a picture (`whileActive` in `ImageStore`). The writer does not find a nested `await`, because a call without `await` in `resolveImage` is correct. `whileActive` listens to the promise of the user first, and looks for a stop after that. A callback can call `abort()` and then fail. Without a listener, that error stops the process.
- **An error of the logger after the result is certain changes nothing.** This is the end of a good export and the cleanup. An error of the logger during a write still stops the export.
- **The writer removes the pictures before it replaces the old file.** So an error of `end()` always means that the old file is there.
- **A failed removal does not stop the cleanup.** The output still gets its error, and the error names the folder.
- **A second `abort()` waits for the first one only when the output is a path.** Then the temporary file is gone after each `await abort()`. For a stream it returns at once, because the stream can wait for `abort()` in its own `_destroy`. Only the first call gives an error of the cleanup. So `catch (error) { await writer.abort(error); throw error }` keeps the error of the write.
