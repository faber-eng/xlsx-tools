# Property tests

`test/properties-*.test.ts` make random inputs with fast-check and check a rule for each one. fast-check is a dev dependency with the exact version 4.11.1, because 5.0.1 does not compile with ts-node.

- The seed is fixed (20261228), so CI gives the same result each time. `PROPERTY_SEED` sets another seed. `PROPERTY_FACTOR=10` makes 10 times more runs.
- A property is only useful when a fault in the code makes it fail. Before you add one, put a fault in the code and run it. The first version of three properties passed with the fault.
- The text readers keep a stream in a file and read that file in blocks of 65,536 bytes. Small blocks of the input stream do not cut a tag in the parser. A filler in the table moves the end of a read block into the rows.
- `fc.double({ min: 0, max: 1 })` gives mostly numbers near 0. Use an integer and divide it, to spread a position over a text.

**What a block can change:** the rows of a block come out together. When a block has an error, none of its rows comes out. So the number of rows before an error depends on the place of the error in the file. For a file that ends too early, the message of `BAD_XML` can also have other words. The code of the error is always the same.

**These tests found three faults (2026-12-28):**

- The last 8 ms of 9999 were not a date.
- The 1904 date system gave dates after 9999.
- After a limit error, the reader read the rest of the entry.
