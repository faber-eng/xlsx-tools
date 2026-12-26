# The cost guard: small costs must not grow with each release

Date: 2026-12-24. The owner accepts 3% to 4% more processor work one time, but not again in each change.

The guard compares each release with one fixed version, not with the release before it. The base is 0.29.1. Only the owner can move the base.

- **Instructions.** cachegrind counts the instructions of each export, at 2,000 and 100,000 rows. The result is PASS when the full 95% interval is at or below +4%, and FAIL when all of it is above +4%. If not, more rounds run, to a maximum of 16. After that, the result is NOT CLEAR.
- **Peak memory.** The result is FAIL when the median of 5 runs is more than 10% and more than 5 MB above the base.
- **Time in pairs.** Instruction counts do not show a wait for the disk. The two versions run one after the other, 10 times. This test finds only large slowdowns, because the same version differs from itself by up to 19%.
- **A program that never waits between exports** is in the report only. It does not stop a release. The owner made this decision.

What to do with a result:

- FAIL: find the cause before the release. If the cost cannot go away, ask the owner.
- NOT CLEAR: write it in the report. If the same case is NOT CLEAR in the next release, find the cause before that release.

Known limits:

- In the proof, the added cost was in the interval in 39 of 48 cases (81%). This is below the target of 85%. The interval did not include the noise of the reference runs. The plan is one reference run in each round.
- The interval can be wrong by approximately 0.7 points more than it says. The probable cause is that the added work also changes what V8 optimizes. This is not proved.

Results of 0.30.1 against 0.29.1:

- No FAIL in the instructions and in the peak memory.
- `xlsx`, 100,000 rows, after other exports: NOT CLEAR, +2.7% (0.1% to 5.2%). In 6 of 16 runs the value is approximately 10% higher than in the other runs. Cause unknown.
- An export that replaces an old file is slower (up to 47% more processor time and 87% more total time for 2,000 rows). This is the accepted cost of the safe replacement. For newer numbers, see below. See [A failed export keeps the old output file](2026-12-23-keep-output.md).
- A program that never waits: +5.5% and +7.0% at 2,000 rows, +1.9% and +2.7% at 100,000 rows. In 0.30.0, the values at 2,000 rows were +3.2% and +3.3%. Cause unknown.

Small files, 0.31.0 against 0.29.1 (2026-12-25):

- The instruction count does not include the kernel and the helper threads of the garbage collector. It said +2.9% for `csv` with 2,000 rows in 0.31.0. The processor time in 100 pairs was more than 11% higher.
- The cost came with 0.30.0. In the same test, 0.30.2 has +10.4% (+7.8% to +13.2%).
- 0.31.0 fixes one cause: the library threw and caught three errors for each new file. Also, the new code for `.ods` files now loads only at the first `.ods` file, so that other programs do not pay for it.
- After that, `csv` with 2,000 rows had +5.0% (+2.6% to +7.4%) in a first run of 100 rounds. A second run of 100 rounds gave +11.0% (+6.2% to +16.2%). The code was the same. The two runs do not agree, so the higher one is the number: approximately 11%, or 0.3 ms for each file. Both runs together give +7.5% (+5.0% to +10.0%).
- Against 0.30.2, both runs together give -3.6% (-5.8% to -1.4%). The second run alone does not show a difference (-1.9%, -6.2% to +2.3%).
- `xlsx` with 100,000 rows has -1.2% (-4.1% to +1.6%).
- **Accepted exception.** The owner accepted approximately 11% on 2026-12-25, only for small `csv` exports. The base and the limit do not change. A new cost on top of it is not accepted. Later releases report this case against 0.29.1 and against 0.31.0.
- The protection of the old file explains a part of the cost. The cause of the rest is not known. It is on the list of the speed pass.

Small files, 0.32.0 to 0.34.0 (2026-12-26, one run of 99 rounds with all versions):

| Case | Version | Against 0.29.1 | Against 0.31.0 |
|---|---|---|---|
| `csv` | 0.31.0 | +6.6% (+4.3% to +9.0%) | |
| `csv` | 0.32.0 | +5.1% (+3.1% to +7.2%) | -1.3% (-3.2% to +0.7%) |
| `csv` | 0.33.0 | +5.7% (+3.3% to +8.2%) | -0.5% (-2.9% to +1.9%) |
| `csv` | 0.34.0 | +5.6% (+3.1% to +8.3%) | -0.7% (-3.1% to +1.9%) |
| `xlsx` | 0.31.0 | +5.6% (+3.9% to +7.2%) | |
| `xlsx` | 0.32.0 | +5.0% (+3.3% to +6.9%) | -0.8% (-2.2% to +0.7%) |
| `xlsx` | 0.33.0 | +5.7% (+3.8% to +7.5%) | +0.3% (-1.6% to +2.1%) |
| `xlsx` | 0.34.0 | +6.1% (+4.1% to +8.2%) | +0.5% (-1.5% to +2.5%) |

- **Small `xlsx` files have no accepted exception.** Their cost is in the published 0.31.0 and is above the limit. The report of 0.31.0 did not show it, because its 20 rounds could not see a cost of this size. It is on the list of the speed pass.
- The cost probably came with the safe replacement in 0.30.0, as for `csv`: the system time is +37% for `xlsx` and +36% for `csv`. Not measured.
- Compare each later version with 0.31.0 too, not only with the version before it. Small steps must not add up.

Two things that the guard did not show (2026-12-26):

- **The start of a process grows.** The guard subtracts the start (Node.js and the load of the library). Against 0.29.1 it is +2.1% in 0.32.0, +5.6% in 0.33.0 and +6.5% in 0.34.0. Each report now has this number. The start value of `xlsx` with 100,000 rows also has two groups. So each report has a second calculation with one start value for all versions.
- **`.xls` to `.xlsx` with 60,000 rows lost a gain.** 0.31.0 was 4.1% below 0.29.1. 0.34.0 is +7.2% (+4.0% to +10.5%) against 0.31.0 and +2.9% (-0.1% to +5.9%) against 0.29.1. Cause not found.

Both are on the list of the speed pass. The code that writes files with a password must load only at the first password, before 1.0.0.

The shorter rule (2026-12-26): one measurement for each release, and no second run to find a cause. A published cost that does not grow does not hold a release. The rule is in `AGENTS.md`.

An export that replaces an old file, 2,000 rows, 0.31.0 against 0.29.1 (2026-12-25):

- This cost is accepted since 0.30.0. It comes from the safe replacement: for each file 1 fsync, 1 rename, 1 fchmod, 3 opens, 3 closes and 6 statx calls more. 0.30.2 and 0.31.0 make the same calls.
- The guard run gave up to +76% processor time and +118% total time. The second run gave these values. Later releases are compared with the second run.

| Export | Processor time | Total time |
|---|---|---|
| template | +27% (+7% to +49%) | +50% (+26% to +78%) |
| `.xlsx` to CSV | +36% (+22% to +52%) | +60% (+45% to +83%) |
| CSV to `.xlsx` | +33% (+23% to +45%) | +68% (+53% to +85%) |
| `csv` | +15% (-6% to +36%), not clear | +67% (+29% to +115%) |

- For `.xlsx` to CSV, the second measurement of 0.29.1 was 9% below the first one. So the time of this case gives no safe answer. The count of file calls and the instruction count gave the answer.
- The same code of 0.30.2 costs more in these runs than in its own report. The cause is not known.

The guard after 0.31.0 (agreed with the reviewer). The base, the limit and the rule for a FAIL stay.

1. The guard starts when the reviewer passes the code. The report is valid for the measured code. A change of documents or tests needs no new run.
2. The release before is always one of the measured versions.
3. `csv` and `xlsx` with 2,000 rows get one run with 100 rounds, with user time and system time apart. The rules for each answer are written before the start. The other exports have the instruction count and the count of file calls.
4. For an export that replaces an old file, PASS or FAIL is against the release before. A result above the upper end of the processor time in the table is also a FAIL.
5. Large files have the instruction count and the peak memory, and no time in pairs. The report also has the file calls of each export (`strace -c -f`) and the number of big collections (`--trace-gc`) for `xlsx` with 100,000 rows. A changed count must have a cause in the diff. `xlsx` with 100,000 rows after other exports has no instruction count any more. It was NOT CLEAR in three releases, and the cause is not known. The number of big collections replaces it.
6. The full list of release conditions is agreed when the reviewer passes the code. After that, a new condition comes only from a new FAIL, a fault in the code or a security risk.

The programs and the reports are in `xlsx-tools-infra/bench/cost-guard`.
