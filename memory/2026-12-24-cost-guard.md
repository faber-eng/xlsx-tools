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
- An export that replaces an old file is slower (up to 47% more processor time and 87% more total time for 2,000 rows). This is the accepted cost of the disk wait. See [A failed export keeps the old output file](2026-12-23-keep-output.md).
- A program that never waits: +5.5% and +7.0% at 2,000 rows, +1.9% and +2.7% at 100,000 rows. In 0.30.0, the values at 2,000 rows were +3.2% and +3.3%. Cause unknown.

Small files, 0.31.0 against 0.29.1 (2026-12-25):

- The instruction count does not include the kernel and the helper threads of the garbage collector. It said +2.9% for `csv` with 2,000 rows in 0.31.0. The processor time in 100 pairs was more than 11% higher.
- The cost came with 0.30.0. In the same test, 0.30.2 has +10.4% (+7.8% to +13.2%).
- 0.31.0 fixes one cause: the library threw and caught three errors for each new file. Also, the new code for `.ods` files now loads only at the first `.ods` file, so that other programs do not pay for it.
- After that, `csv` with 2,000 rows has +5.0% (+2.6% to +7.4%), approximately 0.15 ms for each file. `xlsx` with 100,000 rows has -1.2% (-4.1% to +1.6%).
- **Accepted exception.** The owner accepted this cost on 2026-12-25, only for small `csv` exports. The base and the limit do not change. A new cost on top of it is not accepted. Later releases report this case against 0.29.1 and against 0.31.0.
- The protection of the old file explains a part of the cost. The cause of the rest is not known. It is on the list of the speed pass.
- From now on, each release also gets processor time in pairs for `csv` and `xlsx` with 2,000 rows. The user time and the system time are apart. The cost of one new file is in the report too.

The programs and the reports are in `xlsx-tools-infra/bench/cost-guard`.
