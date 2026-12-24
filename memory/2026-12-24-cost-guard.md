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

The programs and the reports are in `xlsx-tools-infra/bench/cost-guard`.
