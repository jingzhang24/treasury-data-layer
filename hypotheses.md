# Hypotheses: why auction totals and the debt statement differ

**Status: FINAL, confirmed by Jing on 2026-12-25 at 21:29 New York time.**
The hypotheses, tests, pass rules and guesses do not change after this point.

## History
- 20:13: Jing confirmed a first version (ideas A, B and D). It is kept in
  `hypotheses_first_version.md`.
- After 20:13: Claude ran that version's tests on November 2016 in a test copy, so
  Claude has seen those results. They overlap with H1 and B below.
- 20:40: Jing reopened it. At 20:41 Jing confirmed they had not seen any 2016 result.
- 21:10: Jing replaced A and D with H1 to H3, and kept B. Claude has not looked at
  H2, H3 or the comparison of auction parts in 2016.
- 21:13: Jing asked for a size control in H1, a fixed matching rule in H3, fallbacks
  for few breaks and more months, and made B a description only.
- 21:29: Jing confirmed this version. The 2014, 2016 and 2018 statements were loaded,
  but nobody had run the tests for H1 to H3 on them.

## Who did what
- Jing found the two patterns (recent years, short notes). Jing brought the ideas of
  starting from base rates, comparing the gap with each part of the auction, and
  asking what is different about 2-year notes.
- B began as one of four samples Claude wrote. Jing chose it.
- Claude turned the ideas into H1 to H3 and wrote the tests and pass rules.
- Jing approves the rules and gives the expected results.

## What we saw in November 2026
- 323 lines compared. 243 match and 80 (25%) break by $1 million or more.
- In 75 of the 80 breaks, the statement is lower than the auction.
- Notes issued since 2023 break on 73 of 203 lines (36%), older ones on 7 of 120 (6%).
- 2-year notes break on 21 of 24 lines (88%). Other notes issued since 2023 break on
  52 of 179 (29%).

## Causes already ruled out (checked on 2026)
| Cause | Why it explains none of the 80 breaks |
|---|---|
| Units | Every line agrees within 0.1% |
| Reopenings | The statement lists each one separately, and each is matched |
| Federal Reserve | Its awards are already in the auction total |
| Buybacks | They reduce the amount outstanding, not the amount issued |
| Timing | Lines are matched on issue date |
| One whole part missing | No gap equals any part of the auction (0 of 80) |

## Terms
- **Gap:** the size of the difference in dollars, ignoring its direction.
- **Break:** a gap of $1 million or more.
- **Small-investor amount:** noncompetitive awards inside the auction, minus the part
  for foreign central banks (`subtot_noncomp_inside_awrd` minus
  `fima_noncomp_par_awarded`). It can include bids placed through banks and dealers.
- **Share:** the small-investor amount divided by the size of the auction.
- **Score:** Spearman rank correlation in dollars, controlling for auction size
  (a partial correlation). 0 means the gap does not follow the part at all once size
  is held equal, and 1 means it follows it perfectly.

## Data for the test
- Three debt statements: November 2014, 2016 and 2018. They are two years apart, so
  each one brings a new set of 2-year notes.
- A note appears in many statements. Each auction is counted once, in the first of
  the three statements that lists it. Lines also in the November 2026 statement are
  left out, because the ideas came from them.
- That gives 514 different lines, 71 of them 2-year notes.
- 26 lines have no split into parts. They are left out of H1 and H3.
- Claude has seen overall 2016 results, but no gaps from 2014 or 2018. Results are
  also shown for each statement separately, without a pass or fail.

## H1. The gap follows the small-investor part
**Idea:** The gap follows the small-investor part of the auction more closely than
any other part.
- **Test:** score the gap against small investors, foreign central banks, the Federal
  Reserve, dealers, direct bidders and indirect bidders.
- **Passes if:** small investors score highest, by at least 0.10.
- **Fails if:** another part scores highest.
- **Unclear if:** small investors score highest by less than 0.10.
- **In 2026:** 0.61, against 0.21 for the next part. Measured as shares of the auction
  instead, it is 0.61 against 0.27.
- **Jing expects:** pass. "small scale investor tend to be more risky and volital."

## H2. 2-year notes break more often
**Idea:** 2-year notes break more often than other notes of the same age.
- **Test:** compare 2-year notes with other notes issued in the same period, from the
  first 2-year note (December 31, 2012) to November 2018. That is 71 against 264 lines.
- **Passes if:** the 2-year break rate is at least 1.5 times the other rate.
- **Fails if:** it is less than 1.5 times.
- **In 2026:** 21 of 24 (88%) against 18 of 94 (19%).
- **Jing expects:** fail. "i think other notes break at similar frequency"

## H3. Small investors explain the 2-year pattern
**Idea:** 2-year notes break more often because small investors buy more of them.
- **Test, only if H2 passes:** sort all lines by share, split them into four equal
  groups, and compare 2-year notes with other notes inside the highest group.
- **Passes if:** the 2-year break rate there is less than 1.5 times the other rate.
- **Fails if:** it is at least 1.5 times.
- **Unclear if:** either side has fewer than 20 lines. (Now 71 and 51.)
- **In 2026:** 21 of 24 (88%) against 25 of 56 (45%), or 2.0 times, so it would fail.
- **Jing expects:** pass, if H2 passes and H3 is tested at all. "same as H1"

## Description only: is the 2016 break rate lower?
The share of breaks in November 2016 is reported beside the 25% in November 2026.
There is no pass or fail. It compares two single months, and many other things
changed between them.

## If there are few breaks in H2 or H3
Count the breaks in both groups together.
- **10 to 19:** compare the middle (median) gap in dollars instead, with the same
  1.5 times rule.
- **Fewer than 10:** list them one by one, with no pass or fail.
H1 uses the size of every gap, so it does not need this.

## Known before the test, from auction results only
- The middle small-investor amount per line is about $34 million for the 2016 lines
  and $85 million for 2026.

## What this cannot show
- A pass means the pattern fits the idea. It does not prove anyone failed to pay.
- In H3, 2-year notes still have a higher share than the other notes inside the
  highest group (middle values 0.55% and 0.30%). So a fail could partly come from
  that difference. Smaller groups would leave too few other notes to compare.
- Breaks that no test explains are reported as unexplained.
