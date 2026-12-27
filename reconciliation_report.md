# Reconciliation: Treasury auctions against the debt statement

**Draft by Claude, 2026-12-25. Jing has not reviewed it yet.**

## In short
I reconciled 837 Treasury note auctions to the debt statement, and 686 agreed within
$1 million. For the other 151, I ruled out the main bookkeeping causes and found that
the gaps follow the small-investor part of the auction more closely than any other
part. Unpaid awards are a possible reason, and Treasury reported a case in 2002, but I
haven't confirmed that. Next, I'd use better data: Treasury's file now has a separate
retail figure for its newest auctions, so with more months I could test real retail
purchases instead of an estimate.

## Question
Treasury publishes the amount of each note it sells at auction, and later lists the
amount issued on its Monthly Statement of the Public Debt. Do the two agree?

## Answer
Almost. Across four statements (November 2014, 2016, 2018 and 2026), every note line
was found in both sources. Of 837 different auctions, 686 agree within $1 million and
151 (18%) do not. The gaps are small: no line in the 2026 statement differs by more
than 0.1% of the auction.

The size of the gap follows the amount awarded to small investors more closely than
any other part of the auction. Why it does is not established.

## Data
| Source | Used for |
|---|---|
| Fiscal Data, Treasury Securities Auctions | Amount awarded, and its split by type of buyer |
| Fiscal Data, debt statement (MSPD) Table III | Amount issued, per note and issue date |

Nominal Treasury notes only. Each statement's lines add up to Treasury's printed total
for unmatured notes (within one cent for 2016).

## Method
- Lines are matched on CUSIP (the note's ID) and issue date, so each reopening is
  compared with its own auction.
- The gap is the statement amount minus the auction total, including awards to the
  Federal Reserve.
- A gap of $1 million or more is a **break**.

## Results by statement
| Statement | Lines | Breaks | Share | Statement lower |
|---|---|---|---|---|
| November 2014 | 294 | 38 | 12.9% | 27 |
| November 2016 | 316 | 37 | 11.7% | 27 |
| November 2018 | 322 | 42 | 13.0% | 34 |
| November 2026 | 323 | 80 | 24.8% | 75 |

Some notes appear in more than one of the older statements, so these rows add up to
more than 151 breaks. The largest gap is $40,365,800, on CUSIP 91282CHT1.

Treasury also changed the issued amount slightly between statements for 4 auctions. In
three it moved by $100, and in one (912828U65) by $40,000.

## Causes ruled out
Units, reopenings, Federal Reserve awards, buybacks, timing, and one whole part of the
auction being missing. The reasons are in `hypotheses.md`.

## Hypothesis tests
The hypotheses and pass rules were fixed on December 25, 2026 at 21:29 New York time,
before anyone ran these tests on the older data. The ideas came from the 2026
statement. The tests used 514 older lines that are not in it.

| | Hypothesis | Rule | Result | Jing expected |
|---|---|---|---|---|
| H1 | The gap follows the small-investor part most closely | Highest score, by 0.10 | **Pass:** 0.52, next 0.21 | Pass |
| H2 | 2-year notes break more than other notes of the same period | At least 1.5 times | **Pass:** 42.3% against 6.4%, 6.6 times | Fail |
| H3 | Small-investor buying explains H2 | Under 1.5 times | **Fail:** 42.3% against 25.5%, 1.66 times | Pass |

The score is a Spearman rank correlation, controlling for auction size. H1 and H3 leave
out 26 lines from the 2014 statement, because Treasury's data has no split by type of
buyer for them.

## Status of the breaks
All 151 auctions are in the exceptions log as 152 entries, because one amount changed
between statements. Jing's decision: they stay **under investigation**, with
small-investor awards as a likely lead and not a confirmed cause.

## A precedent for unpaid awards
Found by Jing after the tests. In February 2002, Treasury said that one bidder had won
$905 million in four auctions through noncompetitive TreasuryDirect bids and never
paid. Treasury estimated how the results would have changed without those bids, and
closed the gap in its controls that had allowed them.
(Source: https://home.treasury.gov/news/press-releases/po1031)

This shows that an award can go unpaid. It was one account and a large, unusual case,
so it does not show that ordinary small gaps have the same cause.

## Limits
- H1 shows which part of the auction the gap follows. It does not show that anyone
  failed to pay.
- "Small investors" means noncompetitive awards other than those to foreign central
  banks. It can include bids placed through banks and dealers.
- **H3 is weak evidence.** Its comparison mixes years, which we noticed only after the
  test. For notes issued through 2014, 2-year notes broke on 7 of 24 lines and other
  notes on 12 of 33. For 2015 to 2018, it was 23 of 47 against 1 of 18. The verdict was
  not changed.
- An earlier version of the hypotheses was replaced before Jing saw any result. Claude
  had seen the results of that version's tests for November 2016. The history is in
  `hypotheses.md`.

## Open questions
- What happens between the auction and the issue date that changes the amount?
- Why do 2-year notes issued since 2015 break more than other notes with similar
  small-investor buying?
- Why did the share of breaks double between 2018 and 2026?
