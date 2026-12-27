# Hypotheses: why auction totals and the debt statement differ

**Status: FINAL, confirmed by Jing on 2026-12-25 at 20:13 New York time.**
At that time, the November 2016 differences had not been loaded or looked at.
The ideas, tests and pass rules do not change after this point.

## What we saw in the November 2026 statement
- 323 lines compared. 243 match and 80 (25%) break by $1 million or more.
- In 75 of the 80 breaks, the statement is lower than the auction.
- 73 of the 80 breaks are on notes issued since 2023.
- 2-year notes break most often, on 21 of 24 lines.

## Who did what
- Jing found the two patterns (recent years, short notes), chose A, B and D from
  four samples Claude wrote, and restated them.
- Claude proposed the tests and pass rules below.
- The ideas came from the 2026 data, so 2026 cannot prove them. The test is 2016.

## Terms
- **Small-investor amount:** noncompetitive awards inside the auction, minus the
  part for foreign central banks. Raw fields: `subtot_noncomp_inside_awrd` minus
  `fima_noncomp_par_awarded`. This is the closest measure available, and it can
  include bids placed through banks and dealers.
- **Break:** a difference of $1 million or more in either direction.
- **Higher half / lower half:** lines above the middle value (median), and the rest.

## A. Small investors do not pay
**Hypothesis:** Some small investors win notes at the auction but don't pay in the
end, so less gets issued. (Claude's rewording, approved by Jing. Jing first wrote
that it is "likely" they do not pay. In 2026 all the gaps together are only about
1% of what small investors were awarded, so "some" fits better.)

- **Test:** compare the share of breaks in the higher and lower halves by
  small-investor amount.
- **Passes if:** the higher half's share is at least 1.5 times the lower half's.
- **Fails if:** it is less than 1.5 times.
- **Jing expects:** fail. "no reason why they wont pay"

## B. Breaks are recent because more small investors bought after 2022
**Jing's words:** Breaks are recent because far more small investors bought notes
after interest rates rose in 2022.

- **Test:** the share of breaks in November 2016, against 25% in November 2026.
- **Passes if:** the 2016 share is 12.5% or less (half of 2026).
- **Fails if:** the 2016 share is 25% or more.
- **Unclear if:** it is in between.
- **Jing expects:** pass.

## D. Larger auctions have larger corrections
**Jing's words:** Small corrections happen in every auction, and larger auctions
have larger ones.

- **Test:** compare the share of breaks in the larger and smaller halves by
  auction size.
- **Passes if:** the larger half's share is at least 1.5 times the smaller half's.
- **Fails if:** it is less than 1.5 times.
- **Jing expects:** pass.

## If both A and D pass
Larger auctions also tend to have more small investors, so one could be hiding
behind the other. Repeat A inside the larger auctions, and again inside the
smaller ones. A is the better explanation only if it passes in both groups.

## If 2016 has fewer than 20 breaks
That is too few to compare halves. A and D then use the middle (median) size of
the difference in dollars instead, with the same 1.5 times rule.

## Known before the test
- The same rules on 2026: A gives 37% against 13% (2.8 times). D gives 29% against
  20% (1.4 times), so D would narrowly fail.
- The middle small-investor amount per line is about $34 million for the 2016
  lines and $85 million for 2026. This comes from auction results only.
- 10 of the 316 lines from 2016 have no small-investor figure. They are left out
  of A and kept in B and D.

## What this cannot show
- A pass means the pattern fits the idea. It does not prove anyone failed to pay.
- B compares two dates, and other things changed between them.
