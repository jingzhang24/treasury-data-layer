# Data dictionary

`*` marks the primary key. A view is a saved query and stores no data.

## raw: exactly as received

**raw.rate**, one row per cell of a Treasury yield file
| Column | Meaning |
|---|---|
| load_id* | The load that brought it in |
| file_row* | Row number in the file |
| column_name* | Column heading, such as `10 Yr` |
| date_text, value_text | The date and value as text, unchanged |

**raw.record**, one row per record from Fiscal Data
| Column | Meaning |
|---|---|
| load_id*, file_row* | The load, and the record's position in it |
| record | The whole record, as JSON |

## clean: ready for analysis

**clean.series**, one row per yield series
| Column | Meaning |
|---|---|
| series_id* | Short name, such as `UST_10Y` |
| source, column_name | Where it comes from, and its column heading there |
| maturity_months | 24, 36, 60, 84 or 120 |
| unit | `percent` |
| description | Plain description |

**clean.rate_version**, every version of every yield
| Column | Meaning |
|---|---|
| series_id*, obs_date*, load_id* | The series, the day, and the load that first saw this value |
| value | Yield in percent |

**clean.security**, one row per note
| Column | Meaning |
|---|---|
| cusip* | The note's 9-character ID |
| security_type | `Note` |
| original_term_months | Term when first issued |
| coupon_pct | Yearly interest, in percent |
| maturity_date | When it is repaid |

**clean.auction_version**, every version of every auction result
| Column | Meaning |
|---|---|
| cusip*, issue_date*, load_id* | The note, the day it was issued, and the load |
| auction_date | Day of the auction |
| term_months | Time to maturity when auctioned. Shorter than the original term for a reopening |
| is_reopening | True if it sold more of an existing note |
| high_yield_pct | Yield set by the auction, in percent |
| bid_to_cover | Bids received divided by amount sold |
| total_awarded_usd | Total awarded in dollars, including the Federal Reserve |

**clean.mspd_position**, one row per note line on a debt statement
| Column | Meaning |
|---|---|
| statement_date*, cusip*, issue_date* | The month-end, the note, and the issue |
| load_id | The load that brought it in |
| maturity_date | When it is repaid |
| issued_usd | Amount issued, in dollars |
| redeemed_usd | Amount redeemed or bought back. Negative |
| outstanding_usd | Still owed. Shown only on the first line of each note |

**clean.market_calendar**, one row per weekday, 2010 to 2026
| Column | Meaning |
|---|---|
| calendar_date* | The day |
| is_open | False if the bond market was closed |
| holiday_name, source_url | The reason, and where it was published |

**Views**
| View | Shows |
|---|---|
| clean.rate_latest | The newest version of each yield |
| clean.auction | The newest version of each auction |
| clean.auction_price | The price Treasury published for each auction, per $100 |
| clean.auction_yield | Each auction since 2010 beside the par yield for the same day and term |
| clean.slope_2s10s | 10-year minus 2-year yield, in basis points |
| clean.auction_window | Yield change in the 5 trading days before and after each auction |
| clean.auction_window_summary | The averages by maturity, beside the usual 5-day change |

## audit: can the data be trusted?

**audit.load_log**, one row per download
| Column | Meaning |
|---|---|
| load_id* | Number of the load |
| source, source_url | Publisher and address |
| started_at | When it started |
| status, note | `ok` or `failed`, and why |
| file_name, file_sha256 | The saved file and its fingerprint |
| rows_received, rows_loaded | Rows in the file, and new rows added to clean |

**audit.check_run**, one row per check per run
| Column | Meaning |
|---|---|
| check_run_id*, check_name, ran_at | Which check, and when |
| rows_checked, problems_found | How much it looked at, and what it found |

**audit.data_exception**, one row per problem
| Column | Meaning |
|---|---|
| exception_id* | Number of the problem |
| check_run_id, check_name | The run that first found it |
| record_key | What it is about |
| observed_value, expected_value | What was found, and what should have been |
| severity | `high`, `medium` or `low` |

**audit.exception_event**, one row per change of status
| Column | Meaning |
|---|---|
| exception_id*, event_no* | The problem, and the step in its history |
| event_at | When it changed |
| status | `open`, `investigating` or `closed` |
| cause, explanation, evidence | Required before closing |
| treatment | `use`, `flag` or `exclude`. Also required before closing |

**Views**
| View | Shows |
|---|---|
| audit.exception_status | The current status of each problem |
| audit.check_row_counts, check_duplicates, check_missing_days, check_units, check_reconciliation | The problems each check finds now |
| audit.auction_reconciliation | Each auction beside its debt statement line, with the difference |
| audit.hypothesis_line | The lines and buyer amounts used in the hypothesis tests |
| audit.h1_scores, h2_two_year, h3_similar_buyers | The three test results |
