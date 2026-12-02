# AI Usage

AI assistance was used to interpret the assignment, plan the Python modules and review edge cases in CSV/Excel parsing, timezone conversion, deduplication, performance aggregation and rule checks. The implementation was tested against the supplied sample data and includes automated tests.

A point to verify during review: AI-generated first drafts can make incorrect assumptions about timestamp timezones or count a trade after a loss streak incorrectly. This implementation explicitly converts MT5 UTC close times to IST and checks the consecutive-loss rule before processing the next MT5 trade.
