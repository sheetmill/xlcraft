# Security policy

xlcraft edits xlsx files, including files from people the caller does not trust (with
`limits=xlrecalc.ReadLimits.UNTRUSTED`), and writes the result by copying every part an edit does
not concern as it is. A security problem here is a file that crashes an edit, hangs it, makes it
take time or memory beyond what its limits allow, or makes it read a part it should refuse; or an
edit that damages the rest of the file.

## Reporting a vulnerability

Please report security problems privately, through GitHub's private vulnerability reporting:
open the repository's **Security** tab and choose **Report a vulnerability**
(https://github.com/sheetmill/xlcraft/security/advisories/new). Do not open a public issue.

Useful in a report: the version, a file or steps that reproduce the problem (a crafted workbook is
fine), the limits used, and what happens (a crash, a hang, memory use, a limit that does not hold,
a damaged file).

A problem in one of the other sheetmill packages belongs in that package's repository, reported
the same way: xlio, which reads and writes the file's parts
(https://github.com/sheetmill/xlio/security/advisories/new); xlrecalc, which evaluates formulas
(https://github.com/sheetmill/xlrecalc/security/advisories/new); sheetmosaic, which renders
workbooks (https://github.com/sheetmill/sheetmosaic/security/advisories/new); and xlformat, which
formats values and measures text (https://github.com/sheetmill/xlformat/security/advisories/new).
If you are not sure which, report it here.

## Supported versions

xlcraft is in development. Fixes go into the next release; only the latest release receives fixes.

## What happens after a report

The report is acknowledged, reproduced and fixed in the next release, whose changelog states the
fix in its Security section. Reporters are credited there unless they prefer not to be.
