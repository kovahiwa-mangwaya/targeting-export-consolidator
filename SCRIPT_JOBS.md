# Jobs performed by `consolidate_targeting.py`

The script consolidates, deduplicates, checks, and reports on TA targeting
spreadsheets. Its jobs are to:

1. Find and read the Excel targeting files inside each TA folder.
2. Combine each TA's records into one workbook.
3. Identify repeated households by External Household Code and keep the copy
   from the latest export.
4. List differing copies of a household for review.
5. Make repeated form codes unique by adding a device identifier.
6. Flag duplicate form codes and incorrectly formatted phone or payment
   numbers.
7. Create summary reports with counts, unreadable files, and household codes
   found in multiple TAs.
8. Optionally create cleaned workbook copies after records are marked
   `REMOVE`.

The script does not modify the original source exports.
