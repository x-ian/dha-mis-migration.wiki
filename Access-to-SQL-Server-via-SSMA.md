### Prerequisites

* Access, SQL Server, SSMA
* Compacted and permission-less Access 2003 DB

[[test|Access-to-SQL-Server-via-SSMA]]

### Access

1. 'Cleanup' Access by executing these statements in the Immediate window of VBA
```
DoCmd.RunSQL "UPDATE art_person SET [Qualification]=888 WHERE [Qualification] IS NULL;"
DoCmd.RunSQL "UPDATE psm_dist_item SET [units_adjust]=0 WHERE [units_adjust] IS NULL;"
DoCmd.RunSQL "UPDATE psm_dist_item SET [consum_min]=0 WHERE [consum_min] IS NULL;"
```

### SSMA

1. Start migration wizard
1. Select all tables from Access DB except MSys... and deselect queries
1. Let SSMA create a new SQL Server DB
1. Don't link tables