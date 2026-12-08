# dataset_import.py

Creates a custom dataset in IBM Guardium Data Detection and Response (DDR) SaaS from an Excel workbook (`.xlsx`) and loads the rows into it. It was written for an Active Directory (AD) export, but it works with any workbook whose first row holds column headers.

The script is interactive. It asks a few questions, then calls the Guardium REST API. It uses only the Python standard library, plus `openpyxl` to read the workbook.

## Requirements

- Python 3
- `openpyxl`: `pip install openpyxl`
- A Guardium API key for your tenant. You need its **encoded** value (the token), with or without the leading `Basic `.
- A workbook (`.xlsx`) with the column names in the first row of the sheet.

## Quick start

1. Put `dataset_import.py` and your workbook in the same folder. The script offers `fake_AD_sample.xlsx` as the default file if it is in the script's folder.
2. Run it:

   ```
   python3 dataset_import.py
   ```

3. Answer the prompts (see below).

To see what would be sent without sending anything, add `--dry-run`:

```
python3 dataset_import.py --dry-run
```

In a dry run the script still makes one read-only request to test your token. It sends no create or insert requests.

## The prompts

| Step | Prompt | Notes |
|---|---|---|
| 1 | Data center | US (`https://guardium.security.ibm.com/`), EU (`https://eu.guardium.security.ibm.com/`), or a custom base URL. Anything after the host name is ignored. A plain `http://` URL triggers a warning, because it sends your token unencrypted. |
| 2 | Encoded token | Typed input is hidden. The script tests it with a read-only request that lists datasets. You get three attempts. |
| 3 | Action | Create a dataset, insert rows into a dataset, both, or quit. |
| 4 | Spreadsheet, then dataset name | See below. |

### Spreadsheet file

- If `fake_AD_sample.xlsx` is in the same folder as the script, it is offered as option 1.
- If it isn't there, or you choose "Enter a different path", the script lists the `.xlsx` files in your current working directory. Enter a number from that list or a path. A relative path is resolved from the current working directory. An absolute path or `~/...` works from anywhere.
- The script reads the sheet named `AD_Sample_Scrubbed`. If the workbook has no sheet with that name, it reads the first sheet.
- Blank rows are skipped. Empty and whitespace-only cells become empty strings.

### Dataset name

The name is suggested from the file name. For example, `fake_AD_sample.xlsx` becomes `FAKE_AD_SAMPLE`.

- Characters other than letters and digits become underscores, and the result is uppercased.
- A name that starts with a digit or is a Redshift reserved word gets a `DS_` prefix, for example `2024-users.xlsx` becomes `DS_2024_USERS`.
- If no valid name can be made, you are asked to type one.
- If you type your own name, spaces and lowercase are fixed for you. See the rules below.

The script warns you if a dataset with that name already exists when you are creating one, or doesn't exist when you are inserting. The check looks at the first 100 datasets on the tenant.

## What gets created

### Dataset name rules

A dataset is a table in the backend database (Amazon Redshift), so the name must be a valid Redshift identifier:

- `A-Z`, `0-9` and `_` only, uppercase
- starts with a letter or underscore
- 1 to 127 characters
- not a Redshift reserved word (for example `USER`, `TABLE`, `SELECT`, `ORDER`, `GROUP`, `TIMESTAMP`)

### Column names: lowercase or camelCase only

Every header in the first row is converted to camelCase before it is used, both for the column definition and for the row values. **All-uppercase column names caused report errors** (found with a column named `LOB`), so the script never sends one.

| Header in the workbook | Column name |
|---|---|
| `LOB` | `lob` |
| `source_extract` | `sourceExtract` |
| `Employee ID` | `employeeId` |
| `sAMAccountName` | `sAMAccountName` (unchanged) |
| `memberOf` | `memberOf` (unchanged) |
| `_id` | `_id` (unchanged) |

Words separated by spaces, underscores or hyphens are joined. A word that is all uppercase is lowercased. A word that already mixes upper and lower case is kept as it is. The script stops with an error if two headers end up with the same name once converted.

Do not name a column `IngestTimestamp`. The API adds a column with that name itself.

### Column types and sizes

| Column | Type | Size |
|---|---|---|
| `pwdLastSet`, `lastLogon` | `TIMESTAMP` | `10` |
| Everything else | `TEXT` | the smallest of 32, 256, 1024 or 4096 bytes that fits the longest value, but never below 256 |

All columns allow null values.

`pwdLastSet` and `lastLogon` hold Active Directory FILETIME numbers (100-nanosecond ticks since 1601-01-01 UTC). The script converts them to ISO 8601 UTC, for example `2025-01-01T15:04:05Z`, because timestamps sent as plain strings break reports. Blank values, `0` and `9223372036854775807` (AD's "never") are left out, so the column holds no value for that row. A value that is not a number stops the run and names the row and column.

To use different timestamp columns, change `FILETIME_COLUMNS` near the top of the script.

### Values that are too long

The largest `TEXT` size is 4096 bytes. If any value is longer, the script lists the column and the rows affected, then asks you to choose:

1. skip those rows
2. cut the long values to 4096 bytes (data is lost; the cut is made at a whole character)
3. quit so you can fix the workbook

Nothing is cut or skipped without your choice.

### Inserting rows

Rows are sent in batches of 1000. After each batch the script checks that the server reports the same number of rows inserted as were sent, and stops with an error if not.

## Certificate warning

If the server's certificate is not trusted, the script prints a warning and continues **without certificate verification**. Your token could be exposed to an impostor server, so check the data center choice and your network before accepting that.

## Changing an existing dataset

The script only creates new datasets and inserts rows. It does not change the columns of an existing dataset or delete one.

To pick up changed column names or types, the dataset has to be deleted and created again. This was not tested through this script. Deleting is done with the API call `DELETE /api/v3/integrations/datasets?dataset_names=<NAME>` (`EcosystemService_DeleteDatasets`), and it removes the rows too.

## Troubleshooting

| Symptom | Likely cause |
|---|---|
| "Could not authenticate" | Wrong token, or the token was issued on the other data center. |
| "The default file was not found" | `fake_AD_sample.xlsx` is not in the script's folder. Enter a path instead. |
| "Column names clash after camelCase conversion" | Two headers become the same name, for example `Employee ID` and `employee_id`. Rename one in the workbook. |
| `... is not a Windows FILETIME number` | A value in `pwdLastSet` or `lastLogon` is not an 18-digit FILETIME. Fix that cell, or change `FILETIME_COLUMNS`. |
| Creating fails because the dataset exists | Choose another name, or delete the dataset first. |
| Insert fails with "sent N, server reported M" | The server did not accept every row in that batch. Read the response printed with the error. |
