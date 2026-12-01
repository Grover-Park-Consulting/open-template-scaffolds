# Known Errors — OTS Default Standards Layer

**Who reads this:** the AI assistant, naming the error numbers a build plans for, and a shop deciding
what to replace with their own.

**Building from a template?** You don't need to read this file. It lists the database errors the
templates expect and know how to answer, such as two records with the same key. The code you get
names each one in words instead of by number.

> **This is the OTS default standards layer.** When you fork the library, replace this file with your
> own list, or keep it and add to it. Templates name these errors only through the members below,
> so a shop that renames a member renames it here, and the code follows.

**To the AI generating code:**

## How the list is used

- A planned condition (`error-handling.md`, section 4) names the error it answers by a member of
  this list, never by a bare number.
- A build writes a `Public Enum DbErr` into the developer's database holding **only** the members
  its planned conditions use, in one module.
- Where the database already has an enum of error numbers, adopt it whole: add only the members it
  lacks, under its own naming, and use its names in the code.
- A template that plans for a number not listed here adds the entry here, in the same change.
- The list never tries to be complete. Errors nobody plans for are the error-handling step's.
- The library's own deliberate raises are not listed here; `error-handling.md` numbers them by range.

## The list

**Verified** says whether the number has been confirmed by raising it in Access. An unverified entry
is used, and its number is confirmed by the build's checks.

| Member | Number | Raised when | Verified |
|---|---|---|---|
| `DuplicateKey` | 3022 | A unique index or primary key refuses the row | No |
| `RequiredValue` | 3314 | A required field is empty | No |
| `ZeroLength` | 3315 | A field that refuses empty text receives it | No |
| `ValidationRuleField` | 3316 | A field's validation rule refuses the value | No |
| `ValidationRuleRecord` | 3317 | The table's validation rule refuses the row | No |
| `RelatedRecordRequired` | 3201 | A foreign key names no row in the related table | No |
| `RelatedRecordsExist` | 3200 | A delete would leave related rows without their parent | No |
| `FieldTooSmall` | 3163 | The value is wider than the field | No |
| `RowLocked` | 3260 | Another session holds the row | No |
| `DataMacroRefusal` | 3939 | A Data Macro refused the write with `RaiseError` | No |
| `FileNotFound` | 3024 | The database file named does not exist | No |
| `DiskOrNetwork` | 3043 | The disk or network holding the file cannot be read | No |
| `PathInvalid` | 3044 | The path is not a valid path | No |
| `FileLocked` | 3045 | The file is already in use and cannot be opened | No |
| `DatabaseCorrupt` | 3049 | The file cannot be opened as a database; it may be damaged | No |
| `FileNoAccess` | 3051 | The file cannot be opened or written to, usually for lack of permission | No |
| `NotADatabase` | 3343 | The file is not in a database format the engine recognizes | No |
| `WrongPassword` | 3031 | The database password is not valid | No |
| `ItemNotFound` | 3265 | A name was asked for that is not in the collection | No |

## The enum a build writes

```vba
Public Enum DbErr
    DuplicateKey = 3022
    ' ... only the members this build's planned conditions use
End Enum
```
