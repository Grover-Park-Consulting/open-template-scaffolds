---
step: 00-procedures
title: "The procedures this template writes"
platform_facts: []
route: both
---

**Who reads this:** the AI assistant, drafting the design.

## The procedures

These are this template's procedures as its code steps write them. Draft the design spec from them:
give each procedure the declaration below, say what it does, and state its role and
planned conditions as given (`error-handling.md` 5.1 and section 4). Draft no signature or behaviour of
your own. A change to either is the developer's decision: ask it before you present the design.

### AssignOfficial

```vba
Public Function AssignOfficial(ByVal lngGameID As Long, _
                               ByVal lngOfficialID As Long, _
                               ByVal lngOfficialPositionID As Long) As Long
```

Assign one official to one position on one game. Returns the new GameOfficialID, or 0 when the assignment is refused.

Role: entry point (reporting handler). Planned condition: `DbErr.DuplicateKey` on the insert (4.1): someone else made the assignment first; the person is told and it returns 0.

### ValidateAssignment

```vba
Public Function ValidateAssignment(ByVal lngGameID As Long, _
                                    ByVal lngOfficialID As Long, _
                                    ByVal lngOfficialPositionID As Long, _
                                    ByRef strRefusalReason As String) As Boolean
```

All-or-nothing pre-checks for one assignment; on the first failure, set strRefusalReason and exit False. True = safe to insert.

Role: step (propagating handler: it opens a recordset).

### GetApplicablePayRate

```vba
Public Function GetApplicablePayRate(ByVal lngPlayLevelID As Long, _
                                     ByVal lngOfficialPositionID As Long, _
                                     ByVal dtGameDate As Date) As Variant
```

Resolve the effective-dated rate for (level, position) as of a game date. Returns Null when no rate row applies — caller surfaces a warning, never guesses a rate. The return type is Variant, not Currency, because VBA's own Currency data type (unlike an Access table field of that type, which is nullable) is a fixed-point numeric type and cannot hold Null - assigning Null to it raises runtime error 94. A $0 rate and "no rate exists" must stay distinguishable, matching what the paired outcome-first template's query returns for the same case (Business Rule 6, "never silently a $0 rate").

Role: step (propagating handler: it opens a recordset).

### GetAppSetting

```vba
Public Function GetAppSetting(ByVal strSettingName As String) As String
```

Read one named setting from tblAppSetting; empty string when absent. Single purpose: settings live in data, never hardcoded (Business Rule 9's photo folder is the first consumer; every later setting reuses this).

Role: step (propagating handler: it opens a recordset).

### EnsureGameValidationRule

```vba
Public Sub EnsureGameValidationRule()
```

Attach the row-level Validation Rule enforcing Business Rules 4 and 7 to tblGame. Run once, after the schema's tables are built; safe to run again - it overwrites the same text rather than layering a second copy.

Role: entry point (reporting handler).

### GameLevelID

```vba
Public Function GameLevelID(ByVal lngGameID As Long) As Long
```

A game's play level, read through its home team - never stored on the game itself (schema Business Rule 5). Returns 0 when the game or its home team can't be found.

Role: step (propagating handler: it opens a recordset).

### OfficialAge

```vba
Public Function OfficialAge(ByVal lngOfficialID As Long) As Variant
```

An official's age, computed from BirthDate as of today - never stored anywhere (schema Business Rule 8). Returns Null when BirthDate is unknown, which is why this is a Variant rather than an Integer.

Role: step (propagating handler: it opens a recordset).

### EnsurePhotoFolder

```vba
Public Function EnsurePhotoFolder() As Boolean
```

Confirm the shared folder named in tblAppSetting.OfficialPhotoFolder exists - never create one locally in its place (schema Business Rule 9; see templates/_materialization.md -> External file assets, "shared content folders: VERIFY, never create"). Returns False, with a message naming the folder, when it can't be reached.

Role: step (no handler: it opens nothing to release). Its False means the folder cannot be used, and it has told the person; a fault passes to SetOfficialPhoto, which reports it.

### SetOfficialPhoto

```vba
Public Function SetOfficialPhoto(ByVal lngOfficialID As Long, ByVal strSourcePath As String) As Boolean
```

Copy a picked photo into the shared folder under a controlled name, and record that name on the official - never the source path, never the file itself (schema Business Rule 9). The controlled name carries the picked file's own extension, which can change between picks for the same official (a .jpg replaced by a .png) - so the new name is not always the old name. The record change is held in a transaction until the new file is in place: the file is copied beside the old one under a temporary name, swapped in, and only then is the record committed. A failure before the commit rolls the record back and leaves the old photo. After the commit, the official's previous file is deleted by its recorded full name, when that name differs from the new one; guessing the old extension would miss an extension change.

Role: entry point (reporting handler). Planned condition: the transaction (4.2), whose pass-on also removes a leftover temporary copy.

### ListOpenObjects

```vba
Public Function ListOpenObjects() As String
```

Recognition only. Returns "" when nothing in this database is open, and otherwise one indented line per open object for a caller to print. Access's own tables are skipped: AllTables lists them, they are never this system's business, and an open one is not something a developer would be asked to close.

Role: step (no handler: it opens nothing to release).
