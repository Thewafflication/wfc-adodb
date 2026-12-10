# wfc-adodb: M1 evidence inventory

**Status:** In progress; source and documentation review, 2026-12-03.

## Scope and evidence

The first differential baseline is Microsoft ADO type library 6.1
(`{B691E011-1797-432E-907A-4D8C69339129}`) on Windows x64. The local
Microsoft `msado15.dll` is file version 10.0.26100.5074 with SHA-256
`DD30EEA1494E8C26C26B951E5BBE359B900EA27BB685902EA88E3D19D141A79D`.
The first provider fixture uses the Access ODBC driver, file version
16.0.20625.20044 on this host. SQLite is the native WFC backend and has its
own behavior baseline, including SQLite SQL syntax.

The first pass covers WFC source programs and standalone late-bound COM.
Microsoft dual-interface clients, connection-point events, VB6 client
verification, and other ODBC providers are open. The local reference
identities describe the planned comparison environment. Existing tests
exercise WFC's implementation. See the [requirements](requirements/README.md)
for stable IDs and the [IDL](src/adodb.idl) for the full dispatch inventory.

## Candidate evidence by path

| Path | Existing evidence | Remaining decision or gap |
| --- | --- | --- |
| SQLite core and cursors | REQ-0001, REQ-0002, TC-0001 | Boundary and error comparisons |
| Windows Access ODBC | REQ-0003, TC-0002 | Compare with ADO through the same driver |
| Winelib ODBC and other drivers | Backend implementation | Provider and runner coverage |
| Late-bound COM | REQ-0004, TC-0003 | Compare by member and verify VB6 |
| WFC source integration | REQ-0005 | Evidence for interpreter and native execution |
| Microsoft dual interfaces and events | Open scope decision | Requires separate requirements |

## First disconnected Recordset comparison

An x64 late-bound comparison opened a Recordset from its own Integer
field in Microsoft ADO 6.1, without a provider or connection. Closed
defaults were server location (2), forward-only cursor (0), and read-only
lock (1). With default settings, Open changed them to client (3), static
(3), and batch optimistic (4). Explicit read-only and optimistic modes
were kept. Pessimistic mode reported batch optimistic while open and
returned to the requested mode after Close. CursorType also returned to
the requested mode after Close. CursorLocation remained client-side.

Assigning cursor or lock settings while open raised 3705. AddNew with an
explicit read-only lock raised 3251. TC-0003 now exercises those outcomes
alongside the existing connected and persisted Recordset cases.

## Disconnected Recordset boundary cases

The x64 Microsoft ADO 6.1 probe also rejects cursor settings outside
CursorLocation 1–3, CursorType 0–3 and LockType 1–4 with error 3001.
Opening with neither a source nor fields reports 3709.

With an explicit optimistic lock (3), a new row reports Empty for
OriginalValue and UnderlyingValue. After Update both reflect the committed
field value. During an edit they retain the saved value until Update or
CancelUpdate. TC-0003 covers these immediate-mode cases. Microsoft ADO
keeps different history in batch mode, which WFC approximates with
immediate updates.

## Disconnected GetString comparison

[`tools/probe-get-string.vbs`](tools/probe-get-string.vbs) runs through
64-bit `cscript.exe` against the Microsoft ADO 6.1 DLL identified above.
It opens an in-memory Recordset with Integer and nullable VarChar fields.

| Case | Microsoft ADO x64 result |
| --- | --- |
| Default or oversized count | Remaining rows, with tab between fields and a carriage return after every row, then EOF |
| One row from the first record | The first row with its trailing delimiter, then position 2 |
| Start at the last record | The last row only, then EOF |
| Explicit empty delimiters | Same behavior as omitted delimiters |
| Custom delimiters and Null text | Applied to field separators, row endings and Null values |
| Format 1 | Error 3001, including with a closed Recordset |
| Count 0 or -2 | Error 3219 when open, with the cursor unchanged |
| No current row | Error 3021 at BOF, EOF or on an empty Recordset |
| Closed Recordset, valid format | Error 3704, including with count -2 |

TC-0003 checks these boundaries through WFC's standalone COM server.

## Disconnected GetRows comparison

[`tools/probe-get-rows.vbs`](tools/probe-get-rows.vbs) uses the same
Microsoft ADO reference. It records zero-based field and record bounds,
a scalar field selector, and cursor position after the call. Counts 0
and -2 raise 3219 without moving the cursor, including a zero count at EOF.
At EOF a valid count raises 3021. TC-0003 checks these outcomes,
including the cells and Null values in both 2-by-1 and 1-by-2 arrays.

On this Microsoft ADO x64 disconnected cursor, `Bookmark` returns a
Double. A saved token for the middle record and the integral value 2
select different records. The integral value 2 starts at the last record.
`GetRows` accepts a first or saved bookmark at EOF, and a bad field name
raises 3265 before repositioning. Separate reference calls confirmed
that `Move` accepts a saved token and `Find` accepts `adBookmarkLast`.
TC-0003 covers these cases for disconnected COM. Provider-specific
bookmark representations remain open.

## Disconnected pagination comparison

[`tools/probe-pagination.vbs`](tools/probe-pagination.vbs) uses the same
Microsoft ADO reference with a three-row disconnected Recordset. With
PageSize 2, setting AbsolutePage to 2 selects record 3. A larger page
or position moves the cursor to EOF. Both properties return -3 at EOF,
-2 at BOF and -1 on an empty Recordset. Zero and negative page sizes,
pages and positions raise 3001 and preserve the previous value or
position. A closed Recordset still validates PageSize, while setting
AbsolutePosition or AbsolutePage raises 3704. The probe includes the
signed 32-bit limits. TC-0003 covers these outcomes through COM.

## Disconnected CompareBookmarks

[`tools/probe-compare-bookmarks.vbs`](tools/probe-compare-bookmarks.vbs)
uses the same 64-bit Microsoft ADO 6.1 runtime. Bookmarks retain their
identity when the cursor is sorted, and comparison uses the order of the
current view. A filtered or deleted token returns `adCompareNotComparable`.
Integral First and Last compare as constants, while integral Current
resolves against the active row. At BOF or EOF, Current raises 3021.
An invalid numeric token or text raises 3598 when compared with a token.
TC-0003 covers the comparisons and confirms the cursor stays in place.

Separate `Supports` calls confirmed that a closed recordset reports no
capabilities for a nonzero mask and that a read-only disconnected recordset
still offers bookmarks but omits edit capabilities. The reference also
reports `adNotify` and `adResync`, which WFC leaves out of its capability
mask while event and provider resynchronization support remain open.

## Remaining M1 work

Complete the member-level and behavior-level matrix, identify reference
fixtures and environment details, and resolve scope decisions in the
[completion plan](COMPLETION-PLAN.md). A test ID in this inventory identifies
an existing test; it does not imply that all associated behavior is verified.

## Disconnected Resync comparison

An x64 Windows Script Host fixture against Microsoft ADO 10.0
(`msado15.dll` 10.0.26100.5074) opened Recordsets built from appended
fields, without assigning an ActiveConnection or SQL source. Both resync
values, 1 and 2, gave the same outcomes for the following affect modes.

| State | Current (1) | Group (2) | All (3) or all chapters (4) |
| --- | --- | --- | --- |
| Closed | 3704 | 3704 | 3704 |
| Empty or filtered to zero rows | 3021 | 3219 | Success |
| Current row, including an uncommitted AddNew | 0x80004005 | 3219 | 0x80004005 |
| BOF or EOF on a view with rows | 3021 | 3219 | 0x80004005 |

An invalid numeric option on an open Recordset returned 3001. A
nonnumeric string returned 0x80020005. With both arguments omitted,
the reference used affect mode 3 and resync value 2. The failure for a
populated view reports insufficient base-table information and leaves
the cursor and any pending edit intact. TC-0003 covers the disconnected
COM paths in `tests/adodb_dll_test.cpp`.
