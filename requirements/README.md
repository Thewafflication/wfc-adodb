# ADODB compatibility requirements

These identifiers track the initial compatibility scope. The tests listed
exercise WFC's implementation. Microsoft differential tests are tracked in
the [completion plan](../COMPLETION-PLAN.md).

### REQ-0001 — SQLite connection and execution

The core shall open SQLite files and in-memory databases, execute positional
parameters, report affected rows and errors, and support transactions with
nested savepoints. SQL syntax and results follow SQLite for this backend.

Evidence: [TC-0001](../tests/adodb_test.cpp) exercises connection state,
execution, parameter types, affected rows, errors and transactions.

### REQ-0002 — Recordsets and updates

The core shall support disconnected recordsets and static query cursors with
field metadata and navigation. Updates through an optimistic lock shall
write through for supported single-table SQLite queries. Read-only results
shall refuse writes. A COM Recordset opened from its own Fields shall
report a static client-side cursor, use batch optimistic locking by default,
and honor an explicit read-only lock. While open, its cursor and lock
settings are read-only. Reject out-of-range cursor settings with error
3001. Open without a source or appended fields returns error 3709. During
an immediate edit, OriginalValue and UnderlyingValue retain the prior
value. Both are Empty for a pending new row. Document the supported SQL
shapes and cursor limits.

Standalone COM `GetString` supports `adClipString`. Omitted and empty
delimiters select tab and carriage return. A successful call advances the
cursor past the rows returned. Invalid formats raise 3001. An open
Recordset rejects zero and counts below -1 with 3219, and a valid request
without a current row raises 3021.

Standalone COM `GetRows` returns a zero-based Variant array indexed by
field and then record. A scalar field selector returns only that field. An
open Recordset rejects zero and counts below -1 with error 3219 before it
requires a current row. These invalid calls leave the cursor in place.

Disconnected COM Recordsets return `Bookmark` as a Double and raise 3021
if there is no current record. `GetRows`, `Move` and `Find` accept the
returned token or the integral `BookmarkEnum` values 0, 1 and 2.
`GetRows` with an explicit first, last or saved bookmark can resume from
BOF or EOF. An invalid field selection leaves the cursor in place.

Disconnected `Resync` shall distinguish a closed cursor, a missing
current row, an unsupported affect group, and a populated view with no
base table. Resync of all rows on an empty view shall succeed. These
calls shall leave the cursor and pending edits in place.

Evidence: [TC-0001](../tests/adodb_test.cpp) exercises cursor behavior and
recordset mutations. [TC-0003](../tests/adodb_dll_test.cpp) covers the
late-bound recordset, `GetString`, `GetRows` and persistence paths.

### REQ-0003 — ODBC provider path

The Windows ODBC backend shall use the selected driver for execution, type
conversion and error reporting. The initial conformance fixture shall use a
local Access database. Driver and database support claims shall identify a
tested combination and its limitations.

Evidence: [TC-0002](../tests/adodb_odbc_test.cpp) covers Access execution and
data round trips when it can create an Access fixture.

### REQ-0004 — Late-bound COM and registration

The shared library shall activate its documented COM classes by WFC
identifiers, support opt-in Microsoft identifiers with restoration on
unregister, and keep its dispatch member identities aligned with the ADO 6.1
inventory. Document unsupported calls and their errors. The working scope is
late-bound COM. Early-bound Microsoft interfaces and connection-point events
remain scope decisions.

Evidence: [TC-0003](../tests/adodb_dll_test.cpp) covers activation, dispatch
and supported behavior. [The IDL](../src/adodb.idl) inventories declared
classes, names, dispatch IDs and signatures.

### REQ-0005 — WFC source integration

WFC source programs shall be able to construct the documented ADODB classes
through the interpreter and native runtime. Record behavior and evidence by
host, since WFC's in-process classes and the standalone COM server use
different bindings.

Evidence: WFC integration is documented in the [README](../README.md).
End-to-end evidence for each supported binding is an open item.
