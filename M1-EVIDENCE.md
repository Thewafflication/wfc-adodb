# wfc-adodb: M1 evidence inventory

**Status:** In progress; source and documentation review, 2026-12-03.

## Scope and evidence

The candidate reference is MSADO15.DLL 6.1 / ADO 2.8+, but provider and
client scope have not been approved. The SQLite core, Windows/Wine ODBC and
late-bound COM are distinct paths. TC-0001 exercises the core; TC-0002 covers
ODBC; TC-0003 exercises the DLL, including Clone and XML file persistence.
These cases are implementation evidence, not Microsoft differential evidence.
Microsoft dual-interface clients and connection-point events are unsupported;
actual VB6 and additional ODBC providers remain to be tested. The library has
no established requirement identifiers yet; define those in M1.2 after the
scope decision rather than treating this inventory as requirements.

## Candidate evidence by path

| Path | Existing evidence | Remaining decision or gap |
| --- | --- | --- |
| SQLite core | TC-0001 | Reference parity and scope |
| ODBC | TC-0002 | Supported provider matrix |
| Late-bound COM | TC-0003 | VB6 and reference client coverage |
| Microsoft dual interfaces and events | Not implemented | Scope decision |

## Remaining M1 work

Complete the member-level and behavior-level matrix, identify reference
fixtures and environment details, and resolve scope decisions in the
[completion plan](COMPLETION-PLAN.md). A test ID in this inventory identifies
an existing test; it does not imply that all associated behavior is verified.
