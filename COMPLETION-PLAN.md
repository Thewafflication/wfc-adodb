# wfc-adodb: compatibility completion plan

**Status:** Proposed; baseline 2026-12-03. **Version:** 0.4.5.

**Reference target:** MSADO15.DLL 6.1 / ADO 2.8+.

## Baseline and scope

The library implements a SQLite-backed core, ODBC support and late-bound COM.
Some methods return unsupported errors; Microsoft dual-interface vtables and
connection-point events are absent. Provider coverage and VB6 client
compatibility remain limited.

This plan defines proposed work, not a claim that compatibility has been
measured. Scope changes and variances require the relevant owner decision.
The library version and release schedule are not changed by this plan.

## Milestones and increments

Complete increments in order within a milestone; milestones may overlap when
their dependencies and files permit. Each increment produces a reviewable
change with requirements, tests and evidence updated together.

### M1: Scope and requirements

- [x] **M1.1** Choose reference ADO versions and provider/client combinations
  to support.
- [ ] **M1.2** Create stable requirements and inventory members, errors,
  providers and hosting paths.
- [x] **M1.3** Reconcile README statements on Clone, persistence and batch
  updates against code and tests.

**Progress:** See the [M1 evidence inventory](M1-EVIDENCE.md). The remaining
unchecked work and scope decisions are open.

**Exit:** All increments have linked evidence or an explicitly approved
variance; the milestone status and remaining work are recorded.

### M2: Reference and test matrix

- [ ] **M2.1** Build differential fixtures for connections, commands,
  parameters, recordsets and types.
- [ ] **M2.2** Compare cursor, transaction, error, persistence and event
  behavior with named providers.
- [ ] **M2.3** Record environment and provider versions and identify
  unsupported outcomes.

**Progress:** Provider-free Microsoft ADO x64 comparisons cover disconnected
cursor settings, immediate field snapshots, `GetString`, `GetRows`, and
disconnected `Resync`. The
[evidence inventory](M1-EVIDENCE.md) records the environment and results.

**Exit:** All increments have linked evidence or an explicitly approved
variance; the milestone status and remaining work are recorded.

### M3: Feature completion

- [ ] **M3.1** Prioritize unsupported operations, query-update restrictions
  and provider coverage.
- [ ] **M3.2** Implement agreed features in small increments with behavior,
  error and regression tests.
- [ ] **M3.3** Decide separately on dual interfaces, events and binary
  persistence before claiming them.

**Exit:** All increments have linked evidence or an explicitly approved
variance; the milestone status and remaining work are recorded.

### M4: Client interoperability

- [ ] **M4.1** Test real VB6 early- and late-bound clients for each supported
  binding.
- [ ] **M4.2** Verify activation, registration restoration and ODBC provider
  failures.
- [ ] **M4.3** Exercise SQLite and the approved ODBC provider matrix in
  integration tests.

**Exit:** All increments have linked evidence or an explicitly approved
variance; the milestone status and remaining work are recorded.

### M5: Release readiness

- [ ] **M5.1** Close or disposition every in-scope requirement and matrix
  entry.
- [ ] **M5.2** Publish traceability, compatibility statement and
  platform/package results.
- [ ] **M5.3** Record release readiness and remaining approved exclusions.

**Exit:** All increments have linked evidence or an explicitly approved
variance; the milestone status and remaining work are recorded.

## Verification and completion gate

- Every in-scope requirement has a status and linked test or reference
  evidence; unknowns and unsupported behavior are not counted as passing.
- Record reference component, environment, expected and actual behavior,
  and a disposition for each difference. Update compatibility documentation
  in the same increment as behavior or evidence changes.
- Run the library commit gate and x64 verification locally; use CI for x86
  and ARM64. Validate standalone and WFC integration when each is claimed.
- Record approved exclusions, platform results, package verification and
  release readiness before declaring the agreed scope complete.

## Dependencies and decisions

Reference systems, test fixtures, provider availability and any foreign
client or host support must be identified before their corresponding
increments can close. Existing approved WFC deferrals remain in force.
Library changes that require WFC integration are coordinated separately;
this plan does not authorize changes to the parent WFC repository.
