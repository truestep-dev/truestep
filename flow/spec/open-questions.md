# Open questions (v0)

Not decided in this draft, except the items marked *Decided*. Each open item says what v0 does
meanwhile.

## Program

1. **Stable statement ids.** `callId` positions are indices, so inserting a statement shifts the
   positions after it; resume (a replay of the run history keyed by position) therefore requires
   the identical program. A converter-assigned
   stable `sid` per statement would allow resuming a slightly fixed program. v0: indices, resume
   only with the same program hash.
2. **`goto` and flowcharts.** PAD labels/`GOTO` and UiPath flowcharts are graphs. v0 rejects what
   a converter cannot structure. How much structuring (loops from back-edges, a state-machine
   lowering inside one flow) a converter should attempt is open; measure on real flows first.
   Today uipath2flow structures a flowchart as nested statements only when the graph reachable
   from its start node is a tree (steps, decisions and switches whose branches never meet again,
   not even a decision whose two branches go to the same node) and its conditions and switch
   expressions convert; any other flowchart becomes one `unsupported` statement. Nodes that the
   start node cannot reach are dropped without a report item. pad2flow structures, in each block,
   the first `LABEL` that a `GOTO` of the block reaches with no loop between (the `GOTO` may sit in
   nested `IF`, `SWITCH`, `BLOCK` and error handler arms): the statements from its first forward
   `GOTO` up to the `LABEL` become a `while` with `max` 1 ending in `break` (the `GOTO` is a
   `break`), the statements after the `LABEL` up to its last backward `GOTO` a `while` with the
   condition `true` ending in `break` (the `GOTO` is a `continue`; `max` is the converter's
   `--loop-max`, reported as `loop-max-default`; a `GOTO` to a `LABEL` right after this `while`
   is a `break`); then the next such `LABEL` after them. A `GOTO`
   across a loop or into a block, a `GOTO` to another label inside such a `while`, and `EXIT LOOP` /
   `NEXT LOOP` directly inside one (the `while` would take them) stay `unsupported`; a `LABEL`
   is a report item with no statement. In a corpus of public GitHub sources (collected 2026-11: 44 UiPath
   repositories, 308 PAD flows), 76 of 1035 `.xaml` files hold 82 flowcharts, nested ones
   included: 53 tree-shaped (37 convert, 16 are unsupported for other reasons), 17 whose
   branches join, and 12 (in 6 repositories) with a loop. 36 PAD flows (from 21 repositories)
   contain `LABEL`, 33 of them also `GOTO`. Of their 70 `GOTO`s, 49 convert (2026-12); of the other 21, 10 sit in a
   statement that is unsupported for another reason.
3. **Catching `MaybeAfterEffect`.** v0 requires an explicit per-arm opt-in. Should the opt-in also
   require a reconcile step (call a read capability) before continuing? Not specified.
4. **Loop limit defaults.** *Decided:* every loop keeps its own literal `max` (program.md §3);
   there is no program-level default, which would hide the limit from the statement. A converter
   that cannot infer a limit uses its option `--loop-max` (default 100 000, both converters; they
   refuse a value outside 1..10 000 000) and reports
   `loop-max-default`; a count the converter computes from literals that exceeds the `max` ceiling
   (10 000 000) is clamped to it and reported as `loop-max-clamped` (conversion-report.md).
5. **Conversion report schema.** *Decided:* fixed in [conversion-report.md](conversion-report.md)
   (v0.1), without source line numbers. `path` already locates every item (and is the `origin.path`
   of the statement an item produced); the PAD parser does not keep line numbers, and the UiPath
   converter, which could read them from the XAML, leaves them out so both converters agree. Neither
   converter sets `origin.line`; the program schema keeps it optional for other producers.
6. **`switch`.** *Decided:* no native `switch`; the converters lower PAD `SWITCH`, UiPath
   `Switch` and UiPath `FlowSwitch` to an `if` chain (the report items of the first two note the
   lowering). A native statement would need a new statement kind in the program schema, the
   runners' check and interpreter, and the examples, for shorter positions only. Revisit together
   with stable statement ids (item 1).
26. **Parameters of the entry flow.** A `callFlow` must give every param that has no `init` (program.md, `callFlow`),
   but the entry flow has no caller and a run gives values only to `inputs`; nothing says what
   the entry flow's params start as. The Python runner starts them as their `init` (or `null`),
   like locals. UiPath takes a run's arguments as `Main`'s `In`/`InOut` arguments (given nothing,
   an `In` argument starts as its declared default or the type's default). Either a run gives
   values to the entry flow's params, or the converter turns them into `inputs` (pad2flow already
   makes PAD variables that a flow reads but never assigns run `inputs`). v0: uipath2flow gives
   `int`, `decimal` and `bool` params the type's default as `init` and reports the entry workflow
   as `approximated` when it has `In`/`InOut` arguments (24 entry `In` arguments in the 2026-11
   corpus).

## Values and expressions

7. **`double`.** UiPath uses `Double` widely; v0 has only `decimal`. A converter maps `Double` to
   `decimal` and reports it; results differ for values a double cannot represent exactly
   (`0.1 + 0.2`). Add `double` with `R` round-trip formatting, or keep decimal-only?
8. **`any` and nullability.** `null` is in every type and `any` exists for converter output. A
   stricter v1 (non-null types, no `any`) would move more errors to load time.
9. **Equality of lists, records and tables.** `TypeMismatch` in v0 (.NET compares references).
   Structural equality would need a definition for tables (column order, cell types).
10. **Culture set.** v0 supports `invariant` and `ja-JP`, pins the one culture-dependent pattern
    (`G`) literally, and records ICU samples with the vectors. Which other cultures, and how
    to pin their patterns, is open.
11. **XML, hashing, regular expressions.** Pure, and present in source flows, but not in v0.
    Regular expressions are the hardest: .NET `Regex` is the reference and differs from other
    engines (escape rules, lookbehind, Unicode classes). Probably a capability rather than an
    expression function.
12. **Time zones.** `datetime` always carries an offset; zones appear only in `parseDateTime` and
    `flow.now` (IANA ids, a bundled tzdb of a declared version recorded per run; resume refuses on a
    version mismatch). A zone-aware `date.inZone` is open.
13. **PAD-compatible functions.** `pad.add`, `pad.eq` exist because PAD coerces. Which other PAD
    behaviours need a `pad.*` function (text to number conversion, date display) is open, and
    should follow VM-verified vectors only.

24. **List and table functions.** v0 has `count/item/append/insert/remove/reverse/distinct/sort/contains/filter` for lists
    and `rowCount/columns/row/cell/column/rows/filter/addRow/removeRow/setCell` for tables. PAD and UiPath also sort by property,
    slice, merge, subtract and join; those source actions are
    reported as `unsupported` until each has an exact definition and vectors.
25. **Run history size.** The history stores results of calls (program.md §10); large tables make
    it large. Storing only a digest for results the program does not use, or a reference to a
    side file, is open.

## Capabilities and bindings

14. **Catalog gaps** (catalog-and-binding.md §1): server identity in the F# server's catalog and
    a check against the pinned server, per-action `version` / `preVersion` in the catalog
    (`preVersion` is not in catalog.schema.json), and a description per error code in the
    servers' catalogs. Source-namespaced names need no `aliases` to bind: a source capability
    binds to a tool through an adapter (catalog-and-binding.md §2.2), and the source catalog
    declares the shape only (§4a). Secrets are closed in the spec (secrets.md §4); no server
    resolves secrets yet.
15. **Handles.** v0 forbids handles in non-idempotent capabilities and makes them non-resumable;
    resources (program.md §5.1) cover the cross-call cases. Whether handles are still needed, and
    whether resources may be passed to sub-flows or stored in variables, is open.
16. **Large tables.** By value up to 16 MiB. Paging or table handles later.
17. **How connections reach servers.** v0 says `initialize` `_meta`; a configuration file passed
    at start-up would also work and is simpler for third-party proxies.
18. **Pinning `http` servers.** Only a self-declared version can be checked. Signed catalogs?
19. **Binding safety stricter than the tool catalog** (catalog-and-binding.md §2.1) changes the
    runner's decisions but not the wire (`callId` is sent iff the tool catalog says so). Is that
    enough, or should a stricter binding make the runner refuse automatic retries entirely?

## Secrets

20. **Remote provisioning.** v0 requires typing secrets on the target machine. An administrator
    encrypting for a machine's public key (enrolment, sealed boxes) would help fleets.
21. **Service accounts.** A runner running as a service user needs the secrets set as that user
    (DPAPI `CurrentUser`). `LocalMachine` scope would let any local user decrypt; not allowed in
    v0.
22. **macOS** and a libsecret key provider.
23. **Secrets in UI procedures.** Typing a password into a window through UI automation exposes
    it to the screen and to accessibility clients. Which UI procedures may accept a `secret`, and
    whether L0 runtimes may, is open.
