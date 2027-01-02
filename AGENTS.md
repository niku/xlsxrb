# Instructions for AI Coding Agents

Guidelines for LLM-powered coding assistants (Claude, Cursor, Copilot, Gemini, Antigravity, etc.) and autonomous agents contributing to xlsxrb.

## Core Policies

- Language Policy:
  xlsxrb is an open-source project intended for the global developer community. To ensure accessibility and collaboration across contributors, all code comments, documentation, test names, commit messages, and PR descriptions must be written in English.
- Writing Style & Tone:
  - Factual and Objective: Use restrained, engineering-focused language. Avoid promotional, hyperbolic, or vague adjectives (e.g., "robust", "comprehensive", "seamless", "enterprise-grade", "ultra-fast", "guarantee"). State actual behavior, verified metrics, and technical constraints directly.
  - Minimal Markdown Formatting: Avoid ornamental bold formatting (`**...**`) across table cells, list items, or section headers. Reserve bold styling strictly for genuine emphasis or critical callout banners.
- Minimal Surface Area:
  Do not introduce new files, scripts, tasks, or dependencies unless their necessity is explicitly justified. Use existing tools and tasks (`bundle exec rake test:unit`, `rake typecheck`, `rake mutant:pure`, `bin/pre-push`, etc.).
- Pre-Push Verification:
  Ensure the verification suite passes before pushing or completing a task: `bin/pre-push --all` (executes linting, static typecheck, test suites, and `mutant:pure` for the gated subjects of the changed files in ~45s). For intermediate commits or non-logic tasks, run lightweight verification (`bin/pre-push` or component rake tasks, ~20s) to maintain fast feedback loops. Full RBS runtime validation runs in CI and can be triggered on demand via `bin/pre-push --all --rbs`.
- Atomic Commits & Granularity:
  Each commit must correspond to exactly one logical change, feature, or bug fix. Never bundle multiple unrelated fixes, improvements, or features into a single commit. Every commit must encompass its specific implementation, unit/contract tests, and corresponding CHANGELOG.md entry while satisfying component quality gates. When an ADR involves code changes, include the ADR file (and any superseded status update) in the same commit as the corresponding implementation or deprecation rather than in a separate documentation-only commit. When an ADR requires no code changes (for example, deciding to preserve current behavior or not to adopt a proposed change), commit the ADR file (and any superseded status update) on its own.
- Changelog Policy:
  Maintain `CHANGELOG.md` following [Keep a Changelog](https://keepachangelog.com/) conventions.
  - When introducing user-facing changes (features, deprecations, breaking changes, notable bug fixes, performance improvements, or dependency changes), add concise entries under the `## [Unreleased]` section.
  - Group entries under standard categories: `Added`, `Changed`, `Deprecated`, `Removed`, `Fixed`, or `Security`.
  - When an entry has an issue, link it inline at the end of the entry's first sentence, as in `([#9](https://github.com/niku/xlsxrb/issues/9))`. When it has no issue but a pull request holds its context, link the pull request the same way. A bare `#9` does not become a link in Markdown files. Write each entry so it can be understood without opening the link.
- Commits, Issues, Pull Requests, and ADRs:
  The maintainer's changes are committed directly by default, with the reasons in the commit message. Open an issue or pull request only for context a commit cannot hold: a problem known before the code that fixes it (user reports, work deferred to later), raw evidence (benchmark scripts, logs, measurement environments), changes that need others' input before they land, and changes from other contributors. Record a decision that spans several commits or releases as an ADR in `docs/adr/`.
- Architecture Decision Records:
  An ADR states why the decision was taken up, the options that were considered with the reason each one was or was not chosen, the principles, and the rules a user can observe. Each ADR covers exactly one architectural decision; do not bundle multiple unrelated decisions into a single ADR. Write an ADR only when introducing a new lasting architectural principle or changing an existing ADR; do not write an ADR for routine enforcement of an existing ADR (such as removing duplicate aliases or aligning a lagging method to an already-accepted rule). Rejected options belong in the ADR: a later reader should be able to see that an option was weighed, and why it lost, without searching issues or pull requests. It does not list methods, internal classes, implementation details, or version-by-version steps; those are kept in contract tests, YARD, and `CHANGELOG.md`. When a decision changes, write a new ADR that restates everything still in force, and change the old ADR's status to `Superseded by ADR NNNN` without editing the rest of it. When an ADR requires code changes, pair the ADR (and any status update on a superseded ADR) with the code commit that introduces the corresponding implementation or deprecation rather than splitting it into a separate documentation-only commit. When an ADR requires no code changes (such as preserving current behavior or declining a proposed change), commit the ADR on its own.
- Deprecation Policy:
  Do not break an `@api public` API in a patch release. Warn first with `Xlsxrb::Deprecation` in the current minor series and make the change in the next minor release, as described in "The `@api public` Contract and Deprecation Policy" in [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md). A security fix keeps to the same rule unless the harm is severe (for example, reading or writing a file the caller did not name, or running code), as described there. Whether harm is severe is left to the maintainers' judgment.
- Byte vs Character Indexing Consistency:
  When scanning XML or raw data with fast string indexing (`String#index` or `String#rindex`), never mix character-level indices with byte-level operations (`String#byteslice`, `String#getbyte`). Always convert the buffer to binary (`str.b` or `force_encoding(Encoding::BINARY)`) before scanning so that index positions correspond 1:1 to byte offsets. Mixing character indices with byte slicing causes terminal row truncation and silent data corruption when documents contain multibyte (e.g. CJK or emoji) characters.

## Quality Gates by Component

When modifying specific parts of the codebase, the following verification standards must be satisfied:

1. Pure algorithms and coordinate logic (`lib/xlsxrb/elements/`, `lib/xlsxrb/ooxml/utils.rb`, `lib/xlsxrb/dsl_helpers.rb`, `lib/xlsxrb/number_formatter.rb`):
   - Quality Attribute: Test Suite Rigor / Detection Power
   - Verification: `bundle exec rake mutant:pure`
   - Requirement: Maintain a 100.00% mutation kill rate across all 82 subjects that `mutant:pure` names in the `Rakefile`. Do not accept surviving mutants in them. `bundle exec rake mutant:diff` also mutates changed methods outside these subjects and is advisory there: a survivor points to a possible gap in the tests, and neither blocks a change nor fails CI.

2. Public interfaces and method signatures (`lib/`, `sig/`):
   - Quality Attribute: Type Safety (Static & Dynamic)
   - Verification: `bundle exec rake typecheck` (and `rake sig` to synchronize)
   - Requirement: 0 Steep type errors. Inline annotations (`#: ...`) must match implementation.

3. XML serialization and OpenXML writers (`lib/xlsxrb/ooxml/writer*`):
   - Quality Attribute: Specification Conformance / Interoperability
   - Verification: `bundle exec ruby -Ilib -Itest test/xsd_validation_test.rb`, `bundle exec ruby -Ilib -Itest test/contract/excel_rules_test.rb`, `bundle exec rake audit:unmapped`, and `bundle exec rake audit:xsd_coverage`
   - Requirement: Compliance with ECMA-376 Part 4 XML Schema sequence constraints (`xs:sequence`), no violations of the rules in `test/support/excel_rules.rb` (a file that breaks them can pass schema validation and still make Excel repair it or crash), OOXML scope boundaries defined in `docs/SPEC_SOURCES.md`, and target selection rules in `.agents/skills/spec-compliance/SKILL.md`.

4. Streaming pipelines and row iteration (`lib/xlsxrb/stream_*`):
   - Quality Attribute: Resource Efficiency / Memory Stability ($O(1)$)
   - Verification: `bundle exec rake test:perf`
   - Requirement: Retained memory must remain constant (< 5MB across 10,000+ rows).

5. Throughput and computational complexity (`lib/xlsxrb/ooxml/worksheet_parser.rb`, `lib/xlsxrb/ooxml/xml_builder.rb`, `lib/xlsxrb/number_formatter.rb`):
   - Quality Attribute: Processing Speed / Linear Complexity ($O(N)$) & Low GC Churn
   - Verification: `bundle exec ruby -Ilib -Itest test/performance/throughput_test.rb` (with `test/performance/baseline.json` / `bundle exec rake perf:baseline`) and `bundle exec rake benchmark:ips`
   - Requirement: Allocation caps (< 25 objects/row write, < 15 objects/row read), regression within `test/performance/baseline.json` tolerance (`1.20x`), scaling ratio $\le 15.0\times$ on $10\times$ input growth.

6. Security, DoS defense, and regular expressions (`lib/xlsxrb/ooxml/`, `lib/xlsxrb/ooxml/crypto/`):
   - Quality Attribute: Availability / Attack Resilience
   - Verification: `bundle exec ruby -Ilib -Itest test/security_resilience_test.rb test/dos_protection_test.rb test/zip_bomb_test.rb test/encryption_security_audit_test.rb test/xlsxrb/fuzz_regressions_test.rb`, `bundle exec rake fuzz:ooxml`, and `bundle exec rake bundle:audit`
   - Requirement: Zero ReDoS catastrophic backtracking (< 50ms on 10k+ adversarial inputs), ZIP bomb bounds, zero CVEs. Every XML writer outside the row-rate hot paths (`Ooxml::WorksheetWriter`, `Ooxml::WorkbookWriter#write_shared_strings_xml`) builds XML through `Ooxml::XmlBuilder` (`test_xml_builder_writers_emit_no_raw_start_tags` fails on raw start-tag literals in `writer.rb`, `writer/*.rb`, or `crypto/agile.rb`). In the hot-path writers, every attribute value is escaped (`escape_xml`), converted to an Integer, or a constant; `test_writers_escape_every_attribute_value` fails otherwise and rejects raw attribute construction in any other file under `lib/`. An unescaped hot-path attribute expression is listed with its reason in `UNESCAPED_ATTRIBUTE_VALUES` in `test/security_resilience_test.rb` and needs a test passing a value containing `"` and `<` through it.

7. Builder / Reader API consistency (`lib/xlsxrb/worksheet_builder.rb`, `lib/xlsxrb/stream_writer.rb`, `lib/xlsxrb/elements/worksheet.rb`, `lib/xlsxrb/stream_sheet.rb`):
   - Quality Attribute: API Symmetry / Lossless Round-Trip Fidelity
   - Verification: `bundle exec ruby -Ilib -Itest test/contract/api_symmetry_test.rb`, `test/contract/public_api_snapshot_test.rb` (`bundle exec rake api:snapshot`), `test/contract/combinatorial_round_trip_test.rb`, `test/contract/adr_invariants_test.rb`, `bundle exec rake doc:test`, `bundle exec rake coverage:diff`, and `bundle exec rake test:contract test:pbt`
   - Requirement: 0 method or arity discrepancies between builders, lossless `Read(Write(X)) = X`.

8. Concurrency, thread safety, and Ractor isolation (`lib/`):
   - Quality Attribute: Concurrency Safety / Ractor Shareability
   - Verification: `bundle exec ruby -Ilib -Itest test/concurrent_test.rb`
   - Requirement: 100% constant shareability across `Xlsxrb` namespace, 0 `Ractor::IsolationError` in parallel pipelines.

9. Visual rendering and WebAssembly playground (`examples/visual/`, `docs/visual/`, `docs/preview.html`):
   - Quality Attribute: Visual Rendering Fidelity / WebAssembly Compatibility
   - Verification: `bundle exec rake test:visual`, `bundle exec rake doc:check`, and `bundle exec rake doc:e2e`
   - Requirement: Pixel difference within thresholds ($\le 100$px tables, $\le 500$px charts), 100% passing Wasm playground presets with COOP/COEP headers.

Detailed procedural playbooks are documented in `.agents/skills/` and [docs/QA_AGENTS.md](docs/QA_AGENTS.md). For local environment setup (Dev Container) and test command references, see [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md).
