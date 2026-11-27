# SEZ Stack editorial diagnosis and coverage

Authority: complete prose refactor of `sez-stack.html`; preserve December 2025 / v0.4.38 historical framing, claims, examples, figures, definitions, references, normative requirements, formulas and code. Reports stay untracked.

## Reading and register

Read all 1,728 extracted blocks (18,140 whitespace-delimited words), including the full contents list, tables, module inventories, formulas, CLI examples, glossary and version history. Sampled openings from `beauty.html`, `prefabricated-construction.html`, and `competitive-topologies.html` for venue habits without making authorship claims. Target register: formal institutional argument followed by technical specification. Preserve the author's direct causal argument, named examples and detailed operational mechanisms; avoid importing personal-essay fragments into the specification.

Required sources read: editorial assignment contract; Sepia skill, professional pass, technical article domain, discourse sections 1–3, full style pass with fiction exclusions, GPT prose-family prior; ecosystem invariants, harness, external-document, technical-language, public-artifact-source-check and product-framing policies; raeez-site AGENTS and README; centcom register card. Historical preservation governs conflicts with present product framing. Feed read: two distinct entries share the same article ID; parent notified and owns feed integration.

## Diagnosis before edits

1. Density / abstract setup: “providing the conceptual scaffolding necessary to understand both the problem being solved and the architectural choices that define the solution” (280) repeats the section's purpose instead of advancing the argument. “three fundamental ways that together represent a paradigm shift” (282) delays the three actual distinctions.
2. Stacked promotional adjectives: “complete, modular, and version-controlled legal-regulatory-fiscal-technical architecture” (272), “planetary-scale laboratory” (275), and “technically impressive” (306). Retain architecture and scope; express the mechanisms directly.
3. Repeated rhetorical contrast: “does not eliminate human judgment but rather relocates it” (286), “The token is decentralized; the security is not” (308), “not because deliberation tools are inadequate but because structural monopoly” (332), “not just observers” (1589). Keep exclusions where they bear substantive scope; remove duplicate contrast where the positive mechanism carries the same meaning.
4. Ornamental or imprecise verbs: “must navigate dozens of legal systems” (290), “reinvent the wheel” (302), “where network effects manifest” (897), “bridge human law” (1527). Replace with the action the actor takes.
5. Redundant announcements and recaps: architecture introductions (880/882), the opening of the module system (926), and “Based on the comprehensive analysis above” (840). Keep the dependency sequence but reduce repeated summaries.
6. Tangled sentences: abstract jurisdiction inventory (274), enabling authority inventory (884), lockfile inventory (1025), definition credential binding (1040), and commitment binding paragraphs later in the specification. Split at genuine changes of subject while keeping every item and requirement.
7. Middle prose uses repeated “This enables…” wrappers and nominalizations around already precise mechanisms: 1124, 1130, 1143, 1315, 1331, 1459, 1463. Prefer named actors, actions and consequences.
8. Technical filler: “obviously resolvable” (1463), “ergonomic operation while preserving flexibility” (1459), “provides value immediately” (1585). Replace with the specific capability already stated.
9. Normative and factual boundaries remain load-bearing: MUST/SHOULD/MAY, optional anchors, signature thresholds, quorum conditions, statuses, “does not prove the text had legal force” (1543), and historical legal/regulatory claims. Preserve these exactly in effect.

## Argument / question sequence

- Abstract: what the Stack provides, its six layers, release coverage and governance scope.
- I: how programmable institutions differ; what legal infrastructure is missing; why ledger distribution alone is insufficient; how modules, overrides, formats and hooks address it; why jurisdictional competition matters.
- II: what existing jurisdictions implement; how their approaches differ; which sources supply each module. Tables answer comparison questions and are substantive, not decorative symmetry.
- III–IV: what layers supply legal authority and operations; how the repository, invariants, modules, parameters, variants, overlays and lockfiles implement those layers.
- V: what binds corridor definitions and acceptance; how activation, receipts, checkpoints, fork resolution, watchers, settlement anchors and lifecycle transitions work.
- VI–VIII: how local law changes modules; how voting and delegation work; how independent experiments are compared, reviewed and adopted.
- IX–X: which formats are canonical; how legal modules map to Mass Protocol primitives and supervisory access.
- XIV–XIX: how assets maintain identity and state; how digests resolve; how lawpacks pin legal text and legal validity remains separate; how nodes delegate authority; how watcher accountability and operator tools work.
- XI–XIII: how conformance is tested; what deployment profiles include; the dated implementation roadmap.
- Appendices: source library, definitions and software release history.

The unusual XIV–XIX insertion before XI–XIII is inherited and tied to the contents and numbering. Preserve it in this prose-only refactor. The long technical lists are appropriate specification structure. No rearrangement is needed to manufacture narrative irregularity.

## Coverage

Full source read: complete. Diagnosis: complete before edit. Revision: complete (166 prose blocks, plus three authorized document-label changes). Full reread in order and changed-claim comparison: complete. Structural, metadata, link, payload and public-source checks: pass; exact results in EDITORIAL-CHECKS.json. Rendered desktop and narrow inspection: assigned to parent and not claimed here.

## Whole-argument and recurrence map before edits

Thesis: a complete, modular, version-controlled legal stack lets jurisdictions compose legal and regulatory frameworks, bind cross-border commitments, and support programmable institutions. Reader question: what must a jurisdiction adopt, and what evidence makes its rules and cross-border state verifiable?

Dependencies: the institution's executable rules and membership model explain the infrastructure gap; jurisdiction comparisons supply legal sources; architecture supplies authority and operational layers; module semantics supply reproducible assemblies; corridor credentials bind those assemblies to acceptance; receipt and evidence systems support ongoing operation; conformance and profiles make the design deployable. The later asset, artifact, lawpack, node, watcher and CLI sections extend prerequisites already introduced, then feed into conformance and deployment. Preserve this substantive order despite inherited section numbering.

Tensions: portable computational state remains tied to territorial law; deterministic text digests do not establish legal force; independent jurisdiction choices coexist with common interfaces; offline/local state requires later quorum and fork handling; transparent compliance must preserve private data. These tensions remain explicit, especially normative exclusions and legal-validity qualifications.

Returns and their jobs:

- Modularity: I.4 gives the design principle; II.6 identifies source jurisdictions; IV specifies interfaces, variants, overlays and lockfiles; VI supplies local legal content; VIII makes variation experimentally comparable; XII packages deployment choices. Preserve these returns, trim repeated announcements.
- Competition: I.5 argues that exit creates continuous accountability; VII.1 currently repeats the diagnosis almost verbatim, before VII.2–7.5 finally specify voice and voting. Revise the VII transition to move from the established competition argument into the three governance mechanisms. VIII then tests and propagates the choices, adding evidence rather than repeating the thesis.
- Asset portability: I.3 distinguishes ledger decentralization and includes the UAE–AIFC example; X maps legal modules to the five protocol primitives; XIV specifies identity, receipts, multi-jurisdiction evaluation and anchoring. X's repeated reconciliation paragraph should connect explicitly to those mappings; retain the enforcement/intersection claim and its legal conditions.
- Binding and verification: V defines credentials, receipts, checkpoints and finality; XIV reuses these for assets; XV makes every referenced commitment resolvable; XVI pins the underlying legal corpus; XVII delegates authority; XVIII assigns watcher consequences. These are cumulative specifications, not disposable repetition.
- Privacy: I.1.3 states the institutional benefit; III.F gives the observability layer; III.3 and X.3 state mandatory console constraints; VII.5 applies the idea to voting. Keep each distinct application and all constraints.
- Versions: I.4 introduces compatibility semantics; IV assigns module identifiers and locks; VIII defines adoption; appendices record software releases. Keep all version identifiers and historical release content.

Composition decision: retain the existing substantive section order and all technical lists; replace repeated setup with direct transitions. No extra narrative, invented experience, or present-day product framing is needed. Exact corresponding heading IDs may be restored for inherited TOC links under the parent's subsequent authorization.

## Acceptance record

The full original and revised work received independent review. The composition passed: later returns to competition, assets, evidence and legal corpora now add mechanisms and consequences. Reported semantic issues were repaired, including infrastructure versus execution, capability versus observed operation, authority versus regulator, the legal gap rather than legal infrastructure as obstacle, historical timing, scope qualifiers, automatic validation, natural versus controlled experiments, and assets representing real objects. The final focused review passed blocks 880, 884 and 926 and closed every reported semantic finding.

Final reviewed source SHA-256: `0239c03a1a975d14fe8a8ae29f4744e0a7cf57ac00ea1340352522dec7ef5721`.

All 1,728 blocks were retained. The final text contains 17,073 whitespace-delimited words versus 18,140 in the baseline; this is a result of individual editorial decisions, not a reduction target. All technical inventories, seven tables, CLI examples, formulas, quotations, normative keywords and substantive number sequences remain intact. The only number removals are the three document-version labels expressly authorized by the parent. The software version history, software-release descriptions, dates and status labels remain unchanged.

Navigation repair restored 191 missing named targets and replaced 64 placeholder hrefs with exact section/part targets. All 255 contents links match heading text; all 257 internal links resolve; no duplicate IDs. Repeated CLI titles were matched through their exact neighboring headings. The HTML element sequence and other attributes are unchanged. Head metadata, three scripts, one stylesheet block, three SVGs and seven tables are byte-identical to baseline. External destinations and valid local writing.html links are unchanged. Public-source path scan: zero hits. `git diff --check -- sez-stack.html`: exit 0.

Residual custody and integration obligations: parent must perform desktop/narrow rendered inspection and update only the correct feed entry. Two distinct feed entries share the same sez-stack.html ID, so an ID-only replacement would conflate separate works. No factual refresh or software validation is claimed. The inherited dated regulatory assertions and software chronology remain historical source claims. No deployment or publication occurred.

Handoff artifacts (all untracked): `sez-stack.patch`, `sez-stack-prose.diff`, `sez-stack-prose-review.txt`, `EDITORIAL-CHECKS.json`, this diagnosis/coverage record, and `RESUME-STATE.md`. Only `sez-stack.html` may be staged.
