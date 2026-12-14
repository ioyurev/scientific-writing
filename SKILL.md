---
name: scientific-writing
description: Standards and editorial workflow for Russian scientific prose — typography, citations, bibliography, argumentation, paper architecture, peer-review rebuttals, and presentations. Use this skill when writing, editing, reviewing, or structuring papers, dissertation chapters, literature reviews, abstracts, figure and table captions, responses to reviewers, or slide decks — even if the user only asks to check a paragraph, make the style scientific, tidy the reference list, format a table, or analyze a referee report. Trigger when editing mixes with formatting or citation questions. Not for code documentation, marketing copy, or English-language prose.
metadata:
  context-categories: |
    "Диссертация: архитектура, элементы и ГОСТ":
      - references/dissertation-architecture.md
      - references/dissertation-elements.md
      - references/gost-dissertation.md
      - references/publication-requirements.md
      - references/publications-mapping.md
      - references/figure-captions.md
    "Автореферат: структура и вёрстка А5":
      - references/autoref-general-characteristics.md
      - references/autoref-main-content.md
      - references/autoref-conclusions.md
      - references/autoreferat-center-spread.md
      - references/autoreferat-formatting.md
    "Доклад на защите":
      - references/defense-presentation.md
    "Отзыв на автореферат":
      - references/autoreferat-review.md
    "Рецензии и ответы рецензентам":
      - references/peer-review-rebuttal.md
    Код:
      description: "Data-driven OOXML-патчер .docx (scripts/docx_patch.py)"
      patterns:
        - scripts/**
    Тесты:
      description: "Автотесты OOXML-патчера .docx (tests/test_docx_patch.py)"
      patterns:
        - tests/**
    Конфиги и метаданные:
      description: "Конфигурация игнорирования Git скилла scientific-writing"
      patterns:
        - .gitignore
---

# Russian Scientific Writing and Editorial Standards

## Editorial Audit Workflow

1. **Facts & Verification:** Verify citations, numerical data, chemical formulas, and primary sources.
2. **Operational Clarity:** Ensure every sentence names concrete entities, parameters, conditions, and measurable observations. Eliminate passive and bloated constructions.
3. **Argument Progression:** Ensure clear logical transition between paragraphs; eliminate circular reasoning.
4. **Structural Coherence:** Consult the relevant section guide in `references/` for standard elements and genre conventions.

## Reference Documentation (Load on demand)

| Topic | Reference File | When to load |
|-------|----------------|--------------|
| Prose style & audit | `references/writing-style-ru.md` | Drafting/editing Russian prose, style audit |
| Formatting policy | `references/formatting-policy.md` | Bold/italic/lists rules, pseudo-headings |
| Bibliography policy | `references/bibliography-policy.md` | Citations, DOI checks, source attribution |
| Special citations | `references/bibliography-special-cases.md` | Patents, software, reusing own figures |
| Work architecture | `references/scientific-work-architecture.md` | Overall structure, proof chain, section links |
| Introduction | `references/scientific-work-introduction.md` | Relevance, goal, tasks, novelty, significance |
| Literature review | `references/scientific-work-literature-review.md` | Grouping sources, proving the research gap |
| Methods | `references/scientific-work-methods.md` | Metrology, reproducibility, model validation |
| Results & discussion | `references/scientific-work-results.md` | Presenting data, mechanisms, literature match |
| Conclusion | `references/scientific-work-conclusion.md` | Task outcomes, limitations, perspectives |
| Appendices | `references/scientific-work-appendices.md` | Supplementary series, self-contained captions |
| Scientific talk | `references/scientific-talk.md` | Slide decks, talk script, visual clarity |
| Dissertation architecture | `references/dissertation-architecture.md` | Dissertation rubrication, proof chain, links to defenses |
| Dissertation elements | `references/dissertation-elements.md` | Defense propositions, introduction rubrics, implementation acts |
| GOST dissertation | `references/gost-dissertation.md` | GOST R 7.0.11-2011 layout, headings, page numbering |
| Publication requirements | `references/publication-requirements.md` | VAK/Scopus requirements, patents, self-citation rules |
| Publications mapping | `references/publications-mapping.md` | Explicit mapping of results and defense propositions to papers |
| Figure captions | `references/figure-captions.md` | GOST figure captions structure, explications, domain specifics |
| Autoreferat general | `references/autoref-general-characteristics.md` | Autoreferat passport section compression and rubrics |
| Autoreferat main content | `references/autoref-main-content.md` | Chapter-by-chapter results summary in an autoreferat |
| Autoreferat conclusions | `references/autoref-conclusions.md` | Compressing dissertation conclusions for an autoreferat |
| Autoreferat center spread | `references/autoreferat-center-spread.md` | Placing key graphics and tables on the center spread (pp. 12–13) |
| Autoreferat A5 formatting | `references/autoreferat-formatting.md` | A5 booklet constraints, page multiples of 4, preflight checks |
| Defense presentation | `references/defense-presentation.md` | Defense slide map tied to propositions, oral attribution |
| Autoreferat review | `references/autoreferat-review.md` | Drafting or verifying a review on an autoreferat |
| Peer-review rebuttal | `references/peer-review-rebuttal.md` | Analyzing external reviews/critique and drafting point-by-point responses |

## Available scripts

- **`scripts/docx_patch.py`** — Deterministic data-driven OOXML patcher, style normalizer, and read-only inspector (`--inspect`, reporting `word/styles.xml`, `pPr`/`rPr` signature summaries, and superscript vs inline citation diagnostics) for `.docx` manuscripts: exact-anchor `replace` (`_base_rpr` deterministically strips inherited bold/italic/color/highlight so inline formatting is controlled strictly by `<b>`/`<i>`/`<hl:color>...</hl>`/`_{...}`/`^{...}` in `markup`), `replace_substring` (across transparent `<w:proofErr/>` markers without touching `<m:oMath>` / `<w:object>` / `<w:drawing>`, with explicit `clear_vert_align`, `set_bold`, `set_italic` flags), `comment_only`, `format_only` and per-edit `p_format` (explicit paragraph style, `clear_direct_ppr`, `clear_num_pr`, `keep_next`, alignment, indentation, spacing, and run bold/italic/size overrides), `delete` (with opt-in `allow_protected_delete: true`), `insert_after`, `insert_table_after`, `replace_with_table`, `replace_media` (dual PNG + `<asvg:svgBlip>` SVG replacement with aspect-ratio scaling), and structural `style_normalization` (`styles.xml` `docDefaults`/`Normal`, updating or creating custom paragraph styles via `style_overrides`, `clear_direct_color`, `clear_direct_highlight`, `use_style_inheritance`, body/table font and spacing). Before authoring patch manifests (especially `replace_substring`), run `--inspect` across all target `.docx` files upfront and verify each paragraph's `segments(...)` list to avoid `<w:fldChar>` field splits and duplicate short-substring collisions. Run `uv run --script scripts/docx_patch.py --help` for CLI flags and exit codes. Operational gotchas: (1) multiple `insert_after` edits targeting the same anchor insert immediately after the anchor in LIFO order, so list them bottom-to-top to preserve forward order; (2) when using `replace_substring` in paragraphs containing `oMath` and chemical formulas with `vertAlign`, replace only plain-text spans between formulas so subscripts/superscripts are not flattened; (3) run unit tests with `uv run --no-sync --with lxml pytest .agents/skills/scientific-writing/tests/test_docx_patch.py -q`.
