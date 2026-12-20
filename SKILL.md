---
name: scientific-writing
description: Standards and editorial workflow for Russian scientific prose — typography, citations, bibliography, argumentation, paper architecture, peer-review rebuttals, and presentations. Use this skill when writing, editing, reviewing, or structuring papers, dissertation chapters, literature reviews, abstracts, figure and table captions, responses to reviewers, or slide decks — even if the user only asks to check a paragraph, make the style scientific, tidy the reference list, format a table, or analyze a referee report. Trigger when editing mixes with formatting or citation questions. Not for code documentation, marketing copy, or English-language prose.
metadata:
  context-categories: |
    dissertation:
      title: "Диссертация: архитектура, элементы и ГОСТ"
      description: "Архитектура диссертации, обязательные элементы, оформление по ГОСТ, требования к публикациям и подписи рисунков"
      patterns:
        - references/dissertation-architecture.md
        - references/dissertation-elements.md
        - references/gost-dissertation.md
        - references/publication-requirements.md
        - references/publications-mapping.md
        - references/figure-captions.md
    autoreferat:
      title: "Автореферат: структура и вёрстка А5"
      description: "Структура общей характеристики, основного содержания и выводов автореферата, разворот и вёрстка А5"
      patterns:
        - references/autoref-general-characteristics.md
        - references/autoref-main-content.md
        - references/autoref-conclusions.md
        - references/autoreferat-center-spread.md
        - references/autoreferat-formatting.md
    defense-talk:
      title: "Доклад на защите"
      description: "Подготовка презентации и текста доклада на защите диссертации"
      patterns:
        - references/defense-presentation.md
    autoreferat-review:
      title: "Отзыв на автореферат"
      description: "Структура и формулировки отзыва на автореферат диссертации"
      patterns:
        - references/autoreferat-review.md
    peer-review:
      title: "Рецензии и ответы рецензентам"
      description: "Разбор замечаний рецензентов и подготовка аргументированных ответов"
      patterns:
        - references/peer-review-rebuttal.md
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
