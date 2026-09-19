# Rewrite brief — review-article voice (paper32, 2026-09-19)

## Why this rewrite

The author (sole author, will read the Korean) rejected the current draft: **"it reads like a report, not a review article."** Specific complaints:
1. The abstract reads like a report summary: it lists the registry URL, database names and procedural steps instead of what was found and what it means.
2. Section titles carried labels such as "(RQ1)".
3. The Introduction was chopped into six short subsections; published reviews in the target journal write one continuous Introduction.
4. The whole text enumerates procedures and numbers instead of synthesising a literature.

The target journal is *Landscape and Urban Planning* (review article, hard limit 10,000 words including references and tables). Four published reviews from that journal are the style reference. Their body text is in
`C:\Users\wh850\AppData\Local\Temp\claude\C--Users-wh850-Research\d5046229-b7cb-4599-9405-2e2cad66681d\scratchpad\ref_style\ref1…ref4.txt`.
**Read the sections of at least two of them that correspond to your assignment before you write** (abstract/introduction/conclusion, or methods/results, or discussion). Use them only to calibrate voice, structure and proportions. Never copy their phrases.

## What "review-article voice" means here

- **The literature is the subject of the sentences, not this project.** Prefer "Field experiments in Chinese parks found that groups talked more under birdsong than under traffic noise [47]" over "The social interaction cluster was computed from 4 effects". Procedural sentences belong in Methods only, and even there they are compact.
- **Synthesis before inventory.** A paragraph makes one point about the literature, supports it with one or two concrete studies (setting, design, what was found, citation), and closes with what that means. Do not list every number. Numbers that a table already gives are not repeated; the prose keeps only the figures a reader must remember (113 studies; the four pooled estimates with their intervals; 76%; 42%, 12%, 35%; the MMAT split; the lever distribution).
- **An argument that moves.** Use real connectives between sentences and paragraphs (however, by contrast, a similar pattern, one explanation is, this matters for planners because). Vary sentence length. No bullet-like strings of clauses joined by semicolons.
- **No project vocabulary outside Methods**: avoid "corpus" (say "the included studies" or "the literature reviewed"), "records", "units", "must", "sensitivity-only", "re-screening", "deviation", "pipeline". Define "study–domain pair" once in Methods and use it sparingly afterwards ("pairs").
- **No research-question labels.** The aims are stated in prose at the end of the Introduction. No "RQ1" anywhere, no section title with a label in parentheses, no Discussion organised as "answer to RQ1…RQ4".
- **Limitations as three themed paragraphs** (the evidence base; how the review was conducted; the quantitative synthesis), written as reasoning, not as a checklist of nineteen clauses. Every limitation that matters stays, but grouped and explained.
- **Hedging stays exactly as strong as it is now.** Associations are associations. The sound–behaviour correlation cluster is exploratory. Planning statements are evidence-informed design hypotheses to be monitored, not standards. The social-interaction result cannot be attributed to natural sound or to noise removal alone. Walking-speed evidence rests on studies rated low on the MMAT and largely on headphone-delivered audio.
- **Still banned** (the author screens for AI tone): em dashes; aphoristic one-line conclusions; rhetorical questions; "Notably", "Importantly", "crucial", "delve", "underscore", "pivotal", "shed light", "pave the way", "landscape of"; "not A but B" as a rhetorical device; symmetrical sentence pairs; triads for rhythm; bold or italic emphasis; first-person plural ("we", "our" — this is a single-author paper: use "this review", "the present review", or the passive).
- British spelling. Vancouver numeric citations in square brackets, e.g. `[14]`, `[17,33]`.
- The only mention of AI in the manuscript is the fixed first sentence of "Study selection" in Methods: "Screening and data extraction were performed by a single reviewer who verified AI-assisted outputs in full." Do not add any other.

## Abstract (author's instruction: rewrite completely)

Model: the abstracts of ref1–ref4. One paragraph, **220–245 words**. Flow: why sound matters for how public space is used (1–2 sentences) → the gap (perception is studied, behaviour is not synthesised; activity also shapes the soundscape) → aim → what was done in one sentence (a systematic review with meta-analysis of 113 studies, covering both directions; no database names, no registry URL, no funding statement, no tool acronyms beyond what a planner needs) → what was found, in plain language with a few key figures (most studies report associations in the expected direction, 76%, but a tally is not an effect size; among the clusters that contrast acoustic conditions only social interaction shows a pooled effect distinguishable from zero, g = +0.68, and it depends on single studies; the walking-speed evidence is weak; 42% of the evidence runs from activity to the soundscape; sensing methods add to rather than replace surveys and observation) → what it means for planning (none of ten planning actions is supported strongly enough to be a design standard; four are moderately supported; controlling mechanical and maintenance noise where social interaction is intended is the most defensible; treat the rest as hypotheses to be monitored). Plain `g`, no italics, no citations.

## Introduction (author's instruction: no subsections, longer, like the references)

One continuous section under `## 1. Introduction`, **8–9 paragraphs, 1,000–1,100 words**. Funnel: (1) public space is planned visually and acoustically regulated by noise limits, yet whether people stay, talk or pass through is what planners care about (Whyte, Gehl tradition) → (2) soundscape research reframed sound as perceived in context (ISO 12913), and measures perception → (3) observable behaviour: definition, why perception findings do not by themselves establish behavioural effects, the few field experiments → (4) new ways of measuring behaviour (GPS, video, sensing) → (5) the reverse direction: activity and occupancy produce sound and change appraisal; why this matters for programming and layout → (6) what previous reviews covered and did not cover (keep every citation of a previous review) → (7) aim and scope of this review stated in prose: the four questions folded into one or two sentences with "(i)…(iv)" or as a flowing sentence, and whom the review informs. No bold labels, no list.
Material: the archived full version has the richer narrative (Whyte and Gehl detail, ISO definition, examples); the current short version has the valid citation numbers.

## New structure (use these heading lines exactly)

```
## Abstract
## 1. Introduction                         (paragraphs directly, no subsections)
## 2. Methods
### 2.1 Protocol and registration          (registration + a compact paragraph on deviations that affect interpretation; full record on OSF)
### 2.2 Eligibility criteria
### 2.3 Search strategy
### 2.4 Study selection                    (first sentence fixed, see above; includes the 10% re-screening procedure)
### 2.5 Data extraction and quality appraisal
### 2.6 Data synthesis                     (direction tally; effect sizes; random-effects model; robustness analyses)
### 2.7 Planning levers and evidence strength
## 3. Results
### 3.1 Study selection                    (Fig. 1)
### 3.2 Characteristics and quality of the included studies      (Table 1, Fig. 2a–b, Fig. 3, 3b)
### 3.3 Direction of the reported associations
### 3.4 Pooled effects in four behavioural clusters              (Table 2, Fig. 4, Table 3; main estimates and what makes them fragile)
### 3.5 Activity and occupancy as sources of the soundscape      (Fig. 5a)
### 3.6 Measurement of behaviour and gaps in the evidence        (Fig. 2c, Fig. 5b)
### 3.7 Planning levers supported by the evidence                (Table 4)
## 4. Discussion
### 4.1 Sound and observable behaviour: what the evidence shows  (main findings woven with previous reviews and interpretation of the clusters)
### 4.2 A reciprocal evidence framework                          (Fig. 6)
### 4.3 Implications for planning and design
### 4.4 Measuring behaviour in soundscape research
### 4.5 Limitations
### 4.6 Directions for future research
## 5. Conclusions
```
Cross-references in your text must use these new numbers ("Section 3.4", Korean "3.4절"). Figures and tables keep their numbers: Fig. 1 PRISMA; Fig. 2 (a) country, (b) year and direction, (c) measurement method; Fig. 3 (a, b) MMAT; Fig. 4 forest plots; Fig. 5 (a) direction by domain, (b) evidence map; Fig. 6 framework; Tables 1–4. Supplementary Table S1 = search strategies; Supplementary Table S2 = characteristics and references of the 113 included studies. Nothing else is supplementary; everything else is "available in the OSF project".

## Word budgets (English; hard limit for the whole paper, so do not exceed your section totals)

Abstract 220–245 · Introduction 1,000–1,100 · Methods 1,250 total (2.1 170, 2.2 150, 2.3 130, 2.4 170, 2.5 170, 2.6 340, 2.7 120) · Results 1,650 total (3.1 190, 3.2 250, 3.3 210, 3.4 520, 3.5 160, 3.6 170, 3.7 150) · Discussion 1,800 total (4.1 560, 4.2 190, 4.3 380, 4.4 140, 4.5 360, 4.6 170) · Conclusions 190–210.

## Facts, numbers and citations

- **Do not change any fact or number.** Every number you use must appear in the current manuscript (`Manuscript_EN.md` / `Manuscript_KO.md`) or its tables; when the archived full version and the current version differ, the current version is right.
- **Citations: use only the numbers of the current reference list** (57 entries, in `Manuscript_EN.md` under `## References`). A citation must support the sentence it is attached to, exactly as in the current or full version (the full version uses an older numbering: map by author and title via its own reference list, then find the same work in the current list; if a work is not in the current list, do not cite it and do not make the claim depend on it). Every one of the 57 references must still be cited at least once somewhere in the paper, so keep the citations of your sections unless the sentence truly goes.
- PRISMA content that must survive in Methods/Results: eligibility criteria incl. the reverse-direction criterion and English peer-reviewed journal articles; databases (Web of Science, Scopus, PubMed), search date 2 August 2026, three concept blocks, citation searching of 84 seed studies (413 backward, 1,660 forward), supplementary OpenAlex index; selection process with the fixed AI sentence, the over-inclusive rule, the automated title filter, the 10% re-screening (132 of 1,316, blinded, κ and PABAK); data items and study–domain coding; MMAT 2018 rating rule; effect measures (Hedges' *g*, Chinn conversion, Fisher's *z*), one effect per study, REML with Hartung–Knapp, τ², *I*², prediction interval, exploratory label for *k* < 5, robustness analyses (Table 3), publication bias rule *k* ≥ 10, software; planning-evidence-strength rule; deviations that affect interpretation; flow numbers of both routes and the re-screening result; MMAT ratings 25/45/43; all four pooled estimates with CI, *p*, *I*² and PI; the robustness findings that change interpretation; direction shares; lever distribution; limitations; registration, funding, data availability.
- Italic statistic markers stay as in the current text: `*g*`, `*r*`, `*k*`, `*p*`, `*I*²`, `*Q*`, `*z*`, τ².

## Output

Write `_claude/rewrite/rw_<k>.json`: a list of `{"section": "<heading line exactly as above>", "paras": [{"ko": "...", "en": "..."}]}` in manuscript order. Draft the English first, as native academic prose; then write the Korean paragraph as its faithful counterpart, sentence for sentence, in natural academic Korean (plain declarative sentences ending in "~했다/~이다", "본 리뷰", no "A가 아니라 B" device, no aphorisms, no rhetorical questions, no bold, no long dashes, no ordinal lists such as 첫째·둘째). Numbers and citation tokens must be identical in the ko and en of each paragraph.

Self-check in Python before finishing: word counts per section within budget; per paragraph the same multiset of numbers and citation tokens in ko and en (Korean month numbers, and English "zero"/number words below ten, are the only tolerated differences); no Hangul in en; no "—"; no "we"/"our"/"RQ"; no "Appendix"; no "Supplementary Material S"; every citation number ≤ 57.
