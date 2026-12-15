# IFRS 18 Transition: Saher Distributors Limited

Graded Assignment 1 for **ICAP · Agentic AI for Business**. This repository holds three linked pieces of work on the move from IAS 1 to **IFRS 18 *Presentation and Disclosure in Financial Statements***, prepared with Claude using the Panaversity AI Method and reviewed independently with ChatGPT.

> Saher Distributors Limited is a **fictional** company. All company figures come from the assignment facts or are labelled as illustrative. No real client or personal data is used.

## Deliverables

| # | Output | Reader | Final files |
| --- | --- | --- | --- |
| 1 | **Paper**: what IFRS 18 changes and what it means for Saher | Chief Financial Officer | [`paper/ifrs18-paper.md`](paper/ifrs18-paper.md) · [`paper/ifrs18-paper.docx`](paper/ifrs18-paper.docx) |
| 2 | **Manual**: step-by-step transition guide | Finance team | [`manual/ifrs18-manual.md`](manual/ifrs18-manual.md) · [`manual/ifrs18-manual.docx`](manual/ifrs18-manual.docx) |
| 3 | **Deck**: audit committee briefing (16 slides) | Audit committee | [`deck/ifrs18-audit-committee.pptx`](deck/ifrs18-audit-committee.pptx) |

The outputs were produced in that order; the manual agrees with the final paper, and the deck is built from both. The paper and manual were drafted and improved in Markdown, then converted to Word when final. Their commit history shows each round of improvement.

## Repository navigation

| Folder / file | Contents |
| --- | --- |
| `paper/` | Final paper (.md and .docx) and `could-not-verify.md`, the items that could not be checked against a source |
| `manual/` | Final manual (.md and .docx) and `manual-brief.txt`, the four-part brief for the manual |
| `deck/` | Final deck `ifrs18-audit-committee.pptx`; `ifrs18-audit-committee-deck.pptx` (earlier 17-slide version, superseded); `build-deck.js`, the script that generates the deck |
| `briefs/` | `deck-brief.md`, the four-part brief for the deck |
| `reviews/` | Independent ChatGPT reviews of the paper (`Chat-GPT-Review.txt`) and the manual (`Chat-GPT-Manual-Review.txt`) |
| `sources/` | Saher's case facts and the list of sources used |
| `.gitignore` | Keeps the local `_private/` folder of source PDFs out of this public repository |

## How the work was done

1. **Four-part brief** for each output (outcome, context, format, constraints), with pass-or-fail checks and graded areas, given before drafting.
2. **Graded rounds**: Claude graded each draft out of 10 against the brief, with evidence; the draft was improved and graded again.
3. **Independent review** of the paper and manual by ChatGPT, without Claude's grades; each finding was accepted or rejected with reasons.
4. **Final grades** after the review, with any remaining gaps recorded.
5. **Commit after each round**, so the history shows the work improving from first draft to final.

## Principal sources

- IASB, *IFRS 18 Presentation and Disclosure in Financial Statements* (April 2024), including its amendments to IAS 7.
- SECP, S.R.O. 2444(I)/2025, adoption of IFRS 18 and IFRS 19 in Pakistan.
- ICAP, *Reports of the Boards 2025*, pp. 162–163.

Full reference lists are at the end of the paper and the manual; the deck carries a source line on each slide.
