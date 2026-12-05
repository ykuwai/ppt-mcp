---
name: deck-storytelling
description: "Turn a brief, notes or a document into a presentation storyline before any slide is built: audience and goal, the answer first (pyramid principle), a headline-only outline (ghost deck) for approval, slide-count heuristics, an executive summary, and speaker notes written with ppt_set_slide_notes. Use at the start of any new deck or a major rework, when the user gives material and asks for slides, or when a deck feels like a list of facts rather than an argument. Then build with the slide-design and ppt-mcp-workflow skills."
---

# Deck storytelling

Decide what the deck argues before deciding what it looks like. A beautiful
slide that argues nothing is still a bad slide. Do this in chat first; it costs
no PowerPoint calls and saves rebuilding.

## 1. Pin down the brief (ask if missing, otherwise state your assumption)

| Question | Why it matters |
|---|---|
| Who is in the room, and what do they already know? | Sets jargon, depth, how much background |
| What should they decide or do afterwards? | The closing slide and the whole argument point here |
| Presented live, or read alone (sent as a file)? | Live: sparse slides + notes. Read: fuller sentences on the slide |
| How long? | Slide count (section 4) |
| Constraints: template, language, brand, confidentiality? | Fonts, colours, layouts |

Write the goal as one sentence: 「経営会議で、物流拠点集約(B案)の承認を得る」.

## 2. Answer first: the pyramid

1. **Governing thought**: the one-sentence answer to the audience's question.
   「B案で物流コストを3年で20%削減できるため、12月に承認してほしい」
2. **Three (2–4) key reasons** that together prove it, mutually exclusive and
   collectively exhaustive (MECE): each a sentence, not a topic.
3. **Evidence** under each reason: data, examples, comparisons. One slide per
   piece of evidence that deserves its own headline.

Order reasons by what the audience must believe first (often: the problem is
real → the option works → the risk is manageable → the cost is justified).

For a situation the audience does not yet see, open with SCQ:
**Situation** (agreed facts) → **Complication** (what changed / what hurts) →
**Question** (what should we do?) → then the answer.

## 3. Ghost deck: headlines before slides

Write the outline as a numbered list of slide headlines, each an assertion,
plus the pattern you intend and the evidence it needs. Show it to the user and
get agreement before building.

```
1. [title]   物流拠点集約で、3年で物流コストを20%削減する
2. [summary] 結論：B案を12月に承認いただきたい(3つの理由)
3. [chart]   物流コストは売上の伸びを上回って増え続けている
4. [chart]   増加分の6割は拠点間の横持ち輸送が占める
5. [section] 打ち手：2拠点への集約
6. [compare] B案はA案より初期費用が1,400万円少なく、4か月早く稼働する
7. [kpi]     集約後はリードタイム−35%、在庫回転1.4倍を見込む
8. [process] 移行は3段階で、出荷を止めずに進められる
9. [table]   主なリスクは3つで、いずれも対策がある
10. [close]  12月20日までにB案の承認をお願いします
```

Test the outline before building:

- Read only the headlines: is the argument complete and in a logical order?
- Does each headline follow from the previous one ("so what?" / "why?")?
- Could any two slides merge? Does any headline hide two messages?
- Is every claim backed by a slide or a note with its evidence?

The patterns in brackets map to the slide-design skill's layout patterns.

## 4. How many slides

| Setting | Rule of thumb |
|---|---|
| Live talk | ~1 content slide per 1.5–2 minutes (20 min ≈ 10–13 slides) |
| Executive decision meeting | 5–10 main slides + appendix; summary on slide 2 |
| Pre-read document deck | Denser slides allowed (full-sentence bullets), still one message each |
| Lightning talk (5 min) | 5–8 slides, mostly big numbers and images |

Push detail into an appendix section (`ppt_add_section`, name it 「Appendix」 /
「参考資料」) rather than into the main flow.

## 5. Executive summary slide

- Slide 2 for any decision deck. It states the answer and the 3 reasons, each
  with its key number, in the order of the deck.
- Built from the outline: the governing thought as the title, the reasons as
  the three rows (slide-design pattern "Executive summary").
- If the audience read only this slide, they would know what you want and why.

## 6. Build order with ppt-mcp

1. Agree on the ghost deck (above).
2. Create or open the deck, set fonts and theme (ppt-mcp-workflow skill).
3. Add all slides with the right layouts in one call: `ppt_add_slide` with
   `count` (then `ppt_set_slide_layout` where a slide needs another
   layout), or
   one `ppt_add_slide` per slide inside one `ppt_run_steps`.
4. Put every headline into its title placeholder first
   (`ppt_set_placeholder_text`), and give each title the same size and
   weight (`ppt_format_text`, 40 pt, bold). Steps 3–4 are the one place where a single
   `ppt_run_steps` may cover the whole deck: a skeleton of slides and titles
   only. Run `ppt_get_all_text`: the `#` lines are your
   storyline, now in the file, and the deck-wide `ppt_check_layout` catches
   missing or duplicate titles early.
5. Build each slide's body, one slide at a time (slide-design patterns).
6. Write speaker notes (section 7).
7. Review: the slide-design review checklist.

## 7. Speaker notes

Write notes with `ppt_set_slide_notes` (`slide_index`, `notes_text`); read them
back with `ppt_get_slide_notes`.

- Live talks: what to **say**, not what is on the slide. 3–6 short lines:
  the point, the evidence to mention, the transition to the next slide.
- Pre-read decks: the sources, definitions and caveats that would clutter the
  slide.
- Format with `\n` between paragraphs. Notes formatting affects printed notes
  and PDF only.

```json
{"tool": "ppt_set_slide_notes", "params": {"slide_index": 4, "notes_text": "要点：増加分の6割は横持ち輸送。\n根拠：2025年度実績、拠点間輸送 4.2億円。\n補足：燃料費の影響は除外済み。\nつなぎ：だから拠点そのものを減らす、が次の話。"}}
```

## 8. Common story failures

| Symptom | Fix |
|---|---|
| Titles are topics (「現状」「課題」「施策」) | Rewrite each as the conclusion of that slide |
| The answer appears on slide 12 | Move it to slide 2; the rest is support |
| Every slide has the same weight | Use section dividers, big-number slides and a clear climax |
| Data without a "so what" | Add the takeaway as the headline; move the data to the body |
| Ends with 「ご清聴ありがとうございました」 | End with the ask: decision, owner, date |

More outline skeletons (proposal, project report, analysis, training) are in
[outline-templates](references/outline-templates.md).
