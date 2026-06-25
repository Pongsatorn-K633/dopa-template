# Thai / bilingual style guide — Dopamichi plans

How to write the Thai (and English) text fields when authoring or editing a plan.
This complements `columns.md` (which defines *what* each column means); this file
defines *how the Thai/English wording should read*. Applies to all bilingual
fields: `name{en,th}`, `description{en,th}`, `notes{en,th}`, `remark{en,th}`, and
the day theme `name{en,th}`.

## English-first workflow

The admin can fill the source in **English only**. During `/create-plan`, Claude
generates the Thai from the English — translating the prose and aligning EN ↔ TH
1:1 (they must say the same thing). The admin does **not** need to write Thai.

Faithfulness still rules (see `SKILL.md` Step 5): translate what the English
says; never add hours/prices/claims that aren't in the source. If a fact isn't
confirmed, the field stays `null` and goes in the research gaps — translating
does not mean inventing.

## Rule 1 — Romanize ALL proper place / venue names (don't transliterate)

Keep every **proper noun** — place, city, station, district, region, and the
venue's own name — in **Latin script** in *both* languages, *everywhere*,
including inside flowing Thai sentences. Do **not** spell them out in Thai
script.

- ✅ `เดินเล่นยามค่ำใน Matsumoto` ❌ `เดินเล่นยามค่ำในมัตสึโมโตะ`
- ✅ `รถไฟจาก Shinjuku ไป Ikebukuro` ❌ `รถไฟจากชินจูกุไปอิเคะบุคุโระ`
- ✅ `ท่องราตรีที่ Kabukicho` ❌ `ท่องราตรีที่คาบุกิโจ`

This is a **general** rule — detect *all* names, not just the obvious one:
Matsumoto, Tokyo, Narita, Ikebukuro, Shinjuku, Kabukicho, Omoide, Kamikochi,
Ogizawa, Hotel Iidaya, Firework Bar Matsuri, etc. Put a **space** on each side of
the embedded Latin token.

**Why:** users match names against Google Maps and on-site signage (Latin), the
Maps API `displayName` is Latin, and Thai transliteration has no canonical
spelling, so it drifts. (Matches `columns.md` col K, extended here to prose.)

Translate only the **generic / action words** around the name — "Night Walk",
"Drive to", "Train from … to …", "Check-in", "Back to accommodation".

## Rule 2 — Keep naturalized Thai words in Thai

Do **not** romanize words that are genuinely Thai or fully naturalized loanwords:

- Country / common geography that has a real Thai word: **ญี่ปุ่น** (Japan).
- Food & culture loanwords that read naturally in Thai: **อิซากายะ, ราเมง, โซบะ,
  ยากิโทริ, ซันโซคุยากิ, โทจิโซบะ, โยโกโจ, อุนางิ, มิโซะ, คุระ**.

The line: a *proper name of a specific place/venue* → Latin (Rule 1); a *common
noun / dish / category* → natural Thai.

## Rule 3 — Keep it tight (cut filler) in both languages

Descriptions should be concise and natural. Trim padding in EN and TH alike.

- EN: drop "perfected for", "long-established …", piled-on adjectives, "we gonna".
- TH: drop "แบบ…", "เรียงรายด้วย", redundant classifiers and adjectives.
- Aim for one or two clean sentences that state what the place is known for.

## Quick checklist before saving

1. Every proper place/venue name is in Latin in both EN and TH (Rule 1).
2. ญี่ปุ่น and food/culture loanwords are still Thai (Rule 2).
3. Spaces around each embedded Latin token; no space before Thai/EN punctuation.
4. EN and TH say the same thing; no invented facts; unknowns left `null`.
5. No filler — both languages read tight (Rule 3).
