# Review checklist

Before finalize, look at the contact sheet (`artiwright_render` without slides) and check:

1. **Story:** the headlines alone tell the story; the first slides give the answer. Findings
   have claim headlines; setup slides have plain names (the `writing` guide).
2. **Facts:** every number came from the user or a source you were given; units and periods are
   stated; totals add up (state them as finalize requirements). Announced, planned and released
   are told apart, and outside facts have their source in the notes.
3. **Copy:** read every line once. Cut vague, inflated and repeated wording, labels that only
   decorate, and anything about making the deck. Lint flags symbols between phrases, em dashes,
   eyebrows that repeat the title and totals that don't add up; the rest of the wording is yours.
4. **One idea per slide:** no slide needs two headlines; nothing is crowded.
5. **Readable:** no text under 14 px, contrast passes, nothing overflows or overlaps (lint).
6. **Consistent:** the same colors mean the same things on every slide; numbers use one format.
7. **Native:** charts are charts, tables are tables, never pictures of them.
8. **Finished:** no placeholder text, no "Chart Title", speaker notes where the slide needs words.
   No notes to yourself on slides ("verify", "TBD", "check this"): confirm it, cut it, or put the
   caveat in the speaker notes.
9. **Varied and full:** not every slide is bullets or a table, and slides that tell different kinds
   of story don't share one layout; each slide uses its space (lint's `layout/sparse` points at
   slides that do not).
10. **Accessible:** pictures and charts have `alt` text.

Clean lint does not mean the deck reads well: these checks are yours. Fix what you find in one
run, then `artiwright_lint` and fix every error; warnings you keep should be deliberate. Finalize with
requirements (slide count, which slides need native charts, table totals); it checks the real file.
