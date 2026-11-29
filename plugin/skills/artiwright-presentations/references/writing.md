# Writing guide

People read a slide in a few seconds, often without the presenter. Write so that someone who sees
only the slide gets the point, the figure and what it is compared with. Read every headline, label
and line of copy before you finalize, and fix the ones below.

## Headlines

A slide that reports a finding gets a sentence with the claim and, where there is one, the figure.
A slide that sets something up (agenda, method, process, team, assumptions) gets a plain name for
what it shows. Don't force an insight onto a slide that only explains something.

| Weak | Better | Why |
|---|---|---|
| Revenue overview (over a chart of a fall) | Revenue fell 6% in Q3 as two renewals slipped | States what the chart shows |
| Unlocking growth in EMEA | EMEA grew 31%, the fastest of our regions | A slogan becomes a fact |
| Let's look at churn | Churn by customer segment | Drops the presenter's narration |
| From pilot to production | Rollout plan | Names the subject instead of a journey |
| Two questions about pricing | Price level and discount policy | Names the two subjects |
| Key takeaways | Decisions needed by 15 November | Says what the slide is for |
| Rethink your onboarding (on a findings slide) | Customers who skip onboarding churn twice as often | A finding, not an order |

- Short headlines need no full stop; a long sentence can keep one.
- Keep a good headline the user or the template gave you.

## Body copy

**Say the specific thing.** Vague praise and abstractions leave the reader to guess.

| Weak | Better |
|---|---|
| Strong momentum across the business | New ARR rose 18% and churn fell to 3.1% |
| A significant increase in usage | Weekly active users rose 40% |
| Broad adoption across teams | 14 of 17 teams use it weekly |

**Use ordinary words.** Inflated or coined phrases sound polished and say little.

| Weak | Better |
|---|---|
| Leverage cross-functional synergies to drive outcomes | Merge the two support teams to answer tickets faster |
| A value-led reset of the go-to-market motion | Lower prices and a smaller sales team |
| Utilize, facilitate, robust, seamless, next-generation | Use, help, reliable (or cut the word) |
| Churned cohort | Customers who left |

**Make comparisons complete.** Every change needs its baseline and period.

| Weak | Better |
|---|---|
| Costs up 12% | Costs up 12% on Q3 last year |
| 79% recovered | Ridership is at 79% of its 2019 level |
| Best quarter yet | Highest quarterly revenue since the 2023 launch |

**Claim only what the evidence shows.** A correlation is not a cause; a target is not a plan.

| Weak | Better |
|---|---|
| Onboarding drives retention | Customers who finish onboarding renew more often (82% vs 61%) |
| We will reach $13M in Q4 | The Q4 target is $13M; the pipeline covers $11.2M of it |

**Cut what adds nothing:** a subtitle that repeats the headline, a label that names the obvious
("Chart: revenue by quarter" under that chart), filler words ("truly", "key", "critical"), and any
remark about making the deck ("This slide summarizes", "Data verified", "As requested").

## Facts, status and numbers

- **Status:** write what the source supports. Announced, in preview, released to some users and
  generally available are different things; so are proposed, approved and done.
- **Dates:** date anything that changes ("as of 31 October 2026"), and give the period for every
  figure.
- **Actuals, forecasts and targets:** label which is which.
- **One format per deck:** the same units, scale and decimals in titles, text, tables and chart
  axes ($1.85M everywhere, not $1,850,000 on one slide and 1.9M on the next).
- **Only the precision the point needs:** 8.7%, not 8.70%; a round target as $13M, not $13.00M;
  axis labels without trailing zeros ($10M, not $10.00M). Three significant digits are enough on a
  slide: $46.0B, not $45.984B (the exact figure goes in the notes).
- **Signs:** "down 4%", not "-4% growth". An increase is not always good news (costs, churn).
- **Caveats:** keep the ones that change the conclusion on the slide; put the rest in the notes.

## Sources

- Put the source of each outside fact in the slide's speaker notes: publisher, title, date and
  link. Show it on the slide (a short note) when the audience needs to see it.
- Cite only what you read. When sources disagree on something that matters, say so.
- Credit pictures in the notes. Don't present a generated picture as a photo of a real event.

## Style, with judgment

- **Active voice** when the actor matters ("Finance approved the budget"); passive is fine when it
  doesn't.
- **No em dashes between clauses.** "Jobs fell 38% in April — then recovered" reads as written by
  a machine; make it two sentences, or use a comma or a colon. Lint flags them (`copy/punctuation`).
- **Sentences over symbol chains.** "Plan → Build → Launch" or "Speed | Scale | Trust" is a
  `ProcessSteps` slide or a sentence, not a line of arrows, bars or dots.
- **Patterns that sound written by a machine:** "It's not X, it's Y", lists of three chosen for
  rhythm rather than content, and stacks of hyphenated compounds ("best-in-class AI-first
  platform"). Say the point directly; list items only when each one matters.
- **Labels** say what is in the box, in the reader's words.
