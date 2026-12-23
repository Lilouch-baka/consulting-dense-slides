---
name: consulting-storyline-decks
description: Use for EVERY request to create, condense, summarise or improve a PowerPoint deck or slide, to turn any report, model or project file into slides, or to make slides that match a team's existing deck or company template. Works as a financial analyst first, agrees a pyramid-principle storyline with the user, then builds a few full, readable, consulting-style slides with a bundled Python library of pages, styles and icons.
---

# Consulting storyline decks

Turn any project into a few condensed slides. Each slide makes one point completely, so that a reader who sees only that slide understands it. Together, the slides read as one smooth story.

Work in five stages. **Stop at the end of stages 1 and 3 and wait for the user.** Never build before the story is approved.

## Stage 1. Ask
Ask in one short message, and only for what the user has not said:
1. **What is the maximum number of slides?** Always ask this if no number was given. Suggest 5.
2. Who reads it, and what should they decide?
3. Is there a deck or template that the slides must match? If not: which colour palette and style? Default: `navy`, style `board`.

If the user attached two files, ask which one is the **content** and which one is the **look**, unless it is clear. Never take numbers from the look file.

## Stage 2. Read as a financial analyst
Read the whole file: text, tables, charts, notes, hidden sheets and pictures. `scripts/read_file.py` prints all text with its location. Then work out:
- **Result:** what are the main numbers, with unit, period and scenario?
- **Change:** how did they move over time, against budget, target or peers?
- **Cause:** which 2 or 3 drivers explain most of the change?
- **Meaning:** margin, return, payback, funding gap, risk: whichever the decision needs.
- **Trust:** do totals add up? Do two pages disagree? Which numbers are missing?

Keep a fact base: number, meaning, source page or cell. Calculate only from these facts and show the calculation. Never invent a number: write `[NEEDED]`. Never mix scenarios, units or periods in one comparison.

### If the slides must match another deck
Run `python scripts/style_match.py reference.pptx`. It prints the colours, font, title size, layout, repeated elements and the way the team writes. Then:
- Build with `Deck(template="reference.pptx", ...)`. The slides are made inside a copy of that file, so they get its real master, logo, fonts, colours, title position and page number. Add `keep=True` to put the new slides after the existing ones in one file.
- Write like the team: the same units and number format (QR or QAR, m or million), the same terms, similar title length, the same way of naming sources.
- Take from the reference **the look and the language, not the layout**. Choose the visual from the library, by what the data must show. Aim for slides that are easier to read than the reference but clearly belong to it.
- Tell the user in one line what you matched. If a colour has the wrong role, correct it: `palette=dict(accent="...", gold="...")`.
- The script prints a `Notice` for each fixed text from the reference, such as an old date or "Draft". Show these to the user and ask if they are still right.

## Stage 3. Write the story and get approval
Use the pyramid principle: the answer first, then the reasons, then the evidence.
- Write the **main message** of the whole deck in one sentence.
- Divide the story into exactly the agreed number of parts. Parts must not overlap, and nothing important may be missing.
- Order the parts so that each slide **answers one question and raises the next one**. A typical order for 5: problem, cause, options, value, plan. Choose the order that fits this project.

Show the user:
1. The main message.
2. The key numbers (at most 10) with their sources, and any conflict or gap you found.
3. This table:

| Slide | Question it answers | Title: the conclusion with its key number | Evidence (3 to 5 facts) | Page idea | So what |
|---|---|---|---|---|---|

4. What you left out, and why.

Then ask: **"Which part should I change, add or make stronger? Or is the story approved?"** Update the story and show it again until the user approves.

Test before showing it: read only the titles, in order. They must tell the full story alone.

## Stage 4. Build
Run `python scripts/consulting_deck.py`: it prints how to call every visual form, and the icons. Read the pages closest to your need in `demo_story.py` (demo), `page_library.py` (lib 1) and `page_library_2.py` (lib 2). Write a short Python file that imports `Deck`. Do not change the library.

Choose each page by what the reader must understand:

### The 36 page types

| The slide must show | Main forms | Worked page |
|---|---|---|
| **Answer and choice** |  |  |
| The whole message on one page | `summary` | lib 2: executive_summary |
| Options with the same facts for each | `cards` | lib 2: scenario_cards |
| One question, 2 to 4 answers, then a test | `fork` + `matrix` | demo 3 |
| How much to do, at what price | `coverage` + `ruler` | lib 1: choice_and_price |
| Today against proposed | `versus` + `kpis` | lib 1: before_after |
| **Cause and analysis** |  |  |
| Why a total changed | `bridge` + `kpis` | demo 1 |
| Where the problem sits | `table` + `quadrant` | demo 2 |
| What a cost or result is made of | `tree` + `bars` | lib 1: cost_drivers |
| Which reasons were tested | `issues` | lib 2: question_tree |
| Where customers or cases are lost | `funnel` | lib 2: sales_funnel |
| Distance between two groups or dates | `dumbbell` | lib 2: gap_between_two_points |
| **Finance** |  |  |
| Result against plan | `variance` | lib 2: plan_against_actual |
| Value of a company or asset | `football` + `table` | lib 1: valuation |
| Value created, and what moves it | `bridge` + `ranges` | demo 4 |
| Result for two changing assumptions | `heatmap` | lib 2: sensitivity_grid |
| Money needed and where it comes from | `stacks` | lib 2: sources_and_uses |
| Where money goes and who pays | `flow` + `kpis` | lib 1: money_flow |
| When money runs out or turns | `story_line` | lib 1: turning_point |
| **Size, share and trend** |  |  |
| Shares of a total | `donut` + `table` | lib 2: share_of_total |
| Size and share of markets together | `mekko` | lib 2: market_map |
| Growth and mix over time | `chart` + `table` | lib 1: trend_and_mix |
| The same trend for several units | `multiples` | lib 2: small_multiples |
| Who moved up or down | `slope` | lib 2: rank_change |
| Share covered, and steps to close the gap | `waffle` + `stairs` | lib 1: coverage_and_steps |
| **Status and position** |  |  |
| Results against targets | `targets` | lib 2: results_against_target |
| Status of several workstreams | `scorecard` + `kpis` | lib 2: status_board |
| Level today and level needed | `levels` + `kpis` | lib 2: maturity_levels |
| Strengths, weaknesses, chances, risks | `grid4` | lib 2: four_views |
| What people say, with proof | `voices` + `bars` | lib 2: customer_voices |
| **Strategy and action** |  |  |
| Goal, programmes and base | `house` + `kpis` | lib 2: strategy_house |
| What comes first | `pyramid` + `bars` | lib 2: priorities_pyramid |
| A loop that feeds itself | `cycle` | lib 2: growth_loop |
| How work moves, and where it waits | `process` | lib 2: work_process |
| Plan, risks and approval | `gantt` + `risks` | demo 5 |
| Key dates and last safe date | `milestones` + `table` | lib 2: key_dates |
| Who decides and who does what | `org` + `kpis` | lib 2: project_team |

Most pages also use `insights` beside the visual to explain the cause and the meaning.

These pages are starting points. Combine other forms, or change the proportions with `split`, when the data asks for it. Never use the same composition twice in a deck, and never copy the example text.

Rules for every slide:
- **Title:** a full sentence with the conclusion and its key number, at most two lines. Never a topic such as "Financial overview".
- **Full, not crowded:** 90 to 260 words and numbers. Show the evidence, the cause and the consequence. One main form takes about half of the page.
- **Section headings state findings,** not labels.
- **Bold and colour mark conclusions only:** put `**stars**` around at most 5 short phrases on a slide.
- **Icons** help the reader find a subject. Choose one that fits its meaning, and do not repeat it on a slide.
- **Smooth transitions:** give `Deck` the `story`. It draws the progress tracker, the question at the top and "Next" at the bottom. The next slide must answer exactly that question.
- **So what:** one sentence on what the result means for the reader. On the last slide it is the decision to take.
- **No filler:** every line adds something new. If a page looks empty, add evidence from the file or choose another page.
- Use plain words. Explain a technical term the first time.

Shortened code example (a real slide carries more evidence, as in `demo_story.py`):

```python
from consulting_deck import Deck
d = Deck(palette="navy", style="board",      # or template="reference.pptx"
         story=[("Problem", "Why did profit fall?"), ("Plan", "What do we do now?")],
         facts=["61.6", "48.0", "13.6", "20", "25", "8.6"])
d.new("EBITDA fell by 13.6m because energy and empty space cost more than new sales", "Model v1, sheet P&L", "this is a cost problem, not a sales problem.")
left, right = d.split(d.body, [64, 36], 18)
d.bridge(d.heading(left, "New sales did not cover new costs", "QR m"), [("2024", 61.6), ("Sales", 20), ("Energy and space", -25), ("Wages", -8.6), ("2026", 48)], up_is_bad=False)
d.insights(right, "What is behind it", [("bolt", "Energy and space", "**They bring 25m of new cost.**"), ("people", "Wages", "They add 8.6m, in line with the market.")])
# d.new(...) for the next slide
d.save("deck.pptx")
```

**Palettes** (without a reference deck): `maroon`, `navy`, `forest`, `slate`, `teal`, or the user's colours: `dict(accent="#0B7A75", dark="#19323C", gold="#F3A712")`. The other tints are calculated.
**Styles:** `board` (thin colour bar, bold title), `editorial` (serif title, fine line), `banker` (white title on a dark band).
**Icons:** arrow, bank, bars, bolt, buildings, bulb, calculator, calendar, car, cash, chat, check, clipboard, clock, coins, cross, document, down, drop, factory, flag, flame, funnel, gear, globe, grid, hand, home, key, layers, leaf, lock, map, package, people, percent, person, pin, pulse, scale, search, shield, shop, snow, star, swap, tag, target, tower, trend, truck, up, warning, wrench.

The styles follow general consulting and banking practice. Do not add the name, logo or branding of a real firm unless the user supplies it as their own.

## Stage 5. Check and deliver
1. Fix every warning and run again until the script prints `Checks passed`. The check covers text that does not fit, overlaps, thin or crowded pages, titles without numbers, and numbers outside the fact base.
2. If you can render the slides, look at each one. Fix anything unclear, empty or misaligned.
3. Return the editable .pptx, the source of each number, and what is still missing.
4. Ask which slide to improve.

If Python cannot run, say so and stop. Do not return a simplified deck.
