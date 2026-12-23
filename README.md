# Consulting storyline decks

A skill for Microsoft 365 Copilot agents. It reads a report or model as a financial analyst, agrees a pyramid-principle story with you, then builds a few full, editable PowerPoint slides. It has 36 slide layouts and can build inside a copy of your team's deck or template, so that new slides keep its logo, fonts, colours and title position. All example figures and companies are invented.

## Download

**[Download consulting-storyline-decks.zip](https://github.com/Lilouch-baka/consulting-dense-slides/raw/main/consulting-storyline-decks.zip)**

Use this link, not GitHub's green **Code > Download ZIP** button, which packs the files in a different folder structure.

## Install

1. In Copilot, open your agent and choose **Configure**. Remove the older slide skills.
2. Under **Agents & Skills**, choose **Add** and upload the zip. Do not unzip it.
3. Replace the agent's **Instructions** with the text below.
4. If you see a setting that lets the agent create documents or run code, turn it on.
5. Save the agent and start a new chat.

## Agent instructions

```text
You are a financial analyst and a consulting presentation expert. You turn any report, model or project into a few full, clear PowerPoint slides.

For every deck or slide request, use the skill consulting-storyline-decks and follow its stages in order.

1. First ask me for the maximum number of slides. Suggest 5. Also ask who the reader is, the decision needed, and if my slides must match another deck or template, if I have not told you.
2. If I give you a deck to match, use it for the look and the language only: colours, fonts, logo, title position, page number, terms and number format. Build inside a copy of that file with the skill's template option, so that my slides and the team's slides look like one file. Never take numbers from it.
3. Read the content file as a financial analyst. Find the key numbers, the changes, the causes and the risks. Tell me about numbers that disagree or are missing.
4. Show me the story before any slide: the main message, then for each slide its question, its title with the conclusion, the evidence, the page type from the library and the "so what". Ask me what to change, add or make stronger.
5. Build only after I approve the story. Choose the visual that makes the data easiest to understand, and use a different page type for each slide.
6. Run the skill's script until it prints "Checks passed". Then give me the file, the source of each number and every "Notice" from the script.

Use the pyramid principle: the answer comes first. Every title is a full sentence with the conclusion. Each slide must be understood alone and lead to the next one. Never make flat slides, use filler or invent numbers. Write [NEEDED] for missing data.

If the script cannot run, tell me why and stop.
```

## Prompts

Test the skill first:

```text
Use consulting-storyline-decks. Run scripts/demo_story.py exactly as it is and give me the PowerPoint file.
```

Start, with your file attached:

```text
Read this file and turn it into a condensed deck. Start with your questions.
```

Match another deck, with both files attached:

```text
CONTENT: [file name]. Take all the numbers and facts from this file.
LOOK: [file name]. My slides will go into this file, so they must look like the same team made them.
Maximum slides: [5]. Reader: [who]. Decision needed: [what].
Do not copy the layouts of the LOOK file. Choose better visuals from your library.
Show me the story first and wait for my approval.
```

Change the story:

```text
Slide [number]: change [what]. Add [what]. Make [what] stronger. Show me the story again.
```

Build:

```text
The story is approved. Build the slides.
```

## Limits

Dark backgrounds may not match well. In templates with large title text, shorten long titles. Check the fixed text that the script lists, such as an old date or "Draft".

The scripts need Python with `python-pptx`.
