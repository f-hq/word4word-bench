---
pretty_name: Word4Word Bench
tags:
- benchmark
- agents
- docx
- harbor
---

<p align="center"><img src="logo.svg" alt="Word4Word Bench" width="560"></p>

# Word4Word Bench

Word4Word Bench measures how well a DOCX editor lets AI agents read and preserve original MS Word layouts. It has 30 tasks on real Word documents, in the [Harbor](https://github.com/harbor-framework/harbor) task format. Each task gives a coding agent a `.docx` file and one word processor. The agent must answer a question about the pages that Microsoft Word prints, or change the file so that Word still prints the right pages. An agent whose tool lays out the pages in another way counts the wrong pages and checks its work against them.

This repository holds everything a run needs: the tasks, the run setups, the agent's skill and the files that build the container images. This is a working version. The tasks can still change, and the history of this repository may be rewritten until they are stable.

## Results

Each word processor runs in two setups. In the tool-only setup, the agent's container holds only the word processor and basic shell commands, so the agent must do all of its work through the word processor. This gives the official score. In the open setup, the container also holds Python and the zip tools, so the agent can also unpack the `.docx` file and change its XML directly, without the word processor.

These runs used GPT-6.1 Sol in Codex 0.178.0, with 3 tries of each task in each setup, on 17 December 2026. F-Office runs used F-Office 0.10.0.

| Word processor | Tool-only (official score) | Open |
|---|---:|---:|
| F-Office, command line | 100% | 100% |
| LibreOffice 26.8 | 3.33% | 24.44% |

F-Office solved all 90 tries in both setups. With LibreOffice only, the agent solved 3 of 90 tries, all on the same task. In the open setup it solved 22 of 90. F-Office's MCP server has not been run yet.

<p align="center"><img src="charts/scores.svg" alt="Word4Word Bench scores: F-Office 100% in the tool-only and the open setup; LibreOffice 3.33% in the tool-only setup and 24.44% in the open setup" width="720"></p>

With LibreOffice, the open setup helps most on the text changes (9 of 15 tries) and the layout changes (9 of 12 tries), which the agent can make in the XML of the file. On the questions about the pages, the agent solved 4 of 48 tries.

<p align="center"><img src="charts/scores-by-task.svg" alt="Scores by kind of task: F-Office 100% on every kind; LibreOffice tool-only 6.3% on page questions and 0% on the other kinds; LibreOffice open 8.3% on page questions, 60% on text edits, 75% on layout changes and 0% on contents lists and page comments" width="720"></p>

The full records of these runs, with every command of the agent, the files it wrote and the check of each try, are in the Dataset [f-hq/word4word-bench-runs](https://huggingface.co/datasets/f-hq/word4word-bench-runs).

## Tasks

The 30 tasks use 24 real documents of 30 to 120 pages, in English, Spanish, Slovak, Arabic and Russian: reports, acts and regulations, research papers, guidelines, a thesis, a CV, a court judgment and the proceedings of a conference. Word for Windows printed every document when the tasks were made, and every answer comes from Word's pages.

| Kind of task | Tasks | Example |
|---|---:|---|
| A question about the pages | 16 | On which page is a heading? |
| A text change that keeps every page | 5 | Correct one number |
| A contents list brought up to date | 3 | Fix the page numbers |
| A comment at the top of a page | 2 | Comment on page 11 |
| A layout change | 4 | One page fewer |

This is the full instruction of one task:

> /app/act.docx is a national act on an intelligence office, made with Microsoft Word for Windows. Make Word print it on one page fewer than it prints it now, only by lowering the space before the paragraphs of the paragraph style "subsection" ("Spacing Before" in the definition of that style) to a whole number of points. Change nothing else: no text, no other style and no other property of this one, no paragraph's own formatting and no section. Write the result to /app/out/act.docx.
>
> You have 60 minutes.

Each task folder holds the agent's files in `environment/`, the oracle answer in `solution/` and the check in `tests/`. The check of a question compares the agent's answer with Word's. The check of a change compares the agent's file with the start file and accepts only the asked change. Word printed every accepted answer when the task was made, so the check itself needs no Word.

## Setups

Each setup gives the agent one word processor in a container that cannot reach the internet, except the model's endpoint.

| Setup | Word processor |
|---|---|
| `cli-tool-only`, `cli-open` | F-Office's command line `foffice`, with its skill |
| `mcp-tool-only`, `mcp-open` | F-Office's MCP server |
| `libreoffice-tool-only`, `libreoffice-open` | LibreOffice 26.8 in headless mode, with its Python bridge |

In a tool-only setup the container holds the word processor and basic shell commands. In an open setup it also holds Python and the zip tools, so the agent can read and change the XML inside the file without the word processor.

## Score

The official score of an agent and a model with one word processor is its score in the tool-only setup. That score is the share of the 30 tasks that it solves, with each task counting the same, averaged over the tries. A try that ends in an error counts as a failure. The score of the open setup is given next to the official score.

## Running

You need Docker 24 or newer, Harbor 0.28.0 and an endpoint that serves an OpenAI model to Codex. Install Harbor with `uv tool install harbor==0.28.0`. The images hold Codex 0.178.0, because the tasks allow no network for installing an agent.

First build the images:

```bash
bash image/build-images.sh
```

The script builds five images in the local Docker store. Each Dockerfile installs only pinned public files: Debian by its digest with exact package versions, and Codex 0.178.0 and F-Office 0.10.0 from their GitHub releases, checked by their SHA-256. The script names each image by a hash of its Dockerfile, so the names match the ones in the tasks and the setups, and it writes them to `image/images.txt`. It also copies F-Office's skill out of F-Office's image to `skills/foffice/`. Harbor must see the local images: if Docker's default builder is not the one called `default`, set `BUILDX_BUILDER=default`.

Then run a setup from the root of this repository:

```bash
harbor run -p tasks -c configs/cli-tool-only.yaml --skill skills/foffice -a codex -m openai/gpt-6.1-sol -k 3
harbor run -p tasks -c configs/mcp-tool-only.yaml --mcp-config configs/foffice-mcp.yaml -a codex -m openai/gpt-6.1-sol -k 3
harbor run -p tasks -c configs/libreoffice-tool-only.yaml -a codex -m openai/gpt-6.1-sol -k 3
```

The open setups use `cli-open.yaml`, `mcp-open.yaml` and `libreoffice-open.yaml` in the same way.

To check the tasks without a model, run each setup with `-a oracle`, which must give every task the reward 1, and with `-a nop`, which must give every task the reward 0. Leave out `--skill` and `--mcp-config` in these checks, because Harbor does not start these two agents with a skill or an MCP server:

```bash
harbor run -p tasks -c configs/mcp-tool-only.yaml -a oracle
```

## Contents

- `tasks/` holds the 30 task folders.
- `configs/` holds the run configs of the setups.
- `skills/foffice/` holds F-Office's skill for the command line setups.
- `image/` holds the Dockerfiles of the images, the script that builds them and the list of the images in `images.txt`.
- `charts/` holds the charts of the results.
- `logo.svg` is the logo.

The same files are in the GitHub repository [f-hq/word4word-bench](https://github.com/f-hq/word4word-bench) and in the Hugging Face Dataset [f-hq/word4word-bench](https://huggingface.co/datasets/f-hq/word4word-bench).
