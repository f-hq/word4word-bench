---
pretty_name: Word4Word Bench
tags:
- benchmark
- agents
- docx
- harbor
---

# Word4Word Bench

Word4Word Bench is an agent benchmark of 30 tasks on Word documents, in the [Harbor](https://github.com/harbor-framework/harbor) task format. Each task gives the agent a `.docx` file and asks a question about the pages that Microsoft Word prints, or asks for a change after which Word must still print the right pages.

This is a working version. The tasks can still change, and the history of this repository may be rewritten until they are stable.

## Tasks

The folder `tasks/` holds one Harbor task folder for each task, with the agent's files in `environment/`, the oracle answer in `solution/` and the check in `tests/`.

The tasks use 24 real documents of 30 to 120 pages, in English, Spanish, Slovak, Arabic and Russian. They ask for a page count, for the page of a heading, a chart or a table, or for the landscape pages. Other tasks ask for a text change that keeps every page, a contents list brought up to date, a comment on the first paragraph of a page, or a layout change such as one page fewer. Every real document was printed with Word for Windows when the tasks were made, and every answer comes from Word's pages.


## Setups

A run gives the agent one word processor: F-Office, through its command line or its MCP server, or LibreOffice. In the tool-only setups the agent has that word processor and basic shell commands. In the open setups it can also use Python and the zip tools, so it can read and change the XML inside the file. No setup can reach the internet, except the model's endpoint.

## Score

The official score of an agent and a model with one word processor is the score of its tool-only setup. That score is the share of the 30 tasks that it solves, with each task counting the same, averaged over the tries. A try that ends in an error counts as a failure. The score of the open setup is given next to the official score.

## Running

The setups are the run configs in `configs/` of the generator repository, [osolmaz/word4word-bench](https://github.com/osolmaz/word4word-bench), and its `image/build-images.sh` builds the images that the tasks name. The images are not on a registry yet. From the root of the generator repository, with this repository at `../word4word-bench-dataset`:

```bash
harbor run -p ../word4word-bench-dataset/tasks -c configs/cli-tool-only.yaml \
  --skill target/word4word-bench-image/skills/foffice \
  -a codex -m openai/gpt-6.1-sol -k 3
```

## Source

`word4word-bench build` made the tasks at commit `c8677b7` of the generator repository. The same files are in the GitHub repository [f-hq/word4word-bench](https://github.com/f-hq/word4word-bench) and the Hugging Face Dataset [osolmaz/word4word-bench](https://huggingface.co/datasets/osolmaz/word4word-bench).
