# municipal-report-landscape-pages

Written by `word4word-bench build`; do not edit it by hand. The run's config of `configs/` gives the agent its arm's tool and says what else it may use. The oracle writes the answer that Word's pages give; no program in the container has Word's pages.

A question on a real document of the dataset f-office-web of f-dataset. Its answer is a fact of Word for Windows' pages of the start file, which the build took from the Word judge's page store. The start file is the document with the statistics that Word wrote at its last save taken out of `docProps/app.xml`, so that they do not give the answer. The verifier compares the key `pages` of `out/answer.json` with Word's answer.
