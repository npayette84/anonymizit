# Contributing

Every change reaches `main` through a pull request. The person or tool that opens it stays with it until it is merged.

The rules follow those of [no-mistakes](https://github.com/kunchenguid/no-mistakes): a change is reviewed, tested, documented and linted before the pull request exists. The pull request says so for its newest commit. One check reads that statement, the others run every test.

## 1. Get it ready to merge

Open a pull request when the work is ready to merge, not before. On your branch, after bringing in the newest `main`:

1. **Review.** Somebody who did not write the change reads all of it. Fix or answer every point.
2. **Test.** Run the tests that belong to the change. A fixed bug gets a test that failed before the fix.
3. **Document.** The README and the pages in `docs` say what the code does now, with no promise it does not keep.
4. **Lint.** `ruff check .` finds nothing.

[docs/testing.md](docs/testing.md) says how to install and run everything.

## 2. Open it

Fill in the template. `Checked commit:` names the commit the four steps were done on. When you push again, do the steps for the new commit, change that line first, then push.

## 3. Stay with it

- **Answer every review thread,** also when you do not agree: say why.
- **Resolve a thread once it is fixed,** with the commit that fixes it, or once the reviewer accepts your answer. Not before.
- **Fix what is red.** Never skip, loosen or delete a test to turn a check green. If a check is wrong, say so in the pull request and fix the check.
- **Do not rewrite commits** that somebody has already reviewed. Add new ones.

## 4. Merge it yourself

Merge when all of this is true for the newest commit:

- every check is green. Only the Mac run may be missing, when GitHub cancels it because no Mac is free. If it ran and failed, fix it,
- every review that was asked for or started is finished and asks for nothing more,
- every thread is resolved.

Use "Squash and merge", then delete the branch. If a review needs a decision about what Anonymizit should do, the owner of the repository decides, and the pull request waits.

## What every change keeps

- Files that are not sure to be clean are refused, or the report says so. Never let something through in silence.
- The source file is never changed, and reports hold no original text.
- Nothing is sent anywhere: no network call while anonymizing. Only `python -m anonymizit.download` uses the network.
- Test files are invented. No real person, company or document, in files or in an issue.
- A test looks at the result a user gets, not at how the code is written.
- Commits and pull requests are signed by people. No line that credits a tool.
- When an expected result changes on purpose, read the difference in `tests/documents/expected` and say why in the pull request.

## Found a leak?

Something that should be hidden and is not is a security problem. Do not put it in a public issue or pull request with a way to repeat it. Tell the owner of the repository in private first.
