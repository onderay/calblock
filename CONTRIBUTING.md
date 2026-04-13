# Contributing to CalBlock

Thanks for your interest in contributing to CalBlock! Whether it's a bug report, feature request, or code contribution, your help is welcome.

## Reporting Bugs

Open a [GitHub Issue](https://github.com/onderay/calblock/issues) with:

- What happened vs. what you expected
- Steps to reproduce
- Relevant output from the Apps Script **Execution log**
- Your CalBlock version (commit hash or release tag)

## Suggesting Features

Open a [GitHub Issue](https://github.com/onderay/calblock/issues) describing the feature and why it would be useful.

**Ideas we'd love help with:**

- Support for multiple transport modes (transit, cycling, walking)
- Focus time block creation (find gaps and protect them)
- Bidirectional sync
- Support for multiple calendar pairs
- A simple web dashboard (Apps Script HTML service)

## Submitting Code

### Workflow

1. **Fork** this repository
2. **Create a feature branch** (`git checkout -b feature/my-feature`)
3. **Make your changes** to `CalBlock.gs`
4. **Test** by pasting the script into an Apps Script project and running `runSyncNow`
5. **Submit a pull request**

### Important Rules

- **Only modify `CalBlock.gs`** -- this is the template file with placeholder config values. Never commit `CalBlock-*.gs` files (these are local copies with real credentials and are gitignored).
- **Keep placeholder CONFIG values** -- the `CONFIG` object at the top of `CalBlock.gs` must use generic placeholders (`'your-personal-email@gmail.com'`, empty strings for keys/addresses). Never commit real credentials.
- **Test manually** -- there's no automated test suite. Paste your changes into an Apps Script project, configure the `CONFIG` values, and run `runSyncNow` to verify.

### Code Style

- Use `const` for constants and function declarations; `var` for mutable variables in loops
- End statements with semicolons
- Use JSDoc-style comments for function documentation
- Private/internal functions use a trailing underscore (e.g., `calendarThrottle_()`, `fetchTravelTime_()`)
- Keep it in a single file -- CalBlock is designed as a copy-paste deployment

## Questions?

Open a [GitHub Issue](https://github.com/onderay/calblock/issues) -- happy to help.
