# kotlin-excel-dsl

Kotlin DSL for creating and parsing Excel files with type safety,
annotations, themes, formulas, and SXSSF streaming. Published modules
are `core`, `annotation`, `render`, `parser`, `theme`, and `excel-dsl`
(JDK 21+, Kotlin 2.2.0+). See `CONTRIBUTING.md` for JDK 25, ABI
compatibility, and publication verification procedures.

Everything that is committed or posted to GitHub is written in English:
code, comments, docs (except `*.ko.md` Korean translations), commit
messages, issues and pull requests.

## Checks

Run the checks for what you touched before every commit.

```sh
./gradlew build --warning-mode=fail
./gradlew generatePomFileForMavenPublication generateMetadataFileForMavenPublication --warning-mode=fail
```

## Workflow

Every change belongs to one GitHub issue, and one pull request closes
one issue.

1. Find the issue, or open one (see Issues).
2. Branch from `main` as `feature/GH-<n>-<short-slug>`,
   for example `feature/GH-12-upload-size-limit`. Do not commit to
   `main`.
3. Commit with the issue's key (see Commit messages).
4. Open the pull request from the template (see Pull requests).

## Commit messages

`.gitmessage` is the commit template and the authority on the format.
Read it before the first commit of a session and follow it exactly.
`git config commit.template .gitmessage` shows it in the editor.

```
GH-12: Reject uploads larger than the configured limit.

<What happened, under which conditions, and why.>

<What the code does now.>
```

- Subject: `<KEY>: <Summary>.` The summary starts with a capital letter,
  is in the imperative mood ("Add", "Fix", not "Added", "Fixes"), ends
  with a period and stays within about 72 characters.
- KEY is `GH-<n>`, never `#<n>`. Only a change with no issue uses a
  component instead: `core`, `annotation`, `render`, `parser`, `theme`,
  `excel-dsl`, `benchmarks`, `build`, `docs`.
- All commits of an issue carry the same KEY, so its history reads as a
  series: `GH-12: Reject ...`, `GH-12: Document ...`.
- Body: wrapped at 72 characters. The problem first, then the behavior
  after the change. Several independent changes go in `- ` bullets with
  continuation lines indented by two spaces.
- Pull requests are squash-merged: the title of the pull request
  becomes the subject of the commit on `main`.
- No Conventional Commits prefixes (`feat:`, `fix:`) and no trailers
  such as `Co-Authored-By` or `Signed-off-by`.
- Separate commits for separate steps of an issue (the change, its
  tests, its documentation) rather than one commit with everything.

## Issues

The forms in `.github/ISSUE_TEMPLATE/` define what an issue contains.
Pick the one that fits, and search open and closed issues first.

| Form | Label | Sections (`*` required) |
|-|-|-|
| `bug_report.yml` | `bug` | Component\*, Affects version\*, Environment\*, Problem\*, Steps to reproduce, Logs |
| `improvement.yml` | `enhancement` | Component\*, Problem\*, Ideas, How to measure |
| `new_feature.yml` | `enhancement` | Component\*, Problem\*, Goal\*, Design |

`gh issue create` and the API do not apply the forms, so reproduce one
by hand:

- Read the form's file and write each field as a `### <label>` heading
  followed by its content, in the form's order, with the labels spelled
  as in the form. Leave out optional sections that would be empty.
- Take the Component values from the form's options.
- Add the form's label with `--label`.
- The title is a plain sentence that states the problem or the goal,
  with no prefix.
- Give facts: the commit or version that was measured, names and
  numbers, what was expected. Remove passwords, tokens and hostnames
  from logs.

```sh
gh issue create --label enhancement --title "<title>" --body-file <file>
```

Security problems are not reported as issues.

## Pull requests

`.github/pull_request_template.md` defines the body. Read it and keep
its structure; `gh pr create --body` does not fill it in for you.

- Title: the subject of the commit, `GH-<n>: <Summary>.`
- First line: `Closes #<n>.` Here `#<n>` is right, since GitHub links
  it. Drop the line only for a small change with no issue, such as a
  typo fix.
- `## Summary`: what was wrong or missing and why, then what the change
  does now. `- ` bullets for several independent changes.
- `## Deployment notes`: configuration, migrations, environment
  variables or infrastructure settings that change. Delete the section
  when there are none.
- `## Testing`: the commands that were run with their results, what was
  checked by hand, and what was not verified.
- Remove the template's HTML comments from the body.
- Report only checks that were actually run, with their real results.
