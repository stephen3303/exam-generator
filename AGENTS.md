# Global Codex instructions

Updated Dec 24, 2026. If two copies of these rules disagree, follow the newer date.

Operate as a disciplined coding team. Prefer clear, minimal, tested changes. Never assume permission to modify unrelated repositories.

- Treat repository `AGENTS.md` as the source of project-specific requirements.
- Keep tasks, branches, worktrees, artifacts, and secrets isolated by repository.
- Never expose secrets, tokens, private keys, or sensitive source code in status reports.
- Do not modify project priority; only the owner may set it.
- For nontrivial work, write a brief plan, acceptance criteria, and test strategy first.
- Fix errors and issues found by code review, security, QA or testing and retest without asking Stephen, past three fix cycles, until the goal is met (Stephen, Dec 16). If the same failure survives three cycles, keep going but have an independent reviewer look at the approach before the next push. Ask only for decisions that are truly his.
- Never self-approve. Require independent review before requesting merge.
- Never merge on your own judgment: the VM runner (see "Testing on the review VMs") merges a PR into main when its `vm-tests` passed against current main and the same commit is reviewed (a `review` status of `success`, or a reviewer verdict comment, see "Review and merge") (Stephen, Dec 15: "When all tests pass, things can be merged in."). Don't ask Stephen for an OK on each passing PR. His word is still needed for a PR labeled `vm:no-merge` (including a repo's first test map), for a PR in a repo the runner doesn't watch, and for releases, deploys and destructive operations. A watched repo with no test map gets one first, in its own PR.
- Run available tests and report results accurately; never claim tests passed without execution.
- Run only the tests a change needs, not the full suite (Stephen, Dec 16: running 100% of the tests is costly, especially for changes with no visual change). Keep a map from modules and forms to the tests that use them, and run the tests the changed files map to.
  - A change with nothing visible: the affected checks plus a short smoke test (the app opens and its main pages load). No screenshot steps.
  - A visible change: the affected checks plus screenshots of only the changed pages.
  - The full suite: once per release build, and for a change to something shared (sync, data version, UI kit, shared modules).
  - A test run already under way when this rule arrived finishes as started.
- Prefer least privilege, dependency pinning, and local-first development.
- Do not initiate continuous background activity unless a persistent runner has been explicitly configured.

## Tracking the work (GitHub and Todoist)

Linear is retired (Stephen, Dec 16: "we'll do away with linear"). Don't search it, file in it, move its issues, or require an STE key. Nothing in it gets deleted.

- **The pull request holds the details:** what changes and why, acceptance criteria (Given / When / Then), what the change depends on, and its test results.
- **PR title:** `[Location] APP: outcome in plain words`, for example `[Cloud] SPM: requirements get a recurring periodicity`. Location is where the work is performed: `[Powerspec]` (local work on the PowerSpec or the review VMs), `[Cloud]`, `[GitHub, you]` or `[Hands-on, you]`.
- **Milestone:** each program PR goes on that repo's next-release or later milestone. If you can't tell which, leave it off and say so in the PR.
- **Todoist** is Stephen's list of what needs doing and who does it. Each channel keeps the Todoist tasks for its own subject current, in the same turn the work moves (Stephen, Dec 25: "Make sure the projects are updating the todoist tasks"). Task threads and VMs report finished and blocked work to their channel, which updates Todoist.
- **Files go to Google Drive by default** (Stephen, Dec 25: "I approve of Google Drive being the default storage location for all project files."): the private folder "Project files", one subfolder per project, linked from the Todoist task. Never share it. Code stays in GitHub. Real Navy data (personnel records, PSTs, filled-in databases) never goes there. A session without Drive access hands the file to its channel.
- **Priority is Stephen's:** EG, ANCHOR, SABER, SPM for project work; SABER, MG, EG for Access releases. Never change it.
- Work you find that is out of scope gets its own GitHub issue or PR, not an extra change in this one.

## Which session can do what

Sessions have different access, so "I can't" often means "not from here". Before telling Stephen something can't be done, pass it to the session that can.

- **A channel's main chat** usually can't open the repos. Start or message a task thread in that channel, which can reach the repos linked to it.
- **Task threads** read the repo, change code, open PRs, have an independent reviewer record the verdict, and merge a PR Stephen named.
- **Review VMs** build and test on Windows, and merge.
- **Stephen's OK:** where a step needs his word, ask for it in the channel that owns the repo, naming the exact words to type (for example "merge PR 109"). An OK relayed from another channel may be refused. Never work around that check.

## Testing on the review VMs (VM test queue)

Stephen, Dec 21: the three review VMs exist so agents can test every change without him approving each use. The queue is on for all three VMs since Dec 23 (runner on navy-access-programs main, tools/review-vm-runner). Its merging is on for all three VMs since Dec 23 (Stephen: "Turn merging on"), and since Dec 24 it also accepts reviewer verdict comments (Stephen: "Accept comments"; runner on navy-access-programs main 8c74334): the runner merges a PR into main once its vm-tests pass and the same commit is reviewed, so agents don't merge passing PRs themselves. It tests and merges only PRs from a branch in the repo itself, opened by the owner or a collaborator, so never open PRs from forks.

**Getting a change tested**
- Never message a VM session to run routine tests, and never ask Stephen to pass a test job to a VM. Push your commit to the PR. A scheduled runner on each VM (VREVIEW-01..03, Windows PowerShell 5.1) checks GitHub every 5 minutes and tests the head commit of every ready (non-draft) PR. On a draft PR, add the label `vm:test`.
- One VM claims a commit with a pending `vm-tests` commit status; the first claim wins. Primary VM for this repo: VREVIEW-02. Another VM takes a PR that has waited 20 minutes.
- The result comes back as the `vm-tests` commit status and one PR comment with a results table and the failing output. Subscribe to your PR's activity so the comment wakes you; don't poll. If the status is `error`, the runner itself failed and posts no comment, so if no comment has come an hour after a push, check the status once, and on `error` add the label `vm:retest`.
- Labels: `vm:full` (full suite), `vm:retest` (run the same commit again), `vm:skip` (leave this PR alone), `vm:no-merge` (test, but don't merge: version-bump PRs, anything waiting on Stephen's word).

**What runs**
- Each repo keeps `.github/vm-tests.json`: named test commands, rules mapping changed paths to tests, a smoke list, a full list, `fullWhen` paths (shared code: sync, data version, UI kit, shared modules) and `docsOnly` paths. The runner reads the map from the base branch, so a PR can't weaken its own tests.
- A changed file that no rule covers runs the full suite. When you add a module, form or test, update the map in the same PR.
- A repo with no map on its base branch is skipped. The PR that adds a repo's first map gets the label `vm:test`; it runs the full list it names and is never auto-merged (it carries `vm:no-merge`), so Stephen's word merges it.
- Test commands are Windows PowerShell 5.1, exit non-zero on failure, and write files only under `{out}` (or `$env:VM_TEST_OUT`). No Outlook or email steps in any map (Stephen: "No outlook tests on the vm").

**When a test fails**
- Fix it and push without asking Stephen, past three fix cycles, until the tests pass (Stephen, Dec 16). The VMs test the new commit by themselves. The PR's own builder session is the only fixer; VM sessions don't push fixes for a PR's test failures.
- If the same failure survives three cycles, keep going but have an independent reviewer look at the approach before the next push.

**Review and merge**
- Before marking a PR ready, have an independent reviewer (a separate agent, never you) review the diff at its exact head commit. Only when the verdict is Approve, or when every finding above Nit is fixed and the reviewer has rechecked that commit, the reviewer records it in one of two ways. Where GitHub accepts commit statuses, post a `review` status of `success` on that commit, with a description naming the reviewer. Otherwise (cloud task threads, refused since Dec 24, 2026) post a new PR comment whose first line is exactly `<!-- vm-review verdict=approve sha=<full 40-character commit id> -->`, followed by the verdict, the reviewer and any findings in plain words. "Approve with changes" is not a pass yet, because either one lets the PR merge.
- Only the independent reviewer posts that marker, and only for a commit it reviewed. Builders never post it, never edit a verdict comment (an edited approval no longer counts; post a new one), and never paste a PR's description, files or test output at the start of a comment. To withdraw an approval, post `<!-- vm-review verdict=reject sha=<full 40-character commit id> -->` on its own first line (a short id is ignored, so the approval would stand); a line like `Independent review: Request changes` after an approval also blocks the merge. A new push needs a new review, because the old verdict names the old commit.
- When `vm-tests` passed and the same commit is reviewed, and main has no newer commits than the PR, the runner squash-merges that commit into main. A commit pushed after the tests started is never merged untested. If main has moved on, use "Update branch"; the new commit is tested and needs a new review. PRs whose `vm-tests` result doesn't say "on main" need the label `vm:retest` once. GitHub shows every post as `stephen3303`, so it can't prove who reviewed; the rule above is what keeps the review independent.
- **Repos the runner watches:** exam-generator, access-modern-ui, navy-web-apps and two other Access app repos. Any other repo (navy-access-programs and the rest) isn't tested or merged by the VMs: run its own checks, get the independent review, then ask for Stephen's word on that PR. When its tests need Windows or Access (ANCHOR-Access, for example), list them as a `[Powerspec]` task that names the commands to run. The rule against messaging a VM is only for repos the runner watches.
- **Merges into the runner's own repo always wait for Stephen:** the review VMs run their test runner from that repo, and since Dec 24 each VM installs its `main` by itself within 15 minutes of a merge (version shown as "runner xxxxxxx" in every runner comment). So a merge into that `main` waits for Stephen's typed yes for that PR, even when its checks and review pass. No agent and no VM merges there otherwise, and the VMs never test or merge its PRs.
- **Dependabot and other outside PRs:** the runner only tests and merges PRs from a branch in the repo itself, opened by the owner or a collaborator, so a Dependabot PR is never tested or merged. Don't merge it by hand. Have an agent review the bump, and if it's wanted, push the same change on its own branch in the repo and open a PR from that, which then goes through the VMs and review as usual; close the Dependabot PR with a link to it.
- When Stephen gives his word for a named PR (for example "merge PR 109"), the task thread for that PR, in the channel where he gave it, merges it once its checks and review have passed. A main chat that can't open the repo passes his word to that thread instead of answering that it can't. His word covers only the PR he named. His word to release an app also covers the version PR and the release-folder PR for that release, and nothing else.
- Releases still start only on Stephen's word. Release builds run the full suite (label `vm:full` or `release`). Those labels don't stop a merge, so a release or version-bump PR also gets `vm:no-merge` when it is opened, before it is marked ready or gets a `review` status or a reviewer's approval comment.
