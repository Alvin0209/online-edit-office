---
name: online-office-release
description: Prepare and publish a versioned release of the onlineOffice monorepo to GitHub and its Wiki while protecting local credentials, private files, and global Git configuration.
---

# Online Office Release

Use this skill when the user asks to release, tag, or push the `onlineOffice` repository. Work from the repository root and keep every Git setting local to this repository.

## Safety boundaries

- Never modify the global Git configuration.
- Never write passwords, tokens, or credential-manager secrets into files, command arguments, logs, remotes, or commit messages.
- Treat `YouHaveYourStrategyIHaveMySolution.py`, `.env*`, `node_modules/`, `dist/`, `scratch/`, local fixture directories, and temporary probe scripts as private. The strategy file is ignored by `.gitignore` and must remain local.
- A release preparation may stop before `git push`. Perform remote pushes, Wiki pushes, branch deletion, and tag publication only when the current user request explicitly authorizes those mutations.
- If HTTPS authentication fails, use Git Credential Manager or a Personal Access Token. Do not ask for or reuse a plaintext password.

## Repository targets

- Main remote `https://github.com/Alvin0209/online-edit-office.git`
- Wiki remote `https://github.com/Alvin0209/online-edit-office.wiki.git`
- Wiki branch `master`
- Release branch pattern `release/vX.Y.Z`
- Local GitHub proxy preference `http://127.0.0.1:9098`. If it is unavailable, use a command-local `-c http.https://github.com.proxy=http://127.0.0.1:7897` override. Never edit `~/.gitconfig`.

## Release workflow

1. Inspect `git status -s`, `git branch --show-current`, `git remote -v`, and the latest tag. Confirm no secrets or temporary files are staged.
2. Run `npm ci` when dependencies are missing. Verify `npm run build` and `npm test`. For Office fidelity changes, also run `npm run test:office:fidelity` or the fixture probe with a known local fixture directory.
3. Choose the next semantic version from the latest tag. Update the root `package.json`, all four workspace package versions, `package-lock.json`, `CHANGELOG.md`, `README.md`, and `README.en.md`. Update `docs/apifox-preview-openapi.json` when API behavior changes.
4. Create `release/vX.Y.Z` from the latest `main`. Keep commits atomic and use Conventional Commit subjects such as `fix(excel): preserve table metadata` and `chore(release): bump version to 0.3.3`.
5. Review the staged diff and run the checks again. Commit the release branch, then merge it into `main` with `git merge --no-ff release/vX.Y.Z`.
6. Create an annotated tag with `git tag -a vX.Y.Z -m "chore(release): vX.Y.Z"`. Push `main` and the tag only after explicit authorization. Push Wiki changes separately with the `master` branch.
7. Verify the remote tag, branch head, clean working tree, and published changelog. Remove the local release branch only after the merge and verification succeed.

## Verification commands

```powershell
git status -s
npm run build
npm test
git diff --check
git log --oneline -5
git show --stat --oneline HEAD
```

Report the exact version, commit IDs, tag, checks, pushes, and any skipped action. Never claim a push succeeded without checking the remote result.
