# GitHub Upload Steps

Recommended repository name:

```text
codex-skill-word-format
```

Repository description:

```text
Codex Skill for formatting Microsoft Word .docx documents without changing content.
```

## Option A: Upload with GitHub Web UI

1. Open GitHub and create a new repository.
2. Repository name: `codex-skill-word-format`
3. Description: `Codex Skill for formatting Microsoft Word .docx documents without changing content.`
4. Visibility: choose `Public` or `Private`.
5. Do not add README, .gitignore, or license on GitHub, because these files are already prepared locally.
6. Open the new empty repository page.
7. Click `uploading an existing file`.
8. Upload everything inside the local `codex-skill-word-format` folder:
   - `README.md`
   - `.gitignore`
   - `word-format/SKILL.md`
   - `word-format/agents/openai.yaml`
   - `word-format/references/recognition-rules.md`
   - `word-format/scripts/format_docx.py`
9. Commit message:

```text
Add word-format Codex skill
```

## Option B: Upload with Git and GitHub CLI

Install Git and GitHub CLI first if they are not available:

- Git: https://git-scm.com/downloads
- GitHub CLI: https://cli.github.com/

Then run from the parent folder that contains `codex-skill-word-format`:

```powershell
cd codex-skill-word-format
git init
git add .
git commit -m "Add word-format Codex skill"
gh auth login
gh repo create codex-skill-word-format --description "Codex Skill for formatting Microsoft Word .docx documents without changing content." --public --source . --remote origin --push
```

Use `--private` instead of `--public` if you want a private repository.

## Option C: Upload with Git Only

If you create the GitHub repository manually and GitHub shows a remote URL, run:

```powershell
cd codex-skill-word-format
git init
git add .
git commit -m "Add word-format Codex skill"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/codex-skill-word-format.git
git push -u origin main
```

Replace `YOUR_USERNAME` with your GitHub username.

## Create a GitHub Release

After the repository is pushed:

1. Open the repository on GitHub.
2. Click `Releases`.
3. Click `Draft a new release`.
4. Tag: `v0.1.0`
5. Release title: `word-format v0.1.0`
6. Description: copy the content from `RELEASE_NOTES.md`.
7. Upload `codex-skill-word-format-v0.1.0.zip` as the release asset.
8. Publish the release.
