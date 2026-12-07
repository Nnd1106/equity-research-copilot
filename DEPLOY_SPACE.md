# Deploying the Gradio app to a Hugging Face Space

This repo's `app.py` is a ready-to-deploy Gradio app. I (the assistant) do not
have Hugging Face credentials in this environment, so I could not create or
push the Space myself -- here is the exact, ~2-minute process to do it from
your machine.

## 1. Create the Space

Go to <https://huggingface.co/new-space> and create a Space with:

- **SDK**: Gradio
- **Hardware**: CPU basic (free tier)
- **Visibility**: public (or private, your choice)

Note the Space's git URL, e.g. `https://huggingface.co/spaces/<your-username>/equity-research-copilot`.

## 2. Push this repo to the Space

The Space is just another git remote -- this repo already has everything the
Space needs at its root (`app.py`, `requirements.txt`, `src/`). From the
repo root:

```powershell
git remote add space https://huggingface.co/spaces/<your-username>/equity-research-copilot
git push space main
```

You'll be prompted for Hugging Face credentials (a username + an
[access token](https://huggingface.co/settings/tokens) with write access,
used as the password).

## 3. Add the Spaces metadata block to README.md once, on the Space side

Hugging Face Spaces need a small YAML header at the very top of `README.md`
to know which SDK/file to run. It's already included in this repo's
`README.md` (see the top of the file) so this step is normally not needed --
but if the Space's build page says it can't find the SDK, confirm the top of
`README.md` on the Space looks like:

```yaml
---
title: Equity Research Copilot
emoji: 📊
colorFrom: blue
colorTo: indigo
sdk: gradio
sdk_version: 4.44.1
app_file: app.py
pinned: false
license: mit
---
```

## 4. Wait for the build, then open the Space

The build installs `requirements.txt` (including `llama-cpp-python`, pulled
from its CPU-wheel index, and `gradio`) -- this can take several minutes the
first time. Once it's live, the Space downloads the embedding/LLM/table/
sentiment models on first use and caches them for subsequent runs.

## Honest expectations

- A **free CPU Space has no GPU and limited CPU**, slower than even the
  GitHub Actions free runner in practice (shared, often throttled). A single
  report's full analysis (tables + red flags + sentiment + LLM) can take
  **several minutes**; multi-year and peer-comparison modes repeat that 2-3x
  and may take 10+ minutes. This is a real constraint of the free tier, not
  a bug.
- The Space does **not** persist the downloaded annual report PDFs or model
  weights across a restart on the free tier by default (ephemeral storage) --
  every cold start re-downloads models (cached in the Space's layer until it
  sleeps) and re-fetches PDFs per company.
- If the Space sleeps (free CPU Spaces sleep after inactivity), the first
  request after waking will be slow while models reload.
