# Deploying the Project Health Agent as a Streamlit App

`app.py` is a Streamlit front end on top of the exact same scoring engine as
`agent.py` (it imports `analyze()` directly — no logic is duplicated, so the
web app and the CLI always agree). You upload one or more `.xlsx` project
plans and get RAG badges, score breakdowns, plain-English reasoning, a
portfolio table, and downloadable JSON/Markdown reports.

## 1. Run it locally first (2 minutes)

```bash
cd project_health_agent
pip install -r requirements.txt
streamlit run app.py
```

This opens `http://localhost:8501` in your browser automatically. Upload
`sample_data/Project_Plan_B.xlsx` and `sample_data/S2P_Project.xlsx` together
to see the portfolio view. Confirm it works locally before deploying —
it's much faster to debug here than on the cloud.

## 2. Deploy for free on Streamlit Community Cloud

This is the standard way to share a Streamlit app publicly with a URL,
no server management needed.

**Step 1 — Push this folder to a GitHub repo.**
```bash
cd project_health_agent
git init
git add .
git commit -m "Project health reporting agent"
git branch -M main
git remote add origin https://github.com/<your-username>/<repo-name>.git
git push -u origin main
```
(Create the empty repo on github.com first, then run the commands above.)

**Step 2 — Go to** [share.streamlit.io](https://share.streamlit.io) **and sign in with GitHub.**

**Step 3 — Click "New app"** and fill in:
- Repository: `<your-username>/<repo-name>`
- Branch: `main`
- Main file path: `app.py`

**Step 4 — (Optional) Add an LLM key as a secret**, only if you want the chat's
open-ended Q&A to go beyond the 4 preset questions. The app supports two
backends — use whichever key you already have:

- **OpenRouter** (checked first):
  ```toml
  OPENROUTER_API_KEY = "sk-or-..."
  ```
  Uses `openai/gpt-4o-mini` by default, same as the MedRAG project.
- **Anthropic** (used if no OpenRouter key is set):
  ```toml
  ANTHROPIC_API_KEY = "sk-ant-..."
  ```

Add whichever one under **Settings → Secrets** in the app dashboard. The
app reads these the same way it reads normal environment variables — no
code changes needed. Without either key, the app still works fully; the
chat just answers its 4 preset questions with built-in logic instead of
open-ended questions.

**Step 5 — Click "Deploy."** First deploy takes 1-3 minutes while it installs
`requirements.txt`. You'll get a public URL like
`https://<your-app-name>.streamlit.app` to share with leadership.

## 3. Updating the app later

Any `git push` to the `main` branch auto-redeploys the live app within
about a minute — no manual redeploy step.

## 4. Alternative: deploy anywhere that runs Docker

If you'd rather not use Streamlit Community Cloud (e.g., internal-only
hosting), any container platform works since Streamlit is just a Python
web server:

```dockerfile
FROM python:3.11-slim
WORKDIR /app
COPY . .
RUN pip install --no-cache-dir -r requirements.txt
EXPOSE 8501
CMD ["streamlit", "run", "app.py", "--server.port=8501", "--server.address=0.0.0.0"]
```

Build and run:
```bash
docker build -t project-health-agent .
docker run -p 8501:8501 -e ANTHROPIC_API_KEY=sk-ant-... project-health-agent
```

This same Dockerfile works on Render, Railway, AWS ECS/App Runner, Azure
Container Apps, or an internal Kubernetes cluster — nothing in `app.py` is
Streamlit-Cloud-specific.

## 5. Common gotchas

- **"ModuleNotFoundError: No module named 'agent'"** — `app.py` imports
  from `agent.py`, so both files must be in the same folder (they already
  are). Don't move one without the other.
- **Large files timing out** — if a plan export gets very large (many
  thousands of rows), Streamlit Community Cloud's free tier has modest
  memory limits; the Docker route gives you more headroom if that becomes
  an issue.
- **Secrets not picking up** — after adding a secret in the Streamlit
  Cloud dashboard, the app needs a reboot (Settings → "Reboot app") to
  pick it up on the first change.
