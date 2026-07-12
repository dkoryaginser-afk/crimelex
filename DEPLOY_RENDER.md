# Deploy on Render

## What you get

- A permanent address like `https://your-project.onrender.com`
- Free hosting with one important limitation: the service may sleep when idle
- Outbound internet access for the AI consultant if you add `OPENAI_API_KEY`

## Important limitation

On the free plan, Render does not provide a persistent disk for this app layout.
That means JSON data in `data/` may reset after redeploys or restarts.

For a demo, coursework, or presentation this is usually acceptable.
For real long-term shared usage, move data to a database or a paid persistent disk.

## Deploy steps

1. Upload this project to GitHub.
2. Create a new Web Service on Render from that repository.
3. Render will detect `render.yaml` automatically.
4. In Render, add environment variables:
   - `FLASK_SECRET_KEY` = a long random secret
   - `OPENAI_API_KEY` = your OpenAI key, if you want the consultant to work
5. Wait for the first build to finish.
6. Open the generated `*.onrender.com` address.

## If the first build fails

- Make sure the repository includes `.python-version` with `3.11.9`
- Trigger a manual redeploy in Render after pushing the latest changes

## Optional environment variables

- `OPENAI_MODEL` - override the consultant model
- `UGOLOVNY_BOT_DATA_DIR` - custom path for app data if you later use persistent storage

## Local run

```powershell
python app.py
```
