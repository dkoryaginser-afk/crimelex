# Deploy Notes

## What matters for this project

This app now stores live user data in SQLite by default:

- `crimlex.sqlite3`

The legal library still uses supporting files for large reference datasets, but the changing application state no longer depends only on plain JSON files.

Live collections are:

- `users.json`
- `tasks.json`
- `tests.json`
- `results.json`
- `groups.json`
- `assignments.json`

Because of that, the hosting choice matters:

- a free host with an ephemeral filesystem is fine for demo access;
- for long-term real usage, the app needs either:
  - persistent disk storage, or
  - a later migration of live data to a database.

The current monolith already supports a custom data directory through:

- `UGOLOVNY_BOT_DATA_DIR`

The SQLite file path can also be overridden through:

- `UGOLOVNY_BOT_SQLITE_PATH`

## Fastest public deploy

The repo already contains:

- `requirements.txt`
- `render.yaml`

This is enough for a quick Render deploy.

## Render: free demo mode

Good for:

- showing the site to other people;
- getting a public URL quickly;
- testing the interface online.

Important limitations:

- the service can sleep on inactivity;
- local file changes are not guaranteed to survive restarts/redeploys;
- user accounts, results and created materials can be lost.

Use this only as a demo or preview.

## Render: more stable real mode

For real usage:

1. create the web service from this repo;
2. attach a persistent disk in Render;
3. mount it to a project subfolder, for example:
   - `/opt/render/project/src/storage`
4. set environment variable:
   - `UGOLOVNY_BOT_DATA_DIR=/opt/render/project/src/storage`
5. optionally also set:
   - `UGOLOVNY_BOT_SQLITE_PATH=/opt/render/project/src/storage/crimlex.sqlite3`
6. copy initial legal JSON files into that folder once if needed.

After that, the app will read and write live data from the persistent location.

## Backups

The app now includes an admin export endpoint:

- `/admin/export-data`

It downloads a full JSON snapshot of the current data. Use it before major updates and regularly during real usage.

## Recommended practical path

If budget is zero:

1. deploy on Render Free for public access;
2. treat it as a demo link;
3. use admin export backups often.

If the site will be used by real students and teachers:

1. keep the same app;
2. move it to a paid instance with persistent disk;
3. keep exporting backups;
4. later migrate live data to SQLite or Postgres when needed.
