# Fih-nance Attribution analysis Updater Public Link Setup

This folder is the deployable version of the updater.

## What This Gives You

Once hosted, anyone with the link can open the app from Mac or Windows:

```text
https://YOUR-HOST-NAME/wia-fihnance-qtr-update-7f4c29b8
```

The weird path keeps it out of casual view, but it is not a true login.

## Simple Hosting Option

Use a Python web host such as Render, Railway, Azure App Service, or an internal company server.

Recommended settings:

```text
Build command:
pip install -r requirements.txt

Start command:
HOST=0.0.0.0 python app.py
```

Environment variables:

```text
ACCESS_SLUG=wia-fihnance-qtr-update-7f4c29b8
```

The host will provide the public base URL. Add the private path to the end of it.

## Files Needed

Upload this whole folder:

```text
app.py
requirements.txt
Procfile
static/styles.css
```

## Important

This prototype stores uploaded files and generated workbooks on the server while it runs. For a production rollout, add company login and scheduled file cleanup.
