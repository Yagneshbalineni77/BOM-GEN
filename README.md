# BOM Generator

A Flask web app and command-line tool for generating Excel BOMs from uploaded D&E workbooks. It can run locally, on a local network, or as a hosted service on Render. D&E-only generation does not require PostgreSQL.

## Included runtime files

Keep these files together in the project folder:

- `app.py` and `generate_bom.py`
- `Master_BOM_Template.xlsx`
- `MY Revised cutlist.xlsx` (preferred) or `cutlist_master.xlsx`
- `requirements.txt`

The template and cutlist are internal runtime assets and are included in the private repository. Uploaded customer D&E files, generated workbooks, `.env`, and virtual environments are excluded from Git.

## Local setup

Use Python 3.9 or newer. From the project folder:

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
```

Edit `.env` and set `APP_ACCESS_PASSWORD` to a shared access password. Start the website on your computer:

```bash
WEB_HOST=127.0.0.1 PORT=5001 ./venv/bin/python app.py
```

Open <http://127.0.0.1:5001>.

To make it reachable from other devices on the same network, start it with:

```bash
WEB_HOST=0.0.0.0 PORT=5001 ./venv/bin/python app.py
```

Then open `http://YOUR_COMPUTER_LAN_IP:5001` on a device on the same network. Keep the shared password set when exposing the app to a network.

## Direct command-line generation

The CLI works from any current directory; it reads the bundled template and cutlist from the project folder and writes the result to the current directory. Use `--no-database` for generation from D&E workbooks:

```bash
source "/path/to/bom_generator/venv/bin/activate"
python "/path/to/bom_generator/generate_bom.py" "Product Name" \
  --sku SKU_PREFIX \
  --product-type "Bed Side Table" \
  --no-database \
  --dne-wood "/path/to/sheesham-wood.xlsx" \
  --dne-teak "/path/to/teak-wood.xlsx" \
  --dne-veneer "/path/to/sheesham-veneer.xlsx" \
  --dne-teak-veneer "/path/to/teak-veneer.xlsx"
```

Omit options for variants you do not have. Add `--pkg "/path/to/packaging.xlsx"` when needed. `--woods` and `--colors` can override automatic variant selection. The generated `*_Final_BOM.xlsx` file is saved in the directory where the command is run.

For database mode, set `DB_HOST`, `DB_PORT`, `DB_NAME`, `DB_USER`, and `DB_PASSWORD` in the environment and omit `--no-database`. No database password is stored in the code.

## Push to a private GitHub repository

In GitHub, create an empty **private** repository. Do not initialize it with a README or license if this folder will be its first commit. In Terminal, go to this project folder and run:

```bash
cd "/Users/rohithkodali/.gemini/antigravity/scratch/bom_generator"
git init
git branch -M main
git add app.py generate_bom.py requirements.txt Procfile render.yaml README.md setup_instructions.md run.sh .gitignore .env.example schema.sql insert_data.sql templates/index.html templates/login.html static/styles.css Master_BOM_Template.xlsx "MY Revised cutlist.xlsx"
git status --short
git commit -m "Prepare BOM generator for web and CLI"
git remote add origin https://github.com/YOUR_GITHUB_NAME/YOUR_REPOSITORY.git
git push -u origin main
```

Replace the remote URL with the URL shown by GitHub. Before committing, confirm `git status --short` does not list `.env`, `venv/`, uploaded D&E files, or generated `*_Final_BOM.xlsx` files. The two template/cutlist Excel files are intentionally included because the app needs them at runtime.

If this folder already has a Git repository, keep its existing history and remote: use `git status`, add the files, commit, and push instead of running `git init` or adding another remote.

## Host the browser app on Render

GitHub Pages serves static sites and cannot run this Flask application. Use the included `render.yaml` with Render:

1. Push the private repository to GitHub.
2. In Render, create a **Blueprint** and connect the private GitHub repository.
3. Review the `bom-generator` web service from `render.yaml` and deploy it.
4. In the Render service settings, set `APP_ACCESS_PASSWORD` to a strong shared password. The `sync: false` setting keeps the secret out of Git.
5. Open the Render URL and generate a workbook with copies of the applicable D&E files.

The web service runs in D&E-only mode, uses the committed template and cutlist assets, and does not require PostgreSQL. The app accepts `.xlsx` and `.xls` D&E workbooks and an optional packaging BOM.

## Update the hosted version

After editing code or templates:

```bash
git add app.py generate_bom.py requirements.txt Procfile render.yaml README.md setup_instructions.md run.sh templates static
git commit -m "Describe the BOM generator update"
git push
```

Render redeploys the connected branch after the push. Keep `APP_ACCESS_PASSWORD` and any database credentials in Render's environment settings, never in Git.
