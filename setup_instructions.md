# Setup quick reference

See [README.md](README.md) for the full local, LAN, command-line, GitHub, and Render setup.

## Start the local website

```bash
WEB_HOST=0.0.0.0 PORT=5001 ./venv/bin/python app.py
```

Use `http://127.0.0.1:5001` on this computer, or `http://YOUR_COMPUTER_LAN_IP:5001` from another device on the same network.

## Generate directly from the command line

```bash
./venv/bin/python generate_bom.py "Product Name" \
  --sku SKU_PREFIX \
  --product-type "Bed Side Table" \
  --no-database \
  --dne-wood "/path/to/sheesham-wood.xlsx"
```

Add the applicable `--dne-teak`, `--dne-veneer`, `--dne-teak-veneer`, and `--pkg` options as needed. The project template and cutlist are loaded relative to the generator file; the output workbook is saved in the current directory.

## Protect secrets and source workbooks

Keep `.env`, uploaded D&E workbooks, generated BOMs, and virtual environments out of Git. The private repository intentionally includes `Master_BOM_Template.xlsx` and `MY Revised cutlist.xlsx`, which are required runtime assets.
