# CatatRetur

Web app for recording customer returns (BAST barang retur). Same setup as StokPas:
the page (`index.html`) runs on GitHub Pages, and `Code.gs` (Apps Script, bound to the CatatRetur sheet) reads and writes the sheet.

Live app: https://spvgudangptkpi-blip.github.io/catatretur/

## What it does
- **Form Retur**: the same fields as the `Template` tab. Tgl Form Retur, No Form Retur, Customer (from `List Barang & Cust` column D), No NRB,
  then item lines: Nama Barang (column A, Kode filled in from column B), Alasan Retur, Qty, Size, Keterangan, Gudang.
  Keterangan and Gudang options are read from the dropdowns on `Template` G14 and H14, so changing those dropdowns changes the app.
  The draft is kept on the phone until it's saved.
- **Save** writes one row to `List All` (first row with B to E empty, so the pre-numbered "No" column is kept) with checkboxes in F to H,
  plus "Diinput Oleh" and "Waktu Input" in I and J, and one row per item to `List Detail`. A No Form Retur can only be saved once.
- **Daftar Retur**: all forms, newest first, with search and filters. Tap a form to see its items, tick Checklist Dhiba / BAS ke Finance /
  Checklist Syifa (writes to the sheet), or print the BAST in the Template layout.

## Setup (one time)
1. Access: `ALLOW_ANYONE = true` in Code.gs lets anyone who signs in with Google use the app (their email is recorded with each form).
   To limit it, set it to `false` and add a tab `Users`: `Email` in A1, then one allowed Google account per row. The script owner is always allowed.
2. Extensions > Apps Script. Replace the contents of `Code.gs` with this repo's `Code.gs`. Save.
3. Project Settings (gear) > Script properties > Add `OAUTH_CLIENT_ID` =
   `504185838603-hnatj6j8iaqldfai0uv8p1l3jgrs5v6l.apps.googleusercontent.com` (the same Google sign-in client as StokPas;
   it already allows `https://spvgudangptkpi-blip.github.io`).
4. Optional check: choose `testSetup` in the toolbar, click Run, allow access, and read the execution log.
5. Deploy > New deployment > Web app. Execute as **Me**, Who has access **Anyone**. Deploy, allow permissions, copy the URL ending in `/exec`.
6. In `index.html`, paste that URL into `API_URL` near the top of the script (or send it to Claude).

## Later changes
- Server: paste the new `Code.gs`, then Deploy > Manage deployments > Edit > Version: New version > Deploy. The URL stays the same.
- Page: commit the new `index.html`. Pages updates in a minute or two.
- Names on the printed BAST: `SIGN` near the top of the script in `index.html`.
