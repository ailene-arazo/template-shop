# Products

Each product has its own folder:

```
<product>/
  build.py         ← builds the .xlsx files (python <product>/build.py)
  dist/            ← files to upload/sell (blank + SAMPLE)
  screens/         ← real Excel screenshots (for listing images)
  listing/
    listing.html   ← listing image designs
    images/        ← exported PNGs for Gumroad/Etsy
    gumroad-listing.md, buyer-guide.md
```

## Shared tools (`_shared/`)
| Script | What it does |
|---|---|
| `ubewise_xlsx.py` | Ubewise styles for spreadsheets (colors, headers, tiles, Start Here tab) |
| `excel_check.py <file> [Sheet!A1 …]` | Opens the file in real Excel, recalculates, reports formula errors |
| `excel_snap.py <file> <out> "Sheet!A1:M40=name" …` | Takes real Excel screenshots of ranges |
| `export_listing.py <listing.html> <out>` | Exports each listing slide to PNG |

## Rebuild a product end to end
```
python ideas/template-shop/products/bir-tax-tracker/build.py
python ideas/template-shop/products/_shared/excel_check.py ideas/template-shop/products/bir-tax-tracker/dist/Ubewise_Freelancer_Tax_Tracker_PH_SAMPLE.xlsx
python ideas/template-shop/products/_shared/excel_snap.py <SAMPLE.xlsx> <product>/screens "Dashboard!A1:N27=dashboard" ...
python ideas/template-shop/products/_shared/export_listing.py <product>/listing/listing.html <product>/listing/images
```
