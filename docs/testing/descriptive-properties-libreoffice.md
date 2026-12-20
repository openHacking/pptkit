# Manager and template name in LibreOffice Impress

LibreOffice 26.8.2.2 (build `9dea406ab7695df6325b11b0e19fdca8db4b7276`) resaved two one-slide files three times each in headless mode. One came from fresh export. Parser edited the three properties on that source to produce the second file. Each conversion used a separate user profile and the previous output as input.

| Extended property | Original and three resaves | Edited and three resaves |
| --- | --- | --- |
| Manager | Reviewer A | Reviewer B |
| Template | Blue & Gold.potx | Second.potx |
| Company | Studio A | Studio B |

The [eight ZIP/XML inventories](descriptive-properties-libreoffice.json) show the same three values within each branch and no duplicate target. This checks the names stored in `docProps/app.xml`. Neither sample needs a template file. Applying a template, interactive property editing and PowerPoint behavior remain unverified.

Run `pnpm build` followed by `python3 scripts/research/probe-additional-core-properties.py --extended --soffice /path/to/soffice`. The [probe](../../scripts/research/probe-additional-core-properties.py) checks ZIP integrity and unique entries, the internal package relationship, content type, property namespace, cardinality and input values independently of Parser. The JSON records SHA-256 digests for each file. Native output bytes may vary across runs. The generated files stay under `.tmp/descriptive-properties/`.
