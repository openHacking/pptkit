# Additional core properties in LibreOffice Impress

LibreOffice 26.8.2.2 (build `9dea406ab7695df6325b11b0e19fdca8db4b7276`) resaved a fresh one-slide PPTX and a source-edited copy three times each in headless mode. Each conversion used a fresh profile, taking the preceding output as input. The [eight observations](additional-core-properties-libreoffice.json) include source and output SHA-256 digests.

| Property | Fresh control | Edited copy | Rounds 1–3 |
| --- | --- | --- | --- |
| Category | Design & QA | Review &lt;B&gt; | Both retained |
| Content status | Draft | Approved | Both retained |
| Identifier | `0007` | `0008` | Both retained |
| Last modified by | Reviewer A | Reviewer B | Both retained |
| Version | `01.00` | `02.00` | Both retained |
| Last printed (UTC) | `2024-02-29T10:20:30.123Z` | `2025-01-02T03:04:05.456Z` | First save removed the fractions in both branches. Later saves retained whole seconds. |

No duplicate target property appeared. The two inputs contain different nonzero fractions. The independent reader verified both before conversion. This sample establishes neither interactive editing nor PowerPoint behavior.

Run `pnpm build`, then `python3 scripts/research/probe-additional-core-properties.py --soffice /path/to/soffice`. The [probe](../../scripts/research/probe-additional-core-properties.py) creates local artifacts under `.tmp/additional-core-properties/`. It checks ZIP uniqueness and CRC, the internal package relationship, content type, property namespaces and scalar cardinality using Python ZIP/XML readers. Compare the parsed fields across runs. Native serialization can change package hashes.
