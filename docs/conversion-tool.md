# Conversion tool contract — public baseline

Converter: root converter.py, v12.2.3 baseline, public blob db49ce70f190d66966b1be9a36dc7d39aa1bfdef. Configuration: root document_config.json, blob 4c044bb39cb29b65f23f99157a2c29f19bb82dd7. The earlier DocForge candidate contract identified a different converter; this contract does not certify integration or visual fidelity.

Use Python 3.12 where available, python-docx, markdown-it-py, Pillow, lxml, mdit-py-plugins, matplotlib and Pandoc on PATH. Windows-only Word COM and fonts are optional environment dependencies, not bundled. Dependency versions and compatibility matrix remain to be established. No GUI or API key is required for direct CLI conversion.

Preflight:
```sh
python converter.py INPUT.md --config document_config.json --profile technical --preflight-only --no-word-postprocess --no-repair-corrupted-latex-escapes
```
Conversion:
```sh
python converter.py INPUT.md --output NEW_OUTPUT.docx --config document_config.json --profile technical --strict-math --no-word-postprocess --no-repair-corrupted-latex-escapes
```

Use a new writable output directory. Inspect local image/logo/font references; never run untrusted input/config with unauthorized assets. Preserve relative image resolution. Do not install dependencies without permission or enable Word COM without authorized Windows availability. Check actual exit status, output and diagram report. Successful preflight or conversion does not establish semantic/visual fidelity. Do not publish partial files on failure. Report actual equation counts, including zero. Word/PDF visual acceptance remains pending.
