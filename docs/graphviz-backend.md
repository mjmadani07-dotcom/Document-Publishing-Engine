# Optional process-flow graph backend

The experimental backend is graphviz_backend.py alongside converter.py. The main entrypoint remains unchanged for CLI and Spyder; keep both Python files in the same folder. It works offline when Graphviz is installed locally and dot is on PATH. It requires dot support for JSON output and png:cairo; Python Pillow is already a runtime dependency. No network service is involved.

Check local installation with `dot -V`. On Windows, test the installed Graphviz build and the configured Persian font (B Nazanin by default); installation and PATH changes are not performed automatically. The CI job installs Graphviz and public system fonts on the disposable runner.

The backend initially supports compatible explicit process_flow graphs with TB/LR, branches/merges/cycles and basic directed edge styles. Unsupported shapes/attributes, groups/lanes/notes/ranks, too-large graphs or missing backend fall back to the existing renderer and report why. The graph image is not editable in Word. A strict math pass does not imply graph visual acceptance. Use report mode and visual inspection together; graphviz_png is expected for supported test diagrams. No claim is made for all DSL constructs.

Development test command: `python -m unittest discover -s tests -p 'test_*.py' -v`. The Graphviz-specific tests are skipped if dot is missing; the fallback test is still exercised. See reports/process-graphviz-initial.md.
