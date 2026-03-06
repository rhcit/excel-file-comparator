## Cursor Cloud specific instructions

This is a Python Tkinter desktop GUI application (Excel File Comparator). Single-service, no backend/database dependencies.

### Running the application

- `python3 excel_compare.py` — launches the GUI (requires a display server)
- On headless environments, start Xvfb first: `Xvfb :99 -screen 0 1920x1080x24 &` then `export DISPLAY=:99`
- `python3-tk` system package must be installed (`sudo apt-get install python3-tk`)

### Testing

- `python3 test_installation.py` — verifies all imports, Excel read/write, and GUI creation (pipe `echo ""` to stdin to avoid the `input()` prompt at the end)
- `python3 create_sample_files.py` — generates 3 sample `.xlsx` files in the workspace root for manual testing
- No automated test suite or linter is configured in this project

### Gotchas

- The `test_installation.py` script calls `input()` at the end; pipe stdin or use `echo "" |` to avoid hanging
- `tkinter-tooltip` is pinned to `2.1.0` in `requirements.txt`; other packages use minimum-version constraints
- Sample files are generated in the current working directory; run `create_sample_files.py` from `/workspace`
