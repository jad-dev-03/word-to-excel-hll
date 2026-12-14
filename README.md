1. With Python 3.11+, install dependencies with `pip install -r requirements.txt`.
2. Run the offline app with `python app.py`; it supports labelled-paragraph and two-column English | हिन्दी Word layouts.
3. Answer keys may use a two-column Q. No. | Answer table or numbered entries such as `1 – A`, `11 – C`, and `100 – D` in a table or body paragraph. Browse for the paper/key/output, choose Level and option-cell locking, then review warnings and the layout shown in the status line.
Package the app: `pyinstaller --onefile --windowed --name MCQConverter app.py`

Manual GUI checklist:
1. Run conversions using both a labelled-paragraph layout and a two-column table layout.
2. Open each xlsx and confirm the selected Level, locked option-cell text prefixes, and output status layout.
