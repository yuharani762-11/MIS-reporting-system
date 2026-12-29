MIS REPORT APP (Python)

START (Windows)
1. Unzip the folder (right-click > Extract All).
2. Double-click START_APP.bat. The first time needs internet to get the libraries.
3. Your browser opens the app. Keep the black window open while you use it.
Or in PowerShell, inside this folder:
   python -m pip install -r requirements.txt
   python app.py

USE
Add files > check columns > Clean data > download reports > (optional) load into MySQL.

NOTES
- Works offline after the first install. Only this computer can open the page.
- Dates like 05/04/2025 are read as 5 April.
- Excel files made by the app show their totals when opened in Excel.
- MySQL loading needs MySQL Server running. It only replaces its own tables.

FILES
app.py = the web pages    mis_core.py = cleaning and reports    templates, static = the design
