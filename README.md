## Google Maps Automation (LogiNext QA Case Study)

This script automates Google Maps to fetch driving directions from your home to `91 Springboard, Vikhroli, Mumbai`, saves the turn-by-turn instructions to an Excel file, and captures a screenshot of the route.

### Prerequisites
- Python 3.9+
- Google Chrome browser installed
- ChromeDriver is automatically managed by Selenium 4 when using a recent Chrome

### Install
```bash
pip install -r requirements.txt
```

### Usage
Edit your start address inline or pass via CLI:

```bash
python maps_automation.py --start "<Your Home Address>" --dest "91 Springboard, Vikhroli, Mumbai"
```

Outputs generated in the project directory:
- `driving_instructions.xlsx`
- `maps_screenshot.png`

### Notes
- Script forces English UI for more stable selectors.
- If Google changes the UI, the script uses multiple fallbacks and explicit waits.
- You can run headless by uncommenting the `--headless=new` option in `setup_driver()`.


