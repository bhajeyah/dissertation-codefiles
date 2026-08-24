This script extracts life-history and size traits for elasmobranchs (sharks) using multiple online resources.

Sources attempted (in order):
- FishBase via rOpenSci API: https://fishbase.ropensci.org (primary for species metrics)
- FishBase HTML summary pages: https://www.fishbase.se (fallback for Max length/weight)
- Sharkipedia species pages: https://sharkipedia.org (for reproductive metrics; HTML fallback)
 - GBIF species match for authoritative taxonomic citation: https://www.gbif.org
 - IUCN Red List API (conservation status, population trend, generation length) — requires an API token: https://apiv3.iucnredlist.org

Usage
------
1. Install dependencies: `pip install -r requirements.txt`
2. Run: `python fishdata_requests.py`
	- To include IUCN data, set an environment variable `IUCN_TOKEN` with your API token before running.
3. Output: `shark_life_history_output.csv` with a `Sources` column mapping fields to the URL used.

Notes
-----
- APIs and HTML structure change over time; this script uses best-effort fallbacks and may need adjustments if providers change their pages or JSON schemas.
- For authoritative or high-throughput work, obtaining direct API access or bulk datasets (FishBase downloads, or contacting Sharkipedia maintainers) is recommended.
 - The script records source URLs per field in the `Sources` column. When IUCN is used, set `IUCN_TOKEN` as an environment variable (Linux/macOS example):

```
export IUCN_TOKEN=your_token_here
python fishdata_requests.py
```

Windows PowerShell:

```powershell
$env:IUCN_TOKEN = 'your_token_here'
python fishdata_requests.py
```