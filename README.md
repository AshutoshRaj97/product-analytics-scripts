# product-analytics-scripts

Two scripts for analysing user prompt behaviour in a product with AI-driven content generation flows.

---

## `prompt_analysis.py` — Prompt Clustering & Behaviour Analysis

Full ML pipeline for analysing user-submitted prompts. Outputs PNG charts and a PowerPoint report.

### What it does

1. **Dataset overview** — volume, null rates, prompt length distributions by flow type
2. **Intent clustering** — TF-IDF + K-Means on English prompts; silhouette-optimised k; non-English clustered by language group
3. **Upload type analysis** — how prompt content varies by uploaded asset type
4. **Prompt quality tiers** — vague/minimal vs. basic vs. detailed briefs
5. **Language detection** — language distribution across flows, localisation opportunity analysis
6. **Null prompt behaviour** — cross-tabs, time patterns, repeat submitters
7. **Document-pasting detection** — users pasting full docs into the text field
8. **User type segmentation** — Gmail vs. personal vs. company email classification
9. **Temporal patterns** — daily/weekly volume, new vs. returning user behaviour
10. **Anomaly detection** — URL-only prompts, code/JSON submissions, extremely long prompts
11. **PowerPoint report** — 14-slide deck with all charts, stat boxes, and UX recommendations

### Setup

```bash
pip install pandas numpy matplotlib seaborn scikit-learn langdetect python-pptx
```

### Configure

Edit the path constants at the top of `prompt_analysis.py`:

```python
DATA_PATH = "data.csv"       # path to your CSV
OUT_DIR   = "charts"         # chart output directory
PPTX_PATH = "prompt_analysis.pptx"
```

### Data format

The CSV must have these columns:
- `guide_id` — unique ID per submission (used for deduplication)
- `email` — user email address
- `input_prompt` — the text prompt submitted
- `flow_type` — e.g. `video`, `animation`
- `upload_type` — asset uploaded (or null for text-only)
- `timestamp` — ISO datetime

### Internal user filter

The script excludes rows where `email` ends in `@your-company.com` from the main analysis. Update this filter:

```python
internal_mask = raw.email.fillna('').str.lower().str.endswith('@your-company.com')
```

### Run

```bash
python3 prompt_analysis.py
```

---

## `funnel_visualization.jsx` — React Funnel Chart

Interactive React component (using Recharts) visualising a two-part funnel:
1. **Overall funnel** — request → style selection → output created → exported
2. **Style selection split** — comparing guide volumes and conversion rates between users who selected a style vs. those who skipped

### Setup

```bash
npm install recharts
```

### Customise

Replace the `funnelData` and `styleData` arrays at the top of `funnel_visualization.jsx` with your actual funnel metrics. The example values are illustrative.

```jsx
const funnelData = [
  { step: "FlowStarted",    guides: YOUR_VALUE, pct: 100,  color: "#6366f1" },
  { step: "StepCompleted",  guides: YOUR_VALUE, pct: XX.X, color: "#818cf8" },
  { step: "OutputCreated",  guides: YOUR_VALUE, pct: XX.X, color: "#a78bfa" },
  { step: "Exported",       guides: YOUR_VALUE, pct: XX.X, color: "#c4b5fd" },
];
```
