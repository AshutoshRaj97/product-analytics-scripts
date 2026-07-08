#!/usr/bin/env python3
"""
Product Prompt Analysis
Full analysis: dataset overview, clustering, language, UX patterns, anomalies.
Outputs: PNG charts + prompt_analysis.pptx
"""

# ─────────────────────────────────────────────────────────────────────────────
# 0. INSTALL DEPENDENCIES
# ─────────────────────────────────────────────────────────────────────────────
import subprocess, sys

def pip_install(pkg):
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

for pkg in ["langdetect", "scikit-learn", "python-pptx", "matplotlib", "seaborn", "pandas", "numpy"]:
    try:
        __import__(pkg.replace("-", "_").split("==")[0])
    except ImportError:
        pip_install(pkg)

# ─────────────────────────────────────────────────────────────────────────────
# 1. IMPORTS
# ─────────────────────────────────────────────────────────────────────────────
import os, re, json, warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import seaborn as sns
from io import BytesIO
from collections import Counter, defaultdict
from langdetect import detect, DetectorFactory, LangDetectException
DetectorFactory.seed = 42
warnings.filterwarnings('ignore')

from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.cluster import KMeans
from sklearn.metrics import silhouette_score
from sklearn.preprocessing import normalize

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ─────────────────────────────────────────────────────────────────────────────
# PATHS
# ─────────────────────────────────────────────────────────────────────────────
DATA_PATH  = "data.csv"
OUT_DIR    = "charts"
PPTX_PATH  = "prompt_analysis.pptx"
os.makedirs(OUT_DIR, exist_ok=True)

# ─────────────────────────────────────────────────────────────────────────────
# DESIGN SYSTEM
# ─────────────────────────────────────────────────────────────────────────────
BG       = "#F5F4F1"
DARK     = "#1C2130"
SEC      = "#5A6070"
MUTED    = "#9A9890"
BLUE     = "#2A5F7A"
GREEN    = "#4A7A5C"
RED      = "#8A4A3A"
OLIVE    = "#7A6A3A"
LT_BLUE  = "#D6E8F0"
LT_GRN   = "#D8EBE0"
LT_RED   = "#F0DDD8"
LT_WARM  = "#E0DDD8"
VID_CLR  = "#2A5F7A"
ANIM_CLR = "#4A7A5C"

CHART_DPI = 150

def hex2rgb(h):
    h = h.lstrip('#')
    return RGBColor(int(h[0:2],16), int(h[2:4],16), int(h[4:6],16))

def set_chart_style(fig, ax=None):
    fig.patch.set_facecolor(BG)
    if ax:
        ax.set_facecolor(BG)
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        ax.spines['left'].set_color('#CCCCCC')
        ax.spines['bottom'].set_color('#CCCCCC')
        ax.tick_params(colors=SEC, labelsize=9)
        ax.xaxis.label.set_color(SEC)
        ax.yaxis.label.set_color(SEC)
        ax.title.set_color(DARK)

def save_chart(fig, name):
    path = os.path.join(OUT_DIR, name)
    fig.savefig(path, dpi=CHART_DPI, bbox_inches='tight', facecolor=BG)
    plt.close(fig)
    return path

def fig_to_buf(fig):
    buf = BytesIO()
    fig.savefig(buf, format='png', dpi=CHART_DPI, bbox_inches='tight', facecolor=BG)
    buf.seek(0)
    plt.close(fig)
    return buf

# ─────────────────────────────────────────────────────────────────────────────
# 2. LOAD & PRE-PROCESS
# ─────────────────────────────────────────────────────────────────────────────
print("Loading data...")
raw = pd.read_csv(DATA_PATH)
print(f"  Raw rows: {len(raw)}")

# Separate internal users (exclude from main analysis)
internal_mask = raw.email.fillna('').str.lower().str.endswith('@your-company.com')
df_internal = raw[internal_mask].copy()
df_raw      = raw[~internal_mask].copy()
print(f"  Internal rows (excluded): {len(df_internal)}")

# Deduplicate on guide_id (keep first)
dupes_before = df_raw.duplicated(subset='guide_id').sum()
df = df_raw.sort_values('timestamp').drop_duplicates(subset='guide_id', keep='first').reset_index(drop=True)
print(f"  Duplicate guide_ids removed: {dupes_before}")
print(f"  Clean rows: {len(df)}")

# Null/empty prompt flag
df['is_null_prompt'] = df.input_prompt.isna() | (df.input_prompt.str.strip() == '')
df['prompt_clean']   = df.input_prompt.where(~df.is_null_prompt, other=None)

# Parse timestamp
df['ts'] = pd.to_datetime(df.timestamp, utc=True, errors='coerce')
df['date'] = df.ts.dt.date

# Prompt word count
df['word_count'] = df.prompt_clean.fillna('').str.split().str.len()
df['char_count'] = df.prompt_clean.fillna('').str.len()

WORD_BUCKETS = [(0,3,'0–3'),(4,10,'4–10'),(11,30,'11–30'),(31,100,'31–100'),(101,300,'101–300'),(301,99999,'300+')]

def word_bucket(n):
    for lo, hi, label in WORD_BUCKETS:
        if lo <= n <= hi:
            return label
    return '300+'

df['word_bucket'] = df.word_count.apply(word_bucket)

# Subsets
df_vid  = df[df.flow_type == 'video'].copy()
df_anim = df[df.flow_type == 'animation'].copy()

print(f"\n  Video rows:     {len(df_vid)}")
print(f"  Animation rows: {len(df_anim)}")
print(f"  Null prompts:   {df.is_null_prompt.sum()} ({df.is_null_prompt.mean():.1%})")

# ─────────────────────────────────────────────────────────────────────────────
# 3. LANGUAGE DETECTION
# ─────────────────────────────────────────────────────────────────────────────
print("\nDetecting languages...")

LANG_NAMES = {
    'en':'English','es':'Spanish','fr':'French','de':'German','it':'Italian',
    'pt':'Portuguese','zh-cn':'Chinese (Simplified)','zh-tw':'Chinese (Traditional)',
    'ko':'Korean','ja':'Japanese','ru':'Russian','ar':'Arabic','nl':'Dutch',
    'pl':'Polish','tr':'Turkish','sv':'Swedish','da':'Danish','fi':'Finnish',
    'no':'Norwegian','id':'Indonesian','hi':'Hindi','th':'Thai','vi':'Vietnamese',
    'uk':'Ukrainian','cs':'Czech','ro':'Romanian','hu':'Hungarian','sk':'Slovak',
    'he':'Hebrew','fa':'Persian','bn':'Bengali',
}

def detect_lang(text):
    if not isinstance(text, str) or len(text.strip()) < 8:
        return 'undetermined'
    try:
        return detect(text)
    except LangDetectException:
        return 'undetermined'

# Cache to avoid re-running
lang_cache_path = "/tmp/ctv_lang_cache.json"
if os.path.exists(lang_cache_path):
    with open(lang_cache_path) as f:
        lang_cache = json.load(f)
else:
    lang_cache = {}

detected = []
for i, (idx, row) in enumerate(df.iterrows()):
    if i % 500 == 0:
        print(f"  {i}/{len(df)}", end='\r')
    key = str(row.get('guide_id', ''))
    if key in lang_cache:
        detected.append(lang_cache[key])
    else:
        lang = detect_lang(row.prompt_clean)
        lang_cache[key] = lang
        detected.append(lang)

df['lang'] = detected
with open(lang_cache_path, 'w') as f:
    json.dump(lang_cache, f)

print(f"\n  Languages detected. Top: {Counter(df[~df.is_null_prompt].lang).most_common(5)}")

# Re-slice after all columns added
df_vid  = df[df.flow_type == 'video'].copy()
df_anim = df[df.flow_type == 'animation'].copy()

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 1: DATASET OVERVIEW
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 1: Dataset Overview ===")

def section1_stats(sub, label):
    total = len(sub)
    unique_users = sub.email.nunique()
    null_ct = sub.is_null_prompt.sum()
    null_rt = null_ct / total if total else 0
    print(f"  {label}: {total} prompts, {unique_users} users, {null_ct} null ({null_rt:.1%})")
    return {'total': total, 'unique_users': unique_users, 'null_count': null_ct, 'null_rate': null_rt}

stats_vid  = section1_stats(df_vid, 'Video')
stats_anim = section1_stats(df_anim, 'Animation')
stats_all  = section1_stats(df, 'Combined')

# Prompt length distribution chart
bucket_order = [b[2] for b in WORD_BUCKETS]
vid_buck  = df_vid.word_bucket.value_counts().reindex(bucket_order, fill_value=0)
anim_buck = df_anim.word_bucket.value_counts().reindex(bucket_order, fill_value=0)

fig, ax = plt.subplots(figsize=(9, 4))
set_chart_style(fig, ax)
x = np.arange(len(bucket_order))
w = 0.38
bars1 = ax.bar(x - w/2, vid_buck.values,  w, label='Video',     color=VID_CLR,  alpha=0.85)
bars2 = ax.bar(x + w/2, anim_buck.values, w, label='Animation', color=ANIM_CLR, alpha=0.85)
ax.set_xticks(x); ax.set_xticklabels(bucket_order)
ax.set_xlabel('Prompt length (words)'); ax.set_ylabel('Count')
ax.set_title('Prompt Length Distribution: Video vs Animation', fontsize=13, fontweight='bold', color=DARK)
ax.legend(fontsize=10)
for bar in bars1:
    ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+5, str(int(bar.get_height())),
            ha='center', va='bottom', fontsize=8, color=DARK)
for bar in bars2:
    ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+5, str(int(bar.get_height())),
            ha='center', va='bottom', fontsize=8, color=DARK)
plt.tight_layout()
CHART_S1_LEN = save_chart(fig, 'S1_prompt_length_dist.png')
print(f"  Saved {CHART_S1_LEN}")

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 2: INTENT / THEME CLUSTERING
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 2: Intent / Theme Clustering ===")

STOPWORDS = set("""
a about above after again against all also am an and any are aren't as at be because been before
being below between both but by can can't cannot could couldn't did didn't do does doesn't doing
don't down during each few for from further get got had hadn't has hasn't have haven't having he
he'd he'll he's her here here's hers herself him himself his how how's i i'd i'll i'm i've if in
into is isn't it it's its itself let's me more most mustn't my myself no nor not of off on once
only or other ought our ours ourselves out over own same shan't she she'd she'll she's should
shouldn't so some such than that that's the their theirs them themselves then there there's these
they they'd they'll they're they've this those through to too under until up very was wasn't we
we'd we'll we're we've were weren't what what's when when's where where's which while who who's
whom why why's will with won't would wouldn't you you'd you'll you're you've your yours yourself
yourselves please create make add show using want need help video animation demo guide
""".split())

def clean_for_clustering(text):
    if not isinstance(text, str): return ''
    text = text.lower()
    text = re.sub(r'https?://\S+', ' ', text)
    text = re.sub(r'[^\w\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    words = [w for w in text.split() if w not in STOPWORDS and len(w) > 1]
    return ' '.join(words)

def best_kmeans(X, k_range=(5, 10)):
    """Pick best k by silhouette score, return (labels, k, score)."""
    best_k, best_score, best_labels = k_range[0], -1, None
    for k in range(k_range[0], k_range[1]+1):
        if X.shape[0] < k * 2:
            break
        km = KMeans(n_clusters=k, random_state=42, n_init=10)
        labels = km.fit_predict(X)
        if len(set(labels)) < 2:
            continue
        score = silhouette_score(X, labels, sample_size=min(2000, X.shape[0]))
        if score > best_score:
            best_score, best_k, best_labels = score, k, labels
    return best_labels, best_k, best_score

def top_terms_per_cluster(tfidf_matrix, vectorizer, labels, n=8):
    vocab = vectorizer.get_feature_names_out()
    result = {}
    for c in sorted(set(labels)):
        mask = labels == c
        mean_vec = tfidf_matrix[mask].mean(axis=0).A1
        top_idx = mean_vec.argsort()[::-1][:n]
        result[c] = [vocab[i] for i in top_idx]
    return result

def cluster_representatives(df_sub, labels, n=5):
    result = {}
    for c in sorted(set(labels)):
        idx = np.where(labels == c)[0]
        samp = df_sub.iloc[idx[:n]].input_prompt.fillna('').tolist()
        result[c] = [s[:180] + ('…' if len(s)>180 else '') for s in samp if s.strip()]
    return result

def run_clustering(df_sub, label, k_range=(5,10), min_words=1):
    """Returns cluster info dict."""
    sub = df_sub[~df_sub.is_null_prompt & (df_sub.word_count >= min_words)].copy()
    if len(sub) < 20:
        return None
    sub['cleaned'] = sub.input_prompt.apply(clean_for_clustering)
    sub = sub[sub.cleaned.str.strip() != ''].reset_index(drop=True)

    tfidf = TfidfVectorizer(max_features=2000, ngram_range=(1,2), min_df=2)
    X = tfidf.fit_transform(sub.cleaned)

    labels, k, score = best_kmeans(X, k_range)
    if labels is None:
        return None

    terms    = top_terms_per_cluster(X, tfidf, labels)
    examples = cluster_representatives(sub, labels)
    cluster_sizes = Counter(labels)

    print(f"  {label}: k={k}, silhouette={score:.3f}")
    return {
        'df': sub,
        'labels': labels,
        'k': k,
        'silhouette': score,
        'terms': terms,
        'examples': examples,
        'sizes': cluster_sizes,
    }

# Video — English prompts
df_vid_en = df_vid[df_vid.lang == 'en'].copy()
print(f"\nVideo English prompts: {len(df_vid_en)}")
vid_cluster_info = run_clustering(df_vid_en, "Video (English)", k_range=(6,10))

# Animation — English prompts (>5 words only for main clustering)
df_anim_en       = df_anim[df_anim.lang == 'en'].copy()
df_anim_minimal  = df_anim_en[df_anim_en.word_count <= 5]
df_anim_cluster  = df_anim_en[df_anim_en.word_count > 5]
print(f"\nAnimation English prompts: {len(df_anim_en)} ({len(df_anim_minimal)} minimal ≤5w, {len(df_anim_cluster)} for clustering)")
anim_cluster_info = run_clustering(df_anim_cluster, "Animation (English, >5w)", k_range=(5,10))

# Non-English: by language group
non_en_vid  = df_vid[df_vid.lang.notna() & (df_vid.lang != 'en') & (df_vid.lang != 'undetermined') & ~df_vid.is_null_prompt]
non_en_anim = df_anim[df_anim.lang.notna() & (df_anim.lang != 'en') & (df_anim.lang != 'undetermined') & ~df_anim.is_null_prompt]

def non_english_clusters(df_ne, label):
    result = {}
    lang_counts = df_ne.lang.value_counts()
    big_langs   = lang_counts[lang_counts > 30].index.tolist()
    for lg in big_langs:
        sub = df_ne[df_ne.lang == lg].copy()
        info = run_clustering(sub, f"{label} [{lg}]", k_range=(3,6))
        if info:
            result[lg] = info
    other_sub = df_ne[~df_ne.lang.isin(big_langs)].copy()
    if len(other_sub) >= 20:
        info = run_clustering(other_sub, f"{label} [non-EN other]", k_range=(3,6))
        if info:
            result['other'] = info
    return result

print("\nNon-English clustering...")
ne_vid_clusters  = non_english_clusters(non_en_vid,  "Video")
ne_anim_clusters = non_english_clusters(non_en_anim, "Animation")

def theme_label(terms):
    """Human-readable label from top terms."""
    return ' · '.join(terms[:5]).title()

def chart_clusters(cluster_info, title, color, fname):
    if not cluster_info:
        return None
    k = cluster_info['k']
    sizes = cluster_info['sizes']
    terms = cluster_info['terms']
    labels_text = [theme_label(terms[c]) for c in range(k)]
    counts = [sizes[c] for c in range(k)]
    # sort by size
    order = sorted(range(k), key=lambda c: counts[c], reverse=True)
    fig, ax = plt.subplots(figsize=(8, max(3, k*0.5)))
    set_chart_style(fig, ax)
    y = np.arange(k)
    bars = ax.barh([labels_text[o] for o in order], [counts[o] for o in order], color=color, alpha=0.85)
    ax.bar_label(bars, padding=4, color=DARK, fontsize=9)
    ax.set_title(title, fontsize=12, fontweight='bold', color=DARK, pad=8)
    ax.set_xlabel('Prompt count')
    plt.tight_layout()
    return save_chart(fig, fname)

CHART_VID_CLUSTERS  = chart_clusters(vid_cluster_info,  'Video Flow — Intent Clusters (English)',
                                     VID_CLR,  'S2_vid_clusters.png')
CHART_ANIM_CLUSTERS = chart_clusters(anim_cluster_info, 'Animation Flow — Intent Clusters (English, >5 words)',
                                     ANIM_CLR, 'S2_anim_clusters.png')

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 3: VIDEO UPLOAD TYPE ANALYSIS
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 3: Video Upload Type Analysis ===")

df_vid_up = df_vid.copy()
df_vid_up['upload_clean'] = df_vid_up.upload_type.fillna('None / Text-only')

upload_counts = df_vid_up.upload_clean.value_counts()
upload_pct    = (upload_counts / len(df_vid_up) * 100).round(1)
print("  Upload type distribution:")
for k, v in upload_counts.items():
    print(f"    {k}: {v} ({upload_pct[k]}%)")

# Null prompt rate per upload type
null_by_upload = df_vid_up.groupby('upload_clean')['is_null_prompt'].mean().mul(100).round(1)
print(f"\n  Null prompt rate by upload type:\n{null_by_upload}")

# Cross-tab: upload_type vs word_bucket
crosstab = pd.crosstab(df_vid_up.upload_clean, df_vid_up.word_bucket)[bucket_order]
print(f"\n  Upload × word_bucket crosstab:\n{crosstab}")

# Chart: grouped bar – upload type distribution
fig, axes = plt.subplots(1, 2, figsize=(11, 4))
set_chart_style(fig)

ax1 = axes[0]
ax1.set_facecolor(BG)
for sp in ['top','right']: ax1.spines[sp].set_visible(False)
for sp in ['left','bottom']: ax1.spines[sp].set_color('#CCC')
bars = ax1.bar(upload_counts.index, upload_counts.values, color=[VID_CLR,'#4A8FA8','#7AAFBE','#A8D0DC'], alpha=0.9)
ax1.bar_label(bars, labels=[f'{v}\n({upload_pct[k]:.1f}%)' for k,v in upload_counts.items()],
              padding=3, fontsize=9, color=DARK)
ax1.set_title('Upload Type Distribution (Video)', fontsize=11, fontweight='bold', color=DARK)
ax1.set_ylabel('Count'); ax1.tick_params(colors=SEC)

ax2 = axes[1]
ax2.set_facecolor(BG)
for sp in ['top','right']: ax2.spines[sp].set_visible(False)
for sp in ['left','bottom']: ax2.spines[sp].set_color('#CCC')
null_by_upload.plot(kind='bar', ax=ax2, color=VID_CLR, alpha=0.85)
ax2.set_title('Null Prompt Rate by Upload Type (%)', fontsize=11, fontweight='bold', color=DARK)
ax2.set_ylabel('Null prompt rate (%)'); ax2.set_xticklabels(ax2.get_xticklabels(), rotation=0)
ax2.tick_params(colors=SEC)
avg_null = df_vid.is_null_prompt.mean()*100
ax2.axhline(avg_null, color=RED, linestyle='--', linewidth=1.2, label=f'Avg {avg_null:.1f}%')
ax2.legend(fontsize=9)

plt.suptitle('Video Flow — Upload Type Analysis', fontsize=13, fontweight='bold', color=DARK, y=1.01)
plt.tight_layout()
CHART_S3_UPLOAD = save_chart(fig, 'S3_upload_type.png')

# Crosstab heatmap
fig, ax = plt.subplots(figsize=(9, 3.5))
set_chart_style(fig, ax)
sns.heatmap(crosstab, annot=True, fmt='d', cmap='Blues', ax=ax, linewidths=0.3)
ax.set_title('Upload Type × Prompt Length Bucket (Video)', fontsize=11, fontweight='bold', color=DARK)
ax.set_xlabel('Word bucket'); ax.set_ylabel('Upload type')
plt.tight_layout()
CHART_S3_CROSSTAB = save_chart(fig, 'S3_upload_crosstab.png')

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 4: ANIMATION PROMPT QUALITY TIERS
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 4: Animation Prompt Quality Tiers ===")

df_anim_nonnull = df_anim[~df_anim.is_null_prompt].copy()

def assign_tier(wc):
    if wc <= 5:  return 'Tier 1 — Vague/Minimal'
    if wc <= 20: return 'Tier 2 — Basic Intent'
    return 'Tier 3 — Detailed Brief'

df_anim_nonnull['tier'] = df_anim_nonnull.word_count.apply(assign_tier)

tier_counts = df_anim_nonnull['tier'].value_counts()
tier_pct    = (tier_counts / len(df_anim_nonnull) * 100).round(1)
print("  Animation tiers:")
for t, ct in tier_counts.items():
    print(f"    {t}: {ct} ({tier_pct[t]}%)")

# Intent categories
INTENT_PATTERNS = {
    'Logo Animation':    r'\blogo\b',
    'Text Animation':    r'\btext\b|\btyp(e|ing)\b|\bword\b|\btitle\b',
    'Explainer/Demo':    r'\bexplain\b|\bhow to\b|\bstep\b|\btutorial\b|\bdemo\b|\bwalkthrough\b',
    'Abstract/Creative': r'\babstract\b|\bparticle\b|\bwave\b|\bflow\b|\bbackground\b|\bmotion\b',
    'App/UI Demo':       r'\bapp\b|\bui\b|\binterface\b|\bscreen\b|\bclick\b|\bbrowser\b',
}

def classify_intent(text):
    if not isinstance(text, str): return 'Other'
    t = text.lower()
    for intent, pattern in INTENT_PATTERNS.items():
        if re.search(pattern, t):
            return intent
    return 'Other'

df_anim_nonnull['intent'] = df_anim_nonnull.input_prompt.apply(classify_intent)
intent_counts = df_anim_nonnull.intent.value_counts()
print(f"\n  Animation intents:\n{intent_counts}")

# Charts
tier_order = ['Tier 1 — Vague/Minimal', 'Tier 2 — Basic Intent', 'Tier 3 — Detailed Brief']
fig, axes = plt.subplots(1, 2, figsize=(12, 4.5))
set_chart_style(fig)

ax1 = axes[0]
ax1.set_facecolor(BG)
for sp in ['top','right']: ax1.spines[sp].set_visible(False)
for sp in ['left','bottom']: ax1.spines[sp].set_color('#CCC')
tier_vals = [tier_counts.get(t, 0) for t in tier_order]
tier_lbls = [t.split(' — ')[1] for t in tier_order]
bars = ax1.bar(tier_lbls, tier_vals, color=[RED, OLIVE, GREEN], alpha=0.85)
ax1.bar_label(bars, labels=[f'{v}\n({tier_pct.get(tier_order[i],0):.1f}%)' for i,v in enumerate(tier_vals)],
              padding=3, fontsize=9, color=DARK)
ax1.set_title('Animation Prompt Quality Tiers', fontsize=11, fontweight='bold', color=DARK)
ax1.set_ylabel('Count'); ax1.tick_params(colors=SEC)

ax2 = axes[1]
ax2.set_facecolor(BG)
for sp in ['top','right']: ax2.spines[sp].set_visible(False)
for sp in ['left','bottom']: ax2.spines[sp].set_color('#CCC')
ic = intent_counts.sort_values()
bars2 = ax2.barh(ic.index, ic.values, color=ANIM_CLR, alpha=0.85)
ax2.bar_label(bars2, padding=4, color=DARK, fontsize=9)
ax2.set_title('Animation Intent Categories', fontsize=11, fontweight='bold', color=DARK)
ax2.tick_params(colors=SEC)

plt.suptitle('Animation Flow — Prompt Quality & Intent', fontsize=13, fontweight='bold', color=DARK, y=1.01)
plt.tight_layout()
CHART_S4_TIERS = save_chart(fig, 'S4_animation_tiers.png')

# Tier examples
print("\n  Tier examples:")
for tier in tier_order:
    sub = df_anim_nonnull[df_anim_nonnull.tier == tier].input_prompt.dropna()
    ex = sub.sample(min(3, len(sub)), random_state=42).tolist() if len(sub) else []
    print(f"  [{tier}]: {[e[:100] for e in ex]}")

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 5: LANGUAGE DISTRIBUTION
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 5: Language Distribution ===")

def lang_table(df_sub, label):
    sub = df_sub[~df_sub.is_null_prompt & (df_sub.lang != 'undetermined')]
    counts = sub.lang.value_counts()
    total  = len(sub)
    rows = []
    for lang, ct in counts.items():
        name = LANG_NAMES.get(lang, lang.upper())
        rows.append({'Language': name, 'Code': lang, 'Count': ct, 'Pct': round(ct/total*100, 1)})
    tbl = pd.DataFrame(rows)
    print(f"\n  {label} — top 10:")
    print(tbl.head(10).to_string(index=False))
    return tbl

lang_tbl_vid  = lang_table(df_vid,  'Video')
lang_tbl_anim = lang_table(df_anim, 'Animation')
lang_tbl_all  = lang_table(df,      'Combined')

# Localisation opportunities (>50 prompts, not English)
loc_opps_vid  = lang_tbl_vid[(lang_tbl_vid.Code != 'en') & (lang_tbl_vid.Count > 50)].Language.tolist()
loc_opps_anim = lang_tbl_anim[(lang_tbl_anim.Code != 'en') & (lang_tbl_anim.Count > 50)].Language.tolist()
loc_opps      = list(set(loc_opps_vid + loc_opps_anim))
print(f"\n  Localisation opportunities (>50 prompts): {loc_opps}")

# Charts: horizontal bars – top 10 languages per flow
def chart_lang_dist(tbl, title, color, fname):
    top = tbl.head(10)
    fig, ax = plt.subplots(figsize=(8, 4))
    set_chart_style(fig, ax)
    bars = ax.barh(top.Language[::-1], top.Count[::-1], color=color, alpha=0.85)
    for i, (ct, pct) in enumerate(zip(top.Count[::-1], top.Pct[::-1])):
        ax.text(ct+3, i, f'{pct:.1f}%', va='center', fontsize=9, color=DARK)
    ax.set_title(title, fontsize=11, fontweight='bold', color=DARK)
    ax.set_xlabel('Prompt count')
    plt.tight_layout()
    return save_chart(fig, fname)

CHART_S5_LANG_VID  = chart_lang_dist(lang_tbl_vid,  'Language Distribution — Video Flow',     VID_CLR,  'S5_lang_video.png')
CHART_S5_LANG_ANIM = chart_lang_dist(lang_tbl_anim, 'Language Distribution — Animation Flow', ANIM_CLR, 'S5_lang_anim.png')

# Language coverage summary: grouped bar chart (top 15 by total, video + animation side by side)
def chart_lang_coverage(tbl_vid, tbl_anim, fname):
    merged = tbl_vid[['Language','Code','Count']].rename(columns={'Count':'Video'}).merge(
        tbl_anim[['Code','Count']].rename(columns={'Count':'Animation'}),
        on='Code', how='outer'
    ).fillna(0)
    merged['Total'] = merged['Video'] + merged['Animation']
    merged = merged[merged['Code'] != 'en'].sort_values('Total', ascending=False).head(15)
    merged = merged.sort_values('Total', ascending=True)

    fig, ax = plt.subplots(figsize=(10, 5.5))
    set_chart_style(fig, ax)
    y = range(len(merged))
    bar_h = 0.38
    ax.barh([i + bar_h/2 for i in y], merged['Video'],   height=bar_h, color=VID_CLR,  alpha=0.85, label='Video')
    ax.barh([i - bar_h/2 for i in y], merged['Animation'], height=bar_h, color=ANIM_CLR, alpha=0.85, label='Animation')
    ax.set_yticks(list(y))
    ax.set_yticklabels(merged['Language'], fontsize=9)
    for i, (v, a) in enumerate(zip(merged['Video'], merged['Animation'])):
        if v > 0: ax.text(v+0.5, i+bar_h/2, str(int(v)), va='center', fontsize=8, color=DARK)
        if a > 0: ax.text(a+0.5, i-bar_h/2, str(int(a)), va='center', fontsize=8, color=DARK)
    ax.set_title('Non-English Prompts by Language — Video vs Animation', fontsize=11, fontweight='bold', color=DARK)
    ax.set_xlabel('Prompt count')
    ax.legend(frameon=False, fontsize=9)
    plt.tight_layout()
    return save_chart(fig, fname)

CHART_S5_LANG_COVERAGE = chart_lang_coverage(lang_tbl_vid, lang_tbl_anim, 'S5_lang_coverage.png')

# Unique language counts (excl undetermined)
n_langs_vid  = lang_tbl_vid['Code'].nunique()   # excl undetermined already
n_langs_anim = lang_tbl_anim['Code'].nunique()
n_langs_all  = len(set(lang_tbl_vid['Code'].tolist() + lang_tbl_anim['Code'].tolist()))
# English share
en_vid_ct   = lang_tbl_vid[lang_tbl_vid.Code == 'en']['Count'].sum() if 'en' in lang_tbl_vid.Code.values else 0
en_anim_ct  = lang_tbl_anim[lang_tbl_anim.Code == 'en']['Count'].sum() if 'en' in lang_tbl_anim.Code.values else 0
non_en_vid_ct  = lang_tbl_vid[lang_tbl_vid.Code != 'en']['Count'].sum()
non_en_anim_ct = lang_tbl_anim[lang_tbl_anim.Code != 'en']['Count'].sum()
non_en_vid_pct  = round(non_en_vid_ct  / (en_vid_ct  + non_en_vid_ct)  * 100, 1) if (en_vid_ct + non_en_vid_ct) > 0 else 0
non_en_anim_pct = round(non_en_anim_ct / (en_anim_ct + non_en_anim_ct) * 100, 1) if (en_anim_ct + non_en_anim_ct) > 0 else 0
print(f"\n  Language summary: Video={n_langs_vid} langs, Anim={n_langs_anim} langs, Combined={n_langs_all} langs")
print(f"  Non-English: Video {non_en_vid_pct}% ({non_en_vid_ct}), Anim {non_en_anim_pct}% ({non_en_anim_ct})")

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 6: NULL / EMPTY PROMPT BEHAVIOUR
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 6: Null/Empty Prompt Behaviour ===")

null_vid  = df_vid[df_vid.is_null_prompt]
null_anim = df_anim[df_anim.is_null_prompt]
print(f"  Null video:     {len(null_vid)} ({len(null_vid)/len(df_vid):.1%})")
print(f"  Null animation: {len(null_anim)} ({len(null_anim)/len(df_anim):.1%})")

# Video: null rate by upload_type
null_upload = df_vid.groupby(df_vid.upload_type.fillna('None / Text-only'))['is_null_prompt'].agg(['sum','mean'])
null_upload.columns = ['null_count', 'null_rate']
null_upload['null_rate'] = null_upload.null_rate.mul(100).round(1)
print(f"\n  Null rate by upload type (video):\n{null_upload}")

# Repeat null submitters
null_by_user_vid  = null_vid.email.value_counts()
null_by_user_anim = null_anim.email.value_counts()

def repeat_null_table(series, label):
    freq = Counter(series.values)
    tbl = pd.DataFrame([(k, v) for k,v in sorted(freq.items())], columns=['Null submissions', 'Users'])
    print(f"\n  Repeat null submitters — {label}:")
    print(tbl.to_string(index=False))
    return tbl

repeat_null_vid  = repeat_null_table(null_by_user_vid,  'Video')
repeat_null_anim = repeat_null_table(null_by_user_anim, 'Animation')

# Time pattern: null prompt volume by day
df['date_str'] = df.ts.dt.date
null_by_day_vid  = null_vid.groupby(null_vid.ts.dt.date).size()
null_by_day_anim = null_anim.groupby(null_anim.ts.dt.date).size()
all_days = pd.date_range(df.ts.min().date(), df.ts.max().date()).date

fig, axes = plt.subplots(2, 1, figsize=(12, 6), sharex=False)
set_chart_style(fig)
for ax, series, color, title in [
    (axes[0], null_by_day_vid,  VID_CLR,  'Null Prompt Volume by Day — Video'),
    (axes[1], null_by_day_anim, ANIM_CLR, 'Null Prompt Volume by Day — Animation'),
]:
    ax.set_facecolor(BG)
    for sp in ['top','right']: ax.spines[sp].set_visible(False)
    for sp in ['left','bottom']: ax.spines[sp].set_color('#CCC')
    ax.bar([str(d) for d in series.index], series.values, color=color, alpha=0.8)
    ax.set_title(title, fontsize=11, fontweight='bold', color=DARK)
    ax.set_ylabel('Count'); ax.tick_params(axis='x', rotation=45, labelsize=7)

plt.tight_layout()
CHART_S6_NULL = save_chart(fig, 'S6_null_by_day.png')

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 7: DOCUMENT-PASTING DETECTION (Video Flow)
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 7: Document-Pasting Detection ===")

df_vid_nonnull = df_vid[~df_vid.is_null_prompt].copy()
df_vid_nonnull['char_count'] = df_vid_nonnull.input_prompt.str.len()

defA = df_vid_nonnull[(df_vid_nonnull.char_count > 1500) & (df_vid_nonnull.upload_type.isna())]
defB = df_vid_nonnull[df_vid_nonnull.char_count > 3000]

print(f"  Def A (>1500 chars, no upload): {len(defA)} ({len(defA)/len(df_vid_nonnull):.1%})")
print(f"  Def B (>3000 chars, any):       {len(defB)} ({len(defB)/len(df_vid_nonnull):.1%})")
print(f"  Def A median char len: {defA.char_count.median():.0f}")
print(f"  Def B median char len: {defB.char_count.median():.0f}")

print("\n  Def A examples (first 300 chars, anonymised):")
for ex in defA.input_prompt.head(3).tolist():
    print(f"    → {ex[:300]}…")

# Histogram of video prompt lengths (log x)
fig, ax = plt.subplots(figsize=(9, 4))
set_chart_style(fig, ax)
char_lens = df_vid_nonnull.char_count.clip(1)
ax.hist(char_lens, bins=80, color=VID_CLR, alpha=0.8, edgecolor='none')
ax.set_xscale('log')
ax.set_title('Video Prompt Length Distribution (characters, log scale)', fontsize=12, fontweight='bold', color=DARK)
ax.set_xlabel('Prompt length (chars, log scale)'); ax.set_ylabel('Count')
ax.axvline(1500, color=OLIVE, linestyle='--', linewidth=1.5, label='Def A: 1500 chars')
ax.axvline(3000, color=RED,   linestyle='--', linewidth=1.5, label='Def B: 3000 chars')
ax.legend(fontsize=10)
ax.xaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f'{int(x):,}'))
plt.tight_layout()
CHART_S7_HIST = save_chart(fig, 'S7_doc_paste_hist.png')

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 8: USER TYPE DISTRIBUTION
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 8: User Type Distribution ===")

# Build personal domain list from top domains in data
all_domains = df.email.dropna().str.lower().str.split('@').str[-1]
domain_counts = all_domains.value_counts()
# Known personal domains
KNOWN_PERSONAL = {
    'gmail.com','googlemail.com',
    'yahoo.com','yahoo.co.in','yahoo.co.uk','yahoo.co.jp','yahoo.fr','yahoo.es',
    'yahoo.com.br','yahoo.com.mx','ymail.com','rocketmail.com',
    'hotmail.com','hotmail.co.uk','hotmail.fr','hotmail.es','hotmail.de','hotmail.it',
    'outlook.com','outlook.in','outlook.com.br','outlook.es','outlook.fr',
    'live.com','live.co.uk','live.fr','live.com.au','live.in',
    'icloud.com','me.com','mac.com',
    'msn.com','aol.com','aim.com',
    'protonmail.com','proton.me',
    'mail.com','gmx.com','gmx.de','gmx.net','web.de','t-online.de',
    'qq.com','163.com','126.com','sina.com','sohu.com','foxmail.com',
    'naver.com','daum.net','hanmail.net',
    'free.fr','orange.fr','sfr.fr','wanadoo.fr','laposte.net',
    'rediffmail.com',
    'comcast.net','sbcglobal.net','verizon.net','att.net','bellsouth.net',
    'btinternet.com','sky.com','virgin.net','virginmedia.com',
    'telenet.be','planet.nl','ziggo.nl',
}

# Also detect from data: top domains that look personal
top_domains = domain_counts.head(50).index.tolist()
personal_indicators = ['gmail','yahoo','hotmail','outlook','icloud','live','proton','mail.com','ymail']
auto_personal = {d for d in top_domains if any(pi in d for pi in personal_indicators)}
ALL_PERSONAL = KNOWN_PERSONAL | auto_personal

def classify_user(email):
    if not isinstance(email, str): return 'Unknown'
    dom = email.lower().split('@')[-1] if '@' in email else ''
    if dom == 'gmail.com': return 'Gmail'
    if dom in ALL_PERSONAL: return 'Other Personal'
    return 'Company'

df['user_type'] = df.email.apply(classify_user)
df_vid['user_type']  = df_vid.email.apply(classify_user)
df_anim['user_type'] = df_anim.email.apply(classify_user)

ut_vid  = df_vid.user_type.value_counts()
ut_anim = df_anim.user_type.value_counts()

def ut_pct(series, key):
    return round(series.get(key, 0) / series.sum() * 100, 1)

print("  Video user types:")
print(f"    Gmail: {ut_vid.get('Gmail',0)} ({ut_pct(ut_vid,'Gmail')}%), "
      f"Other Personal: {ut_vid.get('Other Personal',0)} ({ut_pct(ut_vid,'Other Personal')}%), "
      f"Company: {ut_vid.get('Company',0)} ({ut_pct(ut_vid,'Company')}%)")
print("  Animation user types:")
print(f"    Gmail: {ut_anim.get('Gmail',0)} ({ut_pct(ut_anim,'Gmail')}%), "
      f"Other Personal: {ut_anim.get('Other Personal',0)} ({ut_pct(ut_anim,'Other Personal')}%), "
      f"Company: {ut_anim.get('Company',0)} ({ut_pct(ut_anim,'Company')}%)")

# Stacked bar chart
fig, ax = plt.subplots(figsize=(7, 4.5))
set_chart_style(fig, ax)
ut_order = ['Gmail', 'Other Personal', 'Company']
ut_colors = [VID_CLR, OLIVE, GREEN]
vid_vals  = [ut_pct(ut_vid,  t) for t in ut_order]
anim_vals = [ut_pct(ut_anim, t) for t in ut_order]

x = np.arange(2)
bottoms_v, bottoms_a = 0.0, 0.0
for i, (t, col) in enumerate(zip(ut_order, ut_colors)):
    ax.bar(x[0], vid_vals[i],  bottom=bottoms_v, color=col, alpha=0.85, label=t if i==0 else '_')
    ax.bar(x[1], anim_vals[i], bottom=bottoms_a, color=col, alpha=0.85)
    if vid_vals[i] > 2:
        ax.text(x[0], bottoms_v + vid_vals[i]/2, f'{vid_vals[i]:.1f}%', ha='center', va='center', fontsize=9, color='white', fontweight='bold')
    if anim_vals[i] > 2:
        ax.text(x[1], bottoms_a + anim_vals[i]/2, f'{anim_vals[i]:.1f}%', ha='center', va='center', fontsize=9, color='white', fontweight='bold')
    bottoms_v += vid_vals[i]; bottoms_a += anim_vals[i]

# Custom legend
patches = [plt.Rectangle((0,0),1,1, color=c, alpha=0.85) for c in ut_colors]
ax.legend(patches, ut_order, loc='upper right', fontsize=9)
ax.set_xticks(x); ax.set_xticklabels(['Video', 'Animation'], fontsize=12)
ax.set_ylabel('% of prompts'); ax.set_ylim(0, 115)
ax.set_title('User Type Distribution: Video vs Animation', fontsize=12, fontweight='bold', color=DARK)
plt.tight_layout()
CHART_S8_USERTYPE = save_chart(fig, 'S8_user_type.png')

# Top 20 company domains
company_df = df[df.user_type == 'Company'].copy()
company_df['domain'] = company_df.email.str.lower().str.split('@').str[-1]
top_domains_ct = company_df.groupby('domain').size().sort_values(ascending=False).head(20)
vid_dom_ct  = df_vid[df_vid.user_type=='Company'].copy()
vid_dom_ct['domain']  = vid_dom_ct.email.str.lower().str.split('@').str[-1]
anim_dom_ct = df_anim[df_anim.user_type=='Company'].copy()
anim_dom_ct['domain'] = anim_dom_ct.email.str.lower().str.split('@').str[-1]

domain_table = pd.DataFrame({
    'domain': top_domains_ct.index,
    'total':  top_domains_ct.values,
    'video':  [vid_dom_ct[vid_dom_ct.domain==d].shape[0] for d in top_domains_ct.index],
    'animation': [anim_dom_ct[anim_dom_ct.domain==d].shape[0] for d in top_domains_ct.index],
})
print(f"\n  Top 20 company domains:\n{domain_table.to_string(index=False)}")
power_domains = domain_table[domain_table.total > 10].domain.tolist()
print(f"\n  Power user domains (>10 prompts): {power_domains}")

# Behavioural cross-tabs
anim_gmail = df_anim[df_anim.user_type=='Gmail']
anim_company = df_anim[df_anim.user_type=='Company']
anim_gmail_t1   = (anim_gmail.word_count<=5).mean()*100 if len(anim_gmail) else 0
anim_company_t1 = (anim_company.word_count<=5).mean()*100 if len(anim_company) else 0
print(f"\n  Animation Tier 1 (≤5 words): Gmail {anim_gmail_t1:.1f}% vs Company {anim_company_t1:.1f}%")

vid_gmail   = df_vid[df_vid.user_type=='Gmail']
vid_company = df_vid[df_vid.user_type=='Company']
vid_gmail_upload   = vid_gmail.upload_type.notna().mean()*100   if len(vid_gmail) else 0
vid_company_upload = vid_company.upload_type.notna().mean()*100 if len(vid_company) else 0
print(f"  Video asset upload rate: Gmail {vid_gmail_upload:.1f}% vs Company {vid_company_upload:.1f}%")

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 9: TEMPORAL PATTERNS
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 9: Temporal Patterns ===")

df_ts = df[df.ts.notna()].copy()
by_day  = df_ts.groupby(df_ts.ts.dt.date).size()
by_week = df_ts.groupby(df_ts.ts.dt.to_period('W')).size()

fig, axes = plt.subplots(2, 1, figsize=(13, 7))
set_chart_style(fig)
for ax, series, title in [
    (axes[0], by_day,  'Daily Prompt Volume'),
    (axes[1], by_week, 'Weekly Prompt Volume'),
]:
    ax.set_facecolor(BG)
    for sp in ['top','right']: ax.spines[sp].set_visible(False)
    for sp in ['left','bottom']: ax.spines[sp].set_color('#CCC')
    ax.bar([str(d) for d in series.index], series.values, color=BLUE, alpha=0.8)
    ax.set_title(title, fontsize=11, fontweight='bold', color=DARK)
    ax.set_ylabel('Count'); ax.tick_params(axis='x', rotation=45, labelsize=7)
    # annotate spikes
    threshold = series.mean() + 2*series.std()
    for d, v in series.items():
        if v > threshold:
            ax.annotate(str(d), xy=(str(d), v), xytext=(0, 5), textcoords='offset points',
                        ha='center', fontsize=7, color=RED)

plt.tight_layout()
CHART_S9_TEMPORAL = save_chart(fig, 'S9_temporal.png')

# New vs returning users
df_ts = df_ts.sort_values('ts')
first_sub = df_ts.groupby('email').ts.min().rename('first_ts')
df_ts = df_ts.join(first_sub, on='email')
df_ts['is_first'] = df_ts.ts == df_ts.first_ts

first_subs    = df_ts[df_ts.is_first]
returning_subs = df_ts[~df_ts.is_first]

print(f"  First submissions: {len(first_subs)}, avg word count: {first_subs.word_count.mean():.1f}, null rate: {first_subs.is_null_prompt.mean():.1%}")
print(f"  Returning submissions: {len(returning_subs)}, avg word count: {returning_subs.word_count.mean():.1f}, null rate: {returning_subs.is_null_prompt.mean():.1%}")

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 10: ANOMALIES & EDGE CASES
# ─────────────────────────────────────────────────────────────────────────────
print("\n=== SECTION 10: Anomalies & Edge Cases ===")

# Internal prompts
print(f"  Internal prompts (excluded): {len(df_internal)}, unique internal users: {df_internal.email.nunique()}")

# Duplicate guide_ids
print(f"  Duplicate guide_ids removed: {dupes_before}")

# Unexpected formats
df_nonnull = df[~df.is_null_prompt].copy()
url_only      = df_nonnull[df_nonnull.input_prompt.str.strip().str.match(r'^https?://\S+$', na=False)]
code_json     = df_nonnull[df_nonnull.input_prompt.str.contains(r'[{}\[\]<>].*[{}\[\]<>]', regex=True, na=False) &
                            (df_nonnull.input_prompt.str.count(r'[{}\[\]<>]') > 5)]
single_char   = df_nonnull[df_nonnull.word_count == 1]
print(f"  URL-only prompts:    {len(url_only)}")
print(f"  Code/JSON prompts:   {len(code_json)}")
print(f"  Single-word prompts: {len(single_char)}")
if len(url_only): print(f"    URL examples: {url_only.input_prompt.head(3).tolist()}")
if len(code_json): print(f"    Code examples: {[e[:80] for e in code_json.input_prompt.head(3).tolist()]}")

# Extremely long (>2000 words)
very_long = df_nonnull[df_nonnull.word_count > 2000]
print(f"  Prompts >2000 words: {len(very_long)}")
print(f"    By flow: {very_long.flow_type.value_counts().to_dict()}")

# ─────────────────────────────────────────────────────────────────────────────
# SAVE ALL CHART PATHS
# ─────────────────────────────────────────────────────────────────────────────
all_charts = {
    'S1_length':      CHART_S1_LEN,
    'S2_vid_clusters':  CHART_VID_CLUSTERS,
    'S2_anim_clusters': CHART_ANIM_CLUSTERS,
    'S3_upload':      CHART_S3_UPLOAD,
    'S3_crosstab':    CHART_S3_CROSSTAB,
    'S4_tiers':       CHART_S4_TIERS,
    'S5_lang_coverage': CHART_S5_LANG_COVERAGE,
    'S5_lang_vid':    CHART_S5_LANG_VID,
    'S5_lang_anim':   CHART_S5_LANG_ANIM,
    'S6_null':        CHART_S6_NULL,
    'S7_hist':        CHART_S7_HIST,
    'S8_usertype':    CHART_S8_USERTYPE,
    'S9_temporal':    CHART_S9_TEMPORAL,
}

# ─────────────────────────────────────────────────────────────────────────────
# BUILD PPTX
# ─────────────────────────────────────────────────────────────────────────────
print("\nBuilding PPTX...")

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

def new_slide(prs, bg=BG):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sh = sl.shapes.add_shape(1, Emu(0), Emu(0), prs.slide_width, prs.slide_height)
    sh.fill.solid(); sh.fill.fore_color.rgb = hex2rgb(bg); sh.line.fill.background()
    return sl

def add_text(sl, text, l,t,w,h, size, color, bold=False, italic=False, align=PP_ALIGN.LEFT, wrap=True):
    tb = sl.shapes.add_textbox(Inches(l),Inches(t),Inches(w),Inches(h))
    tf = tb.text_frame; tf.word_wrap = wrap
    p  = tf.paragraphs[0]; p.alignment = align
    r  = p.add_run(); r.text = text
    r.font.name='Calibri'; r.font.size=Pt(size); r.font.bold=bold
    r.font.italic=italic; r.font.color.rgb=hex2rgb(color)

def add_rect(sl, l,t,w,h, fill):
    sh = sl.shapes.add_shape(1,Inches(l),Inches(t),Inches(w),Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb=hex2rgb(fill); sh.line.fill.background()
    return sh

def add_img(sl, path_or_buf, l,t,w,h=None):
    if path_or_buf is None: return
    if isinstance(path_or_buf, str):
        if not os.path.exists(path_or_buf): return
        if h: sl.shapes.add_picture(path_or_buf,Inches(l),Inches(t),Inches(w),Inches(h))
        else: sl.shapes.add_picture(path_or_buf,Inches(l),Inches(t),width=Inches(w))
    else:
        path_or_buf.seek(0)
        if h: sl.shapes.add_picture(path_or_buf,Inches(l),Inches(t),Inches(w),Inches(h))
        else: sl.shapes.add_picture(path_or_buf,Inches(l),Inches(t),width=Inches(w))

def slide_header(sl, title, subtitle=None, accent=BLUE):
    add_rect(sl, 0.5, 0.2, 0.06, 0.55, accent)
    add_text(sl, title,    0.7, 0.18, 12.0, 0.55, 22, DARK, bold=True)
    if subtitle:
        add_text(sl, subtitle, 0.7, 0.72, 12.0, 0.32, 10, SEC)
    add_rect(sl, 0.5, 0.95, 12.3, 0.025, '#DDDDDD')

def stat_box(sl, val, label, l, t, w=2.8, h=1.0, fill=LT_BLUE, val_col=BLUE):
    add_rect(sl, l, t, w, h, fill)
    add_text(sl, val,   l+0.12, t+0.08, w-0.24, 0.52, 22, val_col, bold=True, align=PP_ALIGN.LEFT)
    add_text(sl, label, l+0.12, t+0.58, w-0.24, 0.35, 9,  SEC)

def bullet_text(sl, items, l, t, w, h, size=10, color=DARK):
    tb = sl.shapes.add_textbox(Inches(l),Inches(t),Inches(w),Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.space_before = Pt(4)
        r = p.add_run(); r.text = f'• {item}'
        r.font.name='Calibri'; r.font.size=Pt(size); r.font.color.rgb=hex2rgb(color)

def cluster_card(sl, cluster_id, cluster_info, l, t, w, accent):
    """Draw a rich cluster card with count, %, top terms, and 3 example prompts."""
    total   = sum(cluster_info['sizes'].values())
    count   = cluster_info['sizes'][cluster_id]
    pct     = count / total * 100
    terms   = cluster_info['terms'][cluster_id]
    examples = cluster_info['examples'].get(cluster_id, [])
    lt_fill = LT_BLUE if accent == BLUE else LT_GRN

    card_h = 6.3
    add_rect(sl, l, t, w, card_h, lt_fill)
    # Coloured header bar
    add_rect(sl, l, t, w, 0.42, accent)
    add_text(sl, f'Cluster {cluster_id+1}: {theme_label(terms)}',
             l+0.12, t+0.05, w-0.24, 0.34, 10, '#FFFFFF', bold=True)
    # Count + % subline
    add_text(sl, f'{count:,} prompts  ·  {pct:.1f}% of cluster-eligible prompts',
             l+0.12, t+0.48, w-0.24, 0.28, 8.5, SEC)
    # Top signals
    signals_str = '  ·  '.join(terms[:8])
    add_text(sl, f'Top signals:  {signals_str}',
             l+0.12, t+0.80, w-0.24, 0.30, 7.5, MUTED, italic=True)
    # Divider
    add_rect(sl, l+0.12, t+1.14, w-0.24, 0.015, '#CCCCCC')
    # Examples header
    add_text(sl, 'Representative examples:', l+0.12, t+1.18, w-0.24, 0.26, 9, accent, bold=True)
    # Example cards
    ey = t + 1.48
    shown = [e for e in examples if e.strip()][:3]
    for ex in shown:
        add_rect(sl, l+0.12, ey, w-0.24, 0.58, '#FFFFFF')
        add_text(sl, f'"{ex}"', l+0.22, ey+0.05, w-0.44, 0.50, 8.0, DARK, italic=True)
        ey += 0.63
    if not shown:
        add_text(sl, '(No examples available for this cluster)', l+0.12, ey, w-0.24, 0.3, 8.5, MUTED, italic=True)

def deep_dive_slides(prs, cluster_info, flow_label, accent):
    """Generate 2-cluster-per-slide deep-dive slides for all k clusters."""
    if not cluster_info:
        return
    k        = cluster_info['k']
    clusters = list(range(k))
    pairs    = [(clusters[i], clusters[i+1] if i+1 < k else None) for i in range(0, k, 2)]
    n_parts  = len(pairs)
    for part_idx, (c1, c2) in enumerate(pairs):
        sl = new_slide(prs)
        slide_header(sl,
                     f'{flow_label} — Cluster Deep-Dive  ({part_idx+1}/{n_parts})',
                     'TF-IDF · top 8 signals · 3 representative prompt examples per cluster',
                     accent=accent)
        cluster_card(sl, c1, cluster_info, l=0.5,  t=1.05, w=6.10, accent=accent)
        if c2 is not None:
            cluster_card(sl, c2, cluster_info, l=6.73, t=1.05, w=6.10, accent=accent)

# ──────────────────────────────────────────────────
# Slide 1: Title
sl = new_slide(prs, DARK)
add_rect(sl, 0, 3.2, 0.18, 1.8, BLUE)
add_text(sl, '[COMPANY]  ·  PRODUCT ANALYTICS', 0.6, 1.8, 12, 0.45, 11, '#9AAABB', bold=True)
add_text(sl, 'Prompt Analysis:', 0.6, 2.3, 12, 0.7, 36, '#FFFFFF', bold=True)
add_text(sl, 'User Behaviour & UX Insights', 0.6, 3.05, 12, 0.6, 26, '#A0C0D4')
add_text(sl, '[Product] Feature Flows', 0.6, 3.8, 12, 0.38, 12, '#7A9AB0')
add_text(sl, f'Based on {len(df):,} cleaned prompts from {df.email.nunique():,} unique users', 0.6, 4.25, 12, 0.32, 10, '#6A8A9A')
add_text(sl, 'March 2026', 11.8, 7.0, 1.3, 0.3, 9, '#5A7A8A', align=PP_ALIGN.RIGHT)

# ──────────────────────────────────────────────────
# Slide 2: Executive Summary
sl = new_slide(prs)
slide_header(sl, 'Executive Summary', '12 key findings from prompt behaviour analysis')

top_lang_vid  = lang_tbl_vid.head(3).Language.tolist()
top_lang_anim = lang_tbl_anim.head(3).Language.tolist()

vid_cluster_k   = vid_cluster_info['k']  if vid_cluster_info  else 0
anim_cluster_k  = anim_cluster_info['k'] if anim_cluster_info else 0
vid_top_theme   = theme_label(vid_cluster_info['terms'][0])  if vid_cluster_info  else 'N/A'
anim_top_theme  = theme_label(anim_cluster_info['terms'][0]) if anim_cluster_info else 'N/A'

findings = [
    f"Dataset: {len(df):,} unique prompts · {df.email.nunique():,} unique users · analysed Feb–Mar 2026",
    f"Volume split: Animation {len(df_anim):,} ({len(df_anim)/len(df):.0%}) vs Video {len(df_vid):,} ({len(df_vid)/len(df):.0%}) — animation is the dominant flow",
    f"Null prompts (blank field on submit): {df.is_null_prompt.sum():,} total ({df.is_null_prompt.mean():.1%}) — Video {stats_vid['null_rate']:.1%} vs Animation {stats_anim['null_rate']:.1%}",
    f"Video users are asset-driven: {null_upload.loc['video','null_rate'] if 'video' in null_upload.index else 0:.1f}% of video-upload users leave prompt blank — they expect the video to speak for itself",
    f"Intent clustering: {vid_cluster_k} video clusters (top theme: {vid_top_theme}) · {anim_cluster_k} animation clusters (top theme: {anim_top_theme})",
    f"Document pasting: {len(defA):,} video prompts >1500 chars without an upload ({len(defA)/max(len(df_vid_nonnull),1):.1%}) — users pasting full docs into the text field",
    f"Animation quality tiers: {tier_pct.get('Tier 1 — Vague/Minimal',0):.0f}% vague (≤5 words) · {tier_pct.get('Tier 2 — Basic Intent',0):.0f}% basic · {tier_pct.get('Tier 3 — Detailed Brief',0):.0f}% detailed",
    f"User type — Video: {ut_pct(ut_vid,'Gmail'):.0f}% Gmail · {ut_pct(ut_vid,'Other Personal'):.0f}% Other Personal · {ut_pct(ut_vid,'Company'):.0f}% Company (strong enterprise signal)",
    f"User type — Animation: {ut_pct(ut_anim,'Gmail'):.0f}% Gmail · {ut_pct(ut_anim,'Other Personal'):.0f}% Other Personal · {ut_pct(ut_anim,'Company'):.0f}% Company (personal/freelance use)",
    f"Top languages beyond English: {', '.join(loc_opps[:5]) if loc_opps else 'none detected at >50 prompt threshold'} — localisation opportunity",
    f"Power company domains (>10 prompts): {', '.join(power_domains[:6]) if power_domains else 'none identified'} — enterprise onboarding targets",
    f"Gmail animation users submit vague prompts at {anim_gmail_t1:.0f}% vs company users at {anim_company_t1:.0f}% — personal users need more guided prompting",
]

# Two-column layout for 12 findings
col1 = findings[:6]
col2 = findings[6:]
bullet_text(sl, col1, 0.5, 1.1, 6.3, 6.0, size=10.5, color=DARK)
bullet_text(sl, col2, 7.0, 1.1, 6.0, 6.0, size=10.5, color=DARK)
add_rect(sl, 6.65, 1.1, 0.025, 6.0, '#DDDDDD')

# ──────────────────────────────────────────────────
# Slide 3: Dataset Overview
sl = new_slide(prs)
slide_header(sl, 'Dataset Overview', f'After excluding {len(df_internal)} internal rows · Deduplicated on guide_id')

# Stats row
stat_box(sl, f'{len(df):,}', 'Total Prompts (clean)', 0.5, 1.1, 2.8, 1.0, LT_BLUE,   BLUE)
stat_box(sl, f'{df.email.nunique():,}', 'Unique Users',     3.5, 1.1, 2.8, 1.0, LT_BLUE,  BLUE)
stat_box(sl, f'{len(df_vid):,}',  'Video Prompts',          6.5, 1.1, 2.8, 1.0, LT_BLUE,  VID_CLR)
stat_box(sl, f'{len(df_anim):,}', 'Animation Prompts',      9.5, 1.1, 2.8, 1.0, LT_GRN,   ANIM_CLR)

stat_box(sl, f'{df.is_null_prompt.mean():.1%}', 'Overall Null Rate', 0.5, 2.3, 2.8, 1.0, LT_RED, RED)
stat_box(sl, f'{stats_vid["null_rate"]:.1%}',   'Video Null Rate',   3.5, 2.3, 2.8, 1.0, LT_RED, RED)
stat_box(sl, f'{stats_anim["null_rate"]:.1%}',  'Anim Null Rate',    6.5, 2.3, 2.8, 1.0, LT_RED, RED)
stat_box(sl, f'{dupes_before}', 'Dupes Removed',            9.5, 2.3, 2.8, 1.0, LT_WARM, OLIVE)

add_img(sl, CHART_S1_LEN, 0.5, 3.5, 12.3, 3.3)

# "What is a null prompt?" definition callout at bottom of slide 3
add_rect(sl, 0.5, 6.88, 12.3, 0.52, LT_RED)
add_text(sl, 'What is a "null prompt"?', 0.65, 6.92, 3.0, 0.28, 9.5, RED, bold=True)
add_text(sl,
    'A null prompt means the user submitted the flow with a completely blank text field — no instructions typed. '
    'Likely reasons: they uploaded an asset and expected auto-generation, were testing the product, or clicked submit by mistake. '
    'Null prompts are excluded from language detection and clustering analyses.',
    3.65, 6.92, 9.0, 0.42, 8.5, DARK, wrap=True)

# ──────────────────────────────────────────────────
# Slide 4: Video Intent Clusters — Overview
sl = new_slide(prs)
slide_header(sl, 'Video Flow — Intent Clusters Overview',
             'TF-IDF + K-Means on English prompts · silhouette-selected k · see next slides for deep-dive', accent=BLUE)

if vid_cluster_info:
    k_v = vid_cluster_info['k']
    sil_v = vid_cluster_info['silhouette']
    add_text(sl, f'k = {k_v} clusters  ·  silhouette score = {sil_v:.3f}  ·  {len(df_vid_en[~df_vid_en.is_null_prompt]):,} English video prompts clustered',
             0.5, 1.0, 12.3, 0.32, 9.5, SEC)
    add_img(sl, CHART_VID_CLUSTERS, 0.5, 1.38, 6.8, 5.9)
    # All-cluster summary table on right panel
    add_text(sl, 'All Cluster Themes', 7.5, 1.38, 5.5, 0.32, 10, DARK, bold=True)
    y_t = 1.78
    total_v = sum(vid_cluster_info['sizes'].values())
    for c in range(k_v):
        fill_c = LT_BLUE if c % 2 == 0 else BG
        cnt  = vid_cluster_info['sizes'][c]
        pct_c = cnt / total_v * 100
        lbl  = theme_label(vid_cluster_info['terms'][c])
        add_rect(sl, 7.5, y_t, 5.5, 0.54, fill_c)
        add_text(sl, f'C{c+1}', 7.6, y_t+0.04, 0.5, 0.24, 9.5, BLUE, bold=True)
        add_text(sl, lbl[:42], 8.15, y_t+0.04, 4.65, 0.24, 9.5, DARK, bold=True)
        add_text(sl, f'{cnt:,} prompts  ({pct_c:.1f}%)', 8.15, y_t+0.30, 4.65, 0.20, 8, SEC)
        y_t += 0.58
else:
    add_text(sl, 'Insufficient English video prompts for clustering', 0.5, 2.0, 12, 0.5, 12, MUTED)

# Deep-dive slides for each video cluster pair
deep_dive_slides(prs, vid_cluster_info, 'Video Flow', BLUE)

# ──────────────────────────────────────────────────
# Slide 5: Video Upload Type Behaviour
sl = new_slide(prs)
slide_header(sl, 'Video Flow — Upload Type Behaviour', 'Upload distribution · null rate · cross-tab with prompt length', accent=BLUE)

add_img(sl, CHART_S3_UPLOAD,   0.5, 1.05, 8.5, 3.6)
add_img(sl, CHART_S3_CROSSTAB, 0.5, 4.75, 8.5, 2.5)

# Callout panel
add_rect(sl, 9.2, 1.05, 3.9, 6.2, LT_BLUE)
add_text(sl, 'Key Findings', 9.35, 1.15, 3.6, 0.35, 11, BLUE, bold=True)
null_none_rate = null_upload.loc['None / Text-only','null_rate'] if 'None / Text-only' in null_upload.index else 0
null_vid_rate  = null_upload.loc['video','null_rate'] if 'video' in null_upload.index else 0
null_doc_rate  = null_upload.loc['doc','null_rate']   if 'doc'   in null_upload.index else 0
insights_list = [
    f"'None' (text only): {null_none_rate:.1f}% null rate — users rely on text alone",
    f"Video upload: {null_vid_rate:.1f}% null — strong intent, let video speak",
    f"Doc upload: {null_doc_rate:.1f}% null — users expect doc to drive content",
    f"Shorter prompts accompany doc uploads — doc IS the brief",
    f"Video upload = highest asset engagement signal",
]
bullet_text(sl, insights_list, 9.35, 1.55, 3.6, 5.3, size=9.5, color=DARK)

# ──────────────────────────────────────────────────
# Slide 6: Document Pasting Detection
sl = new_slide(prs)
slide_header(sl, 'Video Flow — Document-Pasting Detection', 'Users pasting full docs into the prompt field', accent=BLUE)

stat_box(sl, f'{len(defA):,}',  f'Def A: >1500 chars, no upload\n({len(defA)/max(len(df_vid_nonnull),1):.1%} of video)', 0.5, 1.1, 3.8, 1.1, LT_RED, RED)
stat_box(sl, f'{len(defB):,}',  f'Def B: >3000 chars, any type\n({len(defB)/max(len(df_vid_nonnull),1):.1%} of video)',   4.5, 1.1, 3.8, 1.1, LT_RED, RED)
stat_box(sl, f'{int(defA.char_count.median() if len(defA) else 0):,}', 'Def A median chars', 8.5, 1.1, 2.5, 1.1, LT_WARM, OLIVE)
stat_box(sl, f'{int(defB.char_count.median() if len(defB) else 0):,}', 'Def B median chars', 11.2, 1.1, 2.1, 1.1, LT_WARM, OLIVE)

add_img(sl, CHART_S7_HIST, 0.5, 2.4, 8.0, 4.8)

add_rect(sl, 8.7, 2.4, 4.4, 4.8, LT_WARM)
add_text(sl, 'UX Hypothesis', 8.85, 2.55, 4.1, 0.35, 11, OLIVE, bold=True)
hypo = [
    'These users likely have a full document (SOP, transcript, script) and are pasting it directly.',
    'They may not know that the product supports doc uploads (PDF/DOCX).',
    'Or they found the prompt field and assumed it was the right place.',
    'Action: Surface the "Upload a document" CTA more prominently — especially when the prompt field detects >500 chars.',
    'Consider a "This looks like a document — want to upload it instead?" nudge.',
]
bullet_text(sl, hypo, 8.85, 2.95, 4.1, 4.0, size=9.5, color=DARK)

# ──────────────────────────────────────────────────
# Slide: Animation Intent Clusters — Overview
sl = new_slide(prs)
slide_header(sl, 'Animation Flow — Intent Clusters Overview',
             f'TF-IDF + K-Means · English prompts >5 words · {len(df_anim_minimal):,} vague (≤5w) treated separately · see next slides for deep-dive',
             accent=GREEN)

if anim_cluster_info:
    k_a  = anim_cluster_info['k']
    sil_a = anim_cluster_info['silhouette']
    add_text(sl, f'k = {k_a} clusters  ·  silhouette score = {sil_a:.3f}  ·  {len(df_anim_cluster[~df_anim_cluster.is_null_prompt]):,} English animation prompts clustered',
             0.5, 1.0, 12.3, 0.32, 9.5, SEC)
    add_img(sl, CHART_ANIM_CLUSTERS, 0.5, 1.38, 6.8, 5.9)
    # All-cluster summary table
    add_text(sl, 'All Cluster Themes', 7.5, 1.38, 5.5, 0.32, 10, DARK, bold=True)
    y_t = 1.78
    total_a = sum(anim_cluster_info['sizes'].values())
    for c in range(k_a):
        fill_c = LT_GRN if c % 2 == 0 else BG
        cnt   = anim_cluster_info['sizes'][c]
        pct_c = cnt / total_a * 100
        lbl   = theme_label(anim_cluster_info['terms'][c])
        add_rect(sl, 7.5, y_t, 5.5, 0.54, fill_c)
        add_text(sl, f'C{c+1}', 7.6, y_t+0.04, 0.5, 0.24, 9.5, GREEN, bold=True)
        add_text(sl, lbl[:42], 8.15, y_t+0.04, 4.65, 0.24, 9.5, DARK, bold=True)
        add_text(sl, f'{cnt:,} prompts  ({pct_c:.1f}%)', 8.15, y_t+0.30, 4.65, 0.20, 8, SEC)
        y_t += 0.58
else:
    add_text(sl, 'Insufficient animation prompts for clustering', 0.5, 2.0, 12, 0.5, 12, MUTED)

# Deep-dive slides for each animation cluster pair
deep_dive_slides(prs, anim_cluster_info, 'Animation Flow', GREEN)

# ──────────────────────────────────────────────────
# Slide 8: Animation Prompt Quality Tiers
sl = new_slide(prs)
slide_header(sl, 'Animation Flow — Prompt Quality Tiers', 'Vague/Minimal · Basic Intent · Detailed Brief + Intent categories', accent=GREEN)

add_img(sl, CHART_S4_TIERS, 0.5, 1.05, 12.3, 4.5)

add_rect(sl, 0.5, 5.65, 12.3, 1.6, LT_GRN)
add_text(sl, 'Tier Interpretation & Actions', 0.65, 5.72, 12.0, 0.32, 10.5, GREEN, bold=True)
bullets = [
    f"Tier 1 ({tier_pct.get('Tier 1 — Vague/Minimal',0):.0f}%): 'animate my logo' — users know what they want but give no style/motion detail. Need: guided prompt templates or style picker.",
    f"Tier 2 ({tier_pct.get('Tier 2 — Basic Intent',0):.0f}%): Clear request, no timing/colour detail. Opportunity: prompt enrichment suggestions after submission.",
    f"Tier 3 ({tier_pct.get('Tier 3 — Detailed Brief',0):.0f}%): Power users who know what they want — these likely produce the best outputs. Study their prompts as templates.",
]
bullet_text(sl, bullets, 0.65, 6.07, 12.0, 1.1, size=9.5, color=DARK)

# ──────────────────────────────────────────────────
# Slide 9: Language Coverage Summary
sl = new_slide(prs)
slide_header(sl, 'Language Coverage Summary',
             f'{n_langs_all} unique languages detected across both flows · Non-English prompt volume by language', accent=OLIVE)

stat_box(sl, str(n_langs_vid),  f'Languages\n(Video flow)',      0.5,  1.05, 3.0, 1.05, LT_WARM, OLIVE)
stat_box(sl, str(n_langs_anim), f'Languages\n(Animation flow)',  3.7,  1.05, 3.0, 1.05, LT_WARM, OLIVE)
stat_box(sl, str(n_langs_all),  f'Unique languages\n(combined)', 6.9,  1.05, 3.0, 1.05, LT_WARM, OLIVE)
stat_box(sl, f'{non_en_vid_pct}%',  f'Non-English\n(Video)',     10.1, 1.05, 3.1, 1.05, LT_BLUE, BLUE)

add_img(sl, CHART_S5_LANG_COVERAGE, 0.5, 2.25, 13.2, 5.0)

# ──────────────────────────────────────────────────
# Slide 10: Language Distribution
sl = new_slide(prs)
slide_header(sl, 'Language Distribution', f'Top 10 languages per flow · Localisation opportunities (>50 prompts)', accent=OLIVE)

add_img(sl, CHART_S5_LANG_VID,  0.5, 1.05, 6.2, 4.2)
add_img(sl, CHART_S5_LANG_ANIM, 6.9, 1.05, 6.2, 4.2)

add_rect(sl, 0.5, 5.4, 12.3, 1.85, LT_WARM)
add_text(sl, 'Localisation Opportunities (>50 prompts in that language):', 0.65, 5.48, 12.0, 0.32, 10.5, OLIVE, bold=True)
loc_text = ', '.join(loc_opps) if loc_opps else 'None detected in this dataset window'
add_text(sl, loc_text, 0.65, 5.82, 12.0, 0.5, 10, DARK)
add_text(sl, 'Non-English prompts are included in all other analyses — they are not filtered out.',
         0.65, 6.35, 12.0, 0.32, 9, SEC, italic=True)

# ──────────────────────────────────────────────────
# Slide 10: Null Prompt Behaviour
sl = new_slide(prs)
slide_header(sl, 'Null Prompt Behaviour', 'Cross-tabs · time pattern · repeat submitters · UX hypotheses', accent=RED)

stat_box(sl, f'{len(null_vid):,}',  f'Video null prompts\n({stats_vid["null_rate"]:.1%})',  0.5, 1.1, 3.0, 1.0, LT_RED, RED)
stat_box(sl, f'{len(null_anim):,}', f'Anim null prompts\n({stats_anim["null_rate"]:.1%})', 3.7, 1.1, 3.0, 1.0, LT_RED, RED)
stat_box(sl, f'{(null_by_user_vid>1).sum()}',  'Repeat null (video)',  6.9, 1.1, 2.8, 1.0, LT_WARM, OLIVE)
stat_box(sl, f'{(null_by_user_anim>1).sum()}', 'Repeat null (anim)',  9.9, 1.1, 2.8, 1.0, LT_WARM, OLIVE)

add_img(sl, CHART_S6_NULL, 0.5, 2.3, 8.0, 4.9)

add_rect(sl, 8.7, 2.3, 4.4, 4.9, LT_RED)
add_text(sl, 'UX Hypotheses', 8.85, 2.4, 4.1, 0.35, 11, RED, bold=True)
hypos = [
    f"VIDEO: {null_upload.loc['video','null_rate'] if 'video' in null_upload.index else 0:.1f}% of video-upload users have null prompts → "
    "they uploaded an asset and expect the product to auto-generate the script. Add: 'Let AI write the script from your video' toggle.",
    f"VIDEO: {null_upload.loc['doc','null_rate'] if 'doc' in null_upload.index else 0:.1f}% of doc-upload users have null prompts → "
    "same pattern — the doc is the prompt. Confirm intent with 'Use document as script source?' CTA.",
    "ANIMATION: No upload context for null prompts → likely accidental submit, testing, or confusion. Add: empty-state message in prompt field with example.",
]
bullet_text(sl, hypos, 8.85, 2.8, 4.1, 4.2, size=9, color=DARK)

# ──────────────────────────────────────────────────
# Slide 11: User Type — Gmail vs Company
sl = new_slide(prs)
slide_header(sl, 'User Type: Gmail vs Company', 'Stacked distribution · Top company domains · Behavioural cross-tabs', accent=GREEN)

add_img(sl, CHART_S8_USERTYPE, 0.5, 1.05, 5.0, 5.0)

# Top company domains table
add_text(sl, 'Top Company Domains (by prompt volume)', 5.7, 1.05, 7.4, 0.38, 10.5, DARK, bold=True)
table_top = domain_table.head(12)
headers = ['Domain', 'Video', 'Anim', 'Total']
col_w = [3.2, 1.0, 1.0, 1.0]
col_x = [5.7, 8.9, 10.0, 11.1]
y = 1.5
add_rect(sl, 5.7, y, 6.6, 0.35, DARK)
for hdr, cx, cw in zip(headers, col_x, col_w):
    add_text(sl, hdr, cx, y+0.04, cw, 0.3, 9, '#FFFFFF', bold=True)
y += 0.38
for _, row in table_top.iterrows():
    fill = LT_GRN if row.total > 10 else BG
    add_rect(sl, 5.7, y, 6.6, 0.34, fill)
    add_text(sl, str(row.domain)[:28],  col_x[0], y+0.04, col_w[0], 0.28, 8.5, DARK)
    add_text(sl, str(row.video),        col_x[1], y+0.04, col_w[1], 0.28, 8.5, DARK, align=PP_ALIGN.CENTER)
    add_text(sl, str(row.animation),    col_x[2], y+0.04, col_w[2], 0.28, 8.5, DARK, align=PP_ALIGN.CENTER)
    add_text(sl, str(row.total),        col_x[3], y+0.04, col_w[3], 0.28, 8.5, BLUE if row.total>10 else DARK,
             bold=row.total>10, align=PP_ALIGN.CENTER)
    y += 0.37

# Behavioural note
add_rect(sl, 5.7, 6.4, 7.4, 0.88, LT_BLUE)
add_text(sl, f'Animation Tier 1 (vague): Gmail {anim_gmail_t1:.1f}% vs Company {anim_company_t1:.1f}%  —  '
         f'Gmail users are more likely to submit vague animation prompts', 5.85, 6.47, 7.1, 0.38, 9.5, BLUE, bold=True)
add_text(sl, f'Video asset upload: Gmail {vid_gmail_upload:.1f}% vs Company {vid_company_upload:.1f}%  —  '
         f'Company users upload assets more frequently', 5.85, 6.85, 7.1, 0.32, 9.5, DARK)

# ──────────────────────────────────────────────────
# Slide 12: Temporal Trends
sl = new_slide(prs)
slide_header(sl, 'Temporal Trends', 'Daily & weekly volume · New vs returning user behaviour', accent=BLUE)

add_img(sl, CHART_S9_TEMPORAL, 0.5, 1.05, 12.3, 5.3)

add_rect(sl, 0.5, 6.5, 12.3, 0.82, LT_BLUE)
add_text(sl,
    f'New users: avg {first_subs.word_count.mean():.1f} words/prompt · {first_subs.is_null_prompt.mean():.1%} null rate    |    '
    f'Returning users: avg {returning_subs.word_count.mean():.1f} words/prompt · {returning_subs.is_null_prompt.mean():.1%} null rate    |    '
    f'Returning users write {"longer" if returning_subs.word_count.mean() > first_subs.word_count.mean() else "shorter"} prompts — they know the product better',
    0.65, 6.57, 12.0, 0.68, 10, BLUE, bold=False)

# ──────────────────────────────────────────────────
# Slide 13: Anomalies & Edge Cases
sl = new_slide(prs)
slide_header(sl, 'Anomalies & Edge Cases', 'Internal users · duplicates · unexpected formats · extremely long prompts', accent=OLIVE)

stat_box(sl, f'{len(df_internal):,}',  f'Internal prompts\n(excluded from all stats)',    0.5, 1.1, 3.0, 1.0, LT_WARM, OLIVE)
stat_box(sl, f'{dupes_before}',      'Duplicate guide_ids\n(removed, kept first)',        3.7, 1.1, 3.0, 1.0, LT_WARM, OLIVE)
stat_box(sl, f'{len(url_only)}',     'URL-only prompts',                                  6.9, 1.1, 2.8, 1.0, LT_RED,  RED)
stat_box(sl, f'{len(code_json)}',    'Code/JSON prompts',                                 9.9, 1.1, 2.8, 1.0, LT_RED,  RED)

add_rect(sl, 0.5, 2.3, 5.8, 4.9, LT_WARM)
add_text(sl, 'Internal / Test Prompts', 0.65, 2.4, 5.5, 0.35, 11, OLIVE, bold=True)
int_types = df_internal.flow_type.value_counts().to_dict()
add_text(sl, f"Total: {len(df_internal)} prompts from {df_internal.email.nunique()} internal users\n"
         f"Flow split: {int_types}\nAll excluded from dataset, language, cluster, and behaviour analysis.",
         0.65, 2.8, 5.5, 1.2, 10, DARK, wrap=True)

add_text(sl, 'Unexpected Formats', 0.65, 4.1, 5.5, 0.35, 11, OLIVE, bold=True)
fmt_examples = []
if len(url_only): fmt_examples.append(f'URL only: {url_only.input_prompt.iloc[0][:80]}')
if len(code_json): fmt_examples.append(f'Code/JSON: {code_json.input_prompt.iloc[0][:80]}…')
if len(single_char): fmt_examples.append(f'Single word examples: {single_char.input_prompt.head(3).tolist()}')
bullet_text(sl, fmt_examples or ['None found'], 0.65, 4.5, 5.5, 1.8, size=8.5, color=DARK)

add_rect(sl, 6.5, 2.3, 6.3, 4.9, LT_BLUE)
add_text(sl, f'Extremely Long Prompts (>2000 words)', 6.65, 2.4, 6.0, 0.35, 11, BLUE, bold=True)
add_text(sl, f"Count: {len(very_long)} prompts\nBy flow: {very_long.flow_type.value_counts().to_dict()}\n"
         f"These are likely full scripts, full documents, or transcript dumps.\n"
         f"Median chars: {int(very_long.char_count.median()) if len(very_long) else 0:,}\n"
         f"Represents {len(very_long)/max(len(df_nonnull),1):.1%} of non-null prompts.",
         6.65, 2.8, 6.0, 1.5, 10, DARK, wrap=True)

add_text(sl, 'Note on deduplication', 6.65, 4.4, 6.0, 0.32, 10, BLUE, bold=True)
add_text(sl, f'{dupes_before} duplicate guide_ids were found in the raw data. This was likely caused by a '
         'double-write in the event logging pipeline. Deduplicated by keeping the first occurrence per guide_id.',
         6.65, 4.75, 6.0, 1.2, 9.5, DARK, wrap=True)

# ──────────────────────────────────────────────────
# Slide 14: UX Implications & Recommended Actions
sl = new_slide(prs)
slide_header(sl, 'UX Implications & Recommended Actions', 'One prioritised action per major insight', accent=RED)

actions = [
    ('Doc Pasting → Upload Discovery',
     f'{len(defA):,} prompts >1500 chars with no upload',
     'Surface "Upload a document" CTA when prompt field exceeds ~500 chars. Detect paste events.',
     RED),
    ('Null Video Prompts → Asset-Driven Script',
     f'{stats_vid["null_rate"]:.1%} null rate in video flow; highest in video/doc uploads',
     'Add "Generate script from my video/doc" as a first-class option — not just an empty prompt.',
     RED),
    ('Animation Tier 1 → Guided Prompting',
     f'{tier_pct.get("Tier 1 — Vague/Minimal",0):.0f}% of animation prompts are ≤5 words',
     'After short prompt submit, show style picker + examples: "Which style fits best?"',
     OLIVE),
    ('Localisation',
     f'{len(loc_opps)} languages with >50 prompts: {", ".join(loc_opps[:4])}',
     'Prioritise UI translation for top non-English languages. Detect browser locale and offer switch.',
     OLIVE),
    ('Company Onboarding',
     f'{ut_pct(ut_vid,"Company"):.0f}% of video users are company emails; {len(power_domains)} power domains',
     'Build enterprise onboarding flow with template library (SOPs, onboarding, product demos).',
     GREEN),
    ('Animation Gmail Users → Prompt Enrichment',
     f'Gmail animation users submit Tier 1 at {anim_gmail_t1:.0f}% vs company {anim_company_t1:.0f}%',
     'Show "Improve my prompt" suggestions after vague submits for personal users.',
     GREEN),
]

y = 1.1
for i, (title, data_pt, action, color) in enumerate(actions):
    col = 0.5 if i < 3 else 6.7
    row_y = 1.1 + (i % 3) * 2.1
    fill = LT_RED if color==RED else (LT_WARM if color==OLIVE else LT_GRN)
    add_rect(sl, col, row_y, 5.9, 2.0, fill)
    add_rect(sl, col, row_y, 5.9, 0.32, color)
    add_text(sl, title, col+0.1, row_y+0.04, 5.7, 0.26, 9.5, '#FFFFFF', bold=True)
    add_text(sl, f'Data: {data_pt}', col+0.1, row_y+0.38, 5.7, 0.3, 8.5, SEC)
    add_text(sl, f'→ {action}',      col+0.1, row_y+0.7,  5.7, 1.2, 9.5, DARK, wrap=True)

# ─────────────────────────────────────────────────────────────────────────────
# SAVE PPTX
# ─────────────────────────────────────────────────────────────────────────────
prs.save(PPTX_PATH)
print(f"\n✓ Saved PPTX: {PPTX_PATH} ({len(prs.slides)} slides)")

# ─────────────────────────────────────────────────────────────────────────────
# FINDINGS SUMMARY DICT
# ─────────────────────────────────────────────────────────────────────────────
def top3_langs(tbl):
    return tbl[tbl.Code != 'undetermined'].head(3).Language.tolist()

findings_summary = {
    "total_prompts": len(df),
    "unique_users": int(df.email.nunique()),
    "null_rate_video": round(stats_vid['null_rate'], 4),
    "null_rate_animation": round(stats_anim['null_rate'], 4),
    "top_3_languages_video": top3_langs(lang_tbl_vid),
    "top_3_languages_animation": top3_langs(lang_tbl_anim),
    "top_intent_video": theme_label(vid_cluster_info['terms'][0]) if vid_cluster_info else 'N/A',
    "top_intent_animation": theme_label(anim_cluster_info['terms'][0]) if anim_cluster_info else 'N/A',
    "document_pasting_count_defA": len(defA),
    "document_pasting_count_defB": len(defB),
    "localisation_opportunity_languages": loc_opps,
    "gmail_pct_video": ut_pct(ut_vid, 'Gmail'),
    "gmail_pct_animation": ut_pct(ut_anim, 'Gmail'),
    "company_pct_video": ut_pct(ut_vid, 'Company'),
    "company_pct_animation": ut_pct(ut_anim, 'Company'),
    "top_5_company_domains": domain_table.head(5).domain.tolist(),
    "internal_rows": len(df_internal),
    "duplicate_guide_ids_removed": dupes_before,
    "doc_paste_pct_defA": round(len(defA)/max(len(df_vid_nonnull),1)*100, 1),
    "doc_paste_pct_defB": round(len(defB)/max(len(df_vid_nonnull),1)*100, 1),
    "animation_tier1_pct": round(tier_pct.get('Tier 1 — Vague/Minimal', 0), 1),
    "animation_tier2_pct": round(tier_pct.get('Tier 2 — Basic Intent', 0), 1),
    "animation_tier3_pct": round(tier_pct.get('Tier 3 — Detailed Brief', 0), 1),
    "repeat_null_users_video": int((null_by_user_vid > 1).sum()),
    "repeat_null_users_animation": int((null_by_user_anim > 1).sum()),
    "url_only_prompts": len(url_only),
    "code_json_prompts": len(code_json),
    "very_long_prompts_2000w": len(very_long),
}

class NumpyEncoder(json.JSONEncoder):
    def default(self, obj):
        if isinstance(obj, (np.integer,)): return int(obj)
        if isinstance(obj, (np.floating,)): return float(obj)
        if isinstance(obj, np.ndarray): return obj.tolist()
        return super().default(obj)

print("\n" + "="*60)
print("FINDINGS SUMMARY")
print("="*60)
print(json.dumps(findings_summary, indent=2, cls=NumpyEncoder))
print("\n✓ Analysis complete.")
print(f"  Charts: {OUT_DIR}/")
print(f"  PPTX:   {PPTX_PATH}")
