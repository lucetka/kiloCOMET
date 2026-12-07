## kiloCOMETpreload.py

import io
import re
import html
import time
import zipfile
from datetime import date
from pathlib import Path
from urllib.parse import quote

import pandas as pd
import plotly.express as px
import requests
import streamlit as st

st.set_page_config(page_title="COMET", page_icon="☄️", layout="wide")

APP_DIR = Path(__file__).resolve().parent
PROMPT_DIR = APP_DIR / "prompts"
OPENALEX_BASE = "https://api.openalex.org/works"
QUERY_SHEET = "OpenAlex Queries"
REQUIRED_COLUMNS = ["Topic_ID", "Topic", "Description", "Suggested_Angle", "Query_Type", "Title_Search_Expression"]

def parse_top_topics(val):
    if pd.isna(val):
        return []
    return [t.strip() for t in str(val).split(';') if t.strip()]

def compute_umbrella_presence(df, umbrella_topics):
    """Calculate per-journal share of articles having umbrella topic at #1 vs #2/#3."""
    umbrella_set = set(umbrella_topics)
    records = []
    for journal, grp in df.groupby('Source Title'):
        total = len(grp)
        in_primary = 0
        in_secondary_only = 0
        for _, row in grp.iterrows():
            pt = str(row['primary_topic']).strip()
            top_list = parse_top_topics(row['TopicsTopN'])
            if pt in umbrella_set:
                in_primary += 1
            elif any((t in umbrella_set for t in top_list)):
                in_secondary_only += 1
        any_umbrella = in_primary + in_secondary_only
        records.append({'Journal': journal, 'Total Articles': total, 'Umbrella is #1 (Primary)': in_primary, '#1 Share (%)': round(in_primary / total * 100, 1) if total else 0.0, 'Umbrella is #2 or #3': in_secondary_only, '#2/#3 Share (%)': round(in_secondary_only / total * 100, 1) if total else 0.0, 'Total Umbrella Share (%)': round(any_umbrella / total * 100, 1) if total else 0.0})
    res = pd.DataFrame(records).sort_values('Total Articles', ascending=False)
    return res

def apply_routing(df, umbrella_topics, core_journals, broad_journals, min_cluster_size, misc_label='Emerging & Cross-Cutting Mechanisms', broad_eligibility='Umbrella must be primary'):
    work = df.copy()
    umbrella_set = set(umbrella_topics)
    if 'Raw_PrimaryTopic' not in work.columns:
        work['Raw_PrimaryTopic'] = work['primary_topic']
    work['_parsed_topics'] = work['TopicsTopN'].apply(parse_top_topics)
    keep_mask = []
    resolved_topics = []
    routing_notes = []
    for _, row in work.iterrows():
        journal = str(row['Source Title']).strip()
        raw_pt = str(row['Raw_PrimaryTopic']).strip()
        top_list = row['_parsed_topics']
        is_core = journal in core_journals
        is_broad = journal in broad_journals
        has_umbrella_anywhere = any((t in umbrella_set for t in top_list)) or raw_pt in umbrella_set
        umbrella_is_primary = raw_pt in umbrella_set
        if not is_core and (not is_broad):
            keep_mask.append(False)
            resolved_topics.append(None)
            routing_notes.append('Excluded journal')
            continue
        if is_broad:
            broad_is_eligible = umbrella_is_primary if broad_eligibility == 'Umbrella must be primary' else has_umbrella_anywhere
            if not broad_is_eligible:
                keep_mask.append(False)
                resolved_topics.append(None)
                routing_notes.append('Broad journal excluded by umbrella eligibility rule')
                continue
        keep_mask.append(True)
        if raw_pt in umbrella_set:
            non_umbrella = [t for t in top_list if t not in umbrella_set]
            if non_umbrella:
                resolved_topics.append(non_umbrella[0])
                routing_notes.append('Promoted #2 topic from TopicsTopN')
            else:
                resolved_topics.append(raw_pt)
                routing_notes.append('Kept umbrella (no secondary topic available)')
        else:
            resolved_topics.append(raw_pt)
            routing_notes.append('Kept original primary_topic')
    work['Routing_Note'] = routing_notes
    work['primary_topic'] = resolved_topics
    filtered = work[keep_mask].copy()
    filtered.drop(columns=['_parsed_topics'], inplace=True)
    counts = filtered['primary_topic'].value_counts()
    small_topics = set(counts[counts < min_cluster_size].index)
    filtered['PreBucket_Topic'] = filtered['primary_topic']
    filtered.loc[filtered['primary_topic'].isin(small_topics), 'primary_topic'] = misc_label
    sort_cols = [c for c in ['primary_topic', 'Source Title', 'Article Title'] if c in filtered.columns]
    filtered.sort_values(by=sort_cols, inplace=True)
    filtered.reset_index(drop=True, inplace=True)
    return (filtered, work)

def create_cluster_safe_chunks(df, target_chunk_size):
    """
    Pack whole primary_topic groups into chunks using First-Fit Decreasing
    so no primary_topic is ever split across files and chunk sizes stay balanced.
    """
    if target_chunk_size <= 0 or len(df) <= target_chunk_size:
        meta = [{'Chunk': 'chunk_1.csv', 'Articles': len(df), 'Topic Clusters': df['primary_topic'].nunique(), 'Included Topics': ', '.join(df['primary_topic'].value_counts().index.tolist())}]
        return ([('chunk_1.csv', df)], pd.DataFrame(meta))
    topic_groups = [(topic, grp) for topic, grp in df.groupby('primary_topic', sort=False)]
    topic_groups.sort(key=lambda x: len(x[1]), reverse=True)
    bins = []
    for topic, grp in topic_groups:
        grp_len = len(grp)
        placed = False
        for b in bins:
            if b['rows'] + grp_len <= target_chunk_size:
                b['parts'].append(grp)
                b['topics'].append(f'{topic} ({grp_len})')
                b['rows'] += grp_len
                placed = True
                break
        if not placed:
            bins.append({'rows': grp_len, 'parts': [grp], 'topics': [f'{topic} ({grp_len})']})
    chunks = []
    meta_rows = []
    for i, b in enumerate(bins, start=1):
        fname = f'chunk_{i}.csv'
        chunk_df = pd.concat(b['parts'], ignore_index=True)
        chunks.append((fname, chunk_df))
        meta_rows.append({'Chunk': fname, 'Articles': b['rows'], 'Topic Clusters': len(b['topics']), 'Included Topics': '; '.join(b['topics'])})
    return (chunks, pd.DataFrame(meta_rows))

def load_workbook(uploaded_file):
    """Read all sheets and return {sheet_name: dataframe}."""
    uploaded_file.seek(0)
    return pd.read_excel(uploaded_file, sheet_name=None, engine='openpyxl')

def validate_query_sheet(df):
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError("The 'OpenAlex Queries' sheet is missing required columns: " + ', '.join(missing))

def reconstruct_abstract(inverted_index):
    """Convert OpenAlex abstract_inverted_index to readable text."""
    if not isinstance(inverted_index, dict) or not inverted_index:
        return None
    words = []
    for word, positions in inverted_index.items():
        if not isinstance(positions, list):
            continue
        for position in positions:
            words.append((position, word))
    words.sort(key=lambda x: x[0])
    return ' '.join((word for _, word in words))

def extract_journal(work):
    try:
        return work['primary_location']['source']['display_name']
    except (TypeError, KeyError):
        return None

def extract_landing_page(work):
    try:
        return work['primary_location']['landing_page_url']
    except (TypeError, KeyError):
        return None

def extract_authors(work):
    names = []
    for authorship in work.get('authorships', []) or []:
        author = authorship.get('author') or {}
        name = author.get('display_name')
        if name:
            names.append(name)
    return '; '.join(names) if names else None

def query_openalex(search_expression, abstract_expression=None, api_key=None, from_date='2024-01-01', per_page=25, timeout=60):
    """
    Run one OpenAlex title-only novelty query.
    Returns total match count, result records, and a safe request URL.
    """
    filter_parts = ['type:review', f'from_publication_date:{from_date}', f'title.search:{search_expression}']
    if abstract_expression:
        filter_parts.append(f'abstract.search:{abstract_expression}')
    filter_text = ','.join(filter_parts)
    params = {'filter': filter_text, 'per_page': str(per_page), 'select': 'id,doi,display_name,publication_year,publication_date,cited_by_count,primary_location,authorships,abstract_inverted_index'}
    if api_key and api_key.strip():
        params['api_key'] = api_key.strip()
    response = requests.get(OPENALEX_BASE, params=params, headers={'Accept': 'application/json', 'User-Agent': 'OpenAlex-Novelty-Checker/0.1'}, timeout=timeout)
    response.raise_for_status()
    payload = response.json()
    total_matches = payload.get('meta', {}).get('count', 0)
    results = payload.get('results', [])
    safe_request_url = response.url
    if api_key and api_key.strip():
        safe_request_url = safe_request_url.replace(api_key.strip(), '[REDACTED]')
    return (total_matches, results, safe_request_url)

def run_queries(query_df, api_key=None, from_date='2024-01-01'):
    output_rows = []
    status_rows = []
    progress = st.progress(0)
    status_text = st.empty()
    total_queries = len(query_df)
    for i, (_, query_row) in enumerate(query_df.iterrows(), start=1):
        topic_id = str(query_row['Topic_ID'])
        topic = str(query_row['Topic'])
        query_type = str(query_row['Query_Type'])
        search_expression = str(query_row['Title_Search_Expression'])
        abstract_value = query_row.get('Abstract_Search_Expression')
        abstract_expression = str(abstract_value).strip() if pd.notna(abstract_value) and str(abstract_value).strip() else None
        status_text.write(f'Running {i}/{total_queries}: {topic_id} · {query_type}')
        try:
            total_matches, works, request_url = query_openalex(search_expression=search_expression, abstract_expression=abstract_expression, api_key=api_key, from_date=from_date)
            status_rows.append({'Topic_ID': topic_id, 'Topic': topic, 'Query_Type': query_type, 'Title_Search_Expression': search_expression, 'Abstract_Search_Expression': abstract_expression, 'Total_OpenAlex_Matches': total_matches, 'Returned_Results': len(works), 'Status': 'Success', 'Error': None, 'Request_URL': request_url})
            for work in works:
                output_rows.append({'Topic_ID': topic_id, 'Topic': topic, 'Description': query_row['Description'], 'Suggested_Angle': query_row['Suggested_Angle'], 'Query_Type': query_type, 'Title_Search_Expression': search_expression, 'Abstract_Search_Expression': abstract_expression, 'Total_OpenAlex_Matches': total_matches, 'Publication_Year': work.get('publication_year'), 'Publication_Date': work.get('publication_date'), 'Title': work.get('display_name'), 'Journal': extract_journal(work), 'Authors': extract_authors(work), 'DOI': work.get('doi'), 'Cited_By_Count': work.get('cited_by_count'), 'OpenAlex_ID': work.get('id'), 'Landing_Page_URL': extract_landing_page(work), 'Abstract': reconstruct_abstract(work.get('abstract_inverted_index'))})
        except Exception as exc:
            status_rows.append({'Topic_ID': topic_id, 'Topic': topic, 'Query_Type': query_type, 'Title_Search_Expression': search_expression, 'Abstract_Search_Expression': abstract_expression, 'Total_OpenAlex_Matches': None, 'Returned_Results': 0, 'Status': 'ERROR', 'Error': str(exc), 'Request_URL': None})
        progress.progress(i / total_queries)
        time.sleep(1.1)
    status_text.empty()
    results_df = pd.DataFrame(output_rows)
    status_df = pd.DataFrame(status_rows)
    return (results_df, status_df)

def build_output_workbook(original_sheets, results_df, status_df):
    """
    Preserve the original workbook sheets and append/replace:
    - OpenAlex Results
    - OpenAlex Query Status
    """
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for sheet_name, df in original_sheets.items():
            if sheet_name in {'OpenAlex Results', 'OpenAlex Query Status'}:
                continue
            df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        status_df.to_excel(writer, sheet_name='OpenAlex Query Status', index=False)
        results_df.to_excel(writer, sheet_name='OpenAlex Results', index=False)
    output.seek(0)
    return output

def read_prompt(name):
    return (PROMPT_DIR / name).read_text(encoding="utf-8-sig")

def clean_name(value, fallback="commissioning_project"):
    value = re.sub(r"[^A-Za-z0-9._-]+", "_", (value or "").strip()).strip("._")
    return value or fallback

def make_preamble(step_name, fields, optional_openalex=False):
    rows = []
    for label, value in fields:
        value = (value or "").strip()
        if value:
            rows.append(f"{label}:\n{value}")
    extra = ""
    if optional_openalex:
        extra = ("\n\nOPTIONAL OPENALEX STEP:\nThe OpenAlex novelty-check workbook is optional. "
                 "If it is not supplied, complete the synthesis from the available Step 1 datasets and Step 2 workbooks, "
                 "and clearly mark OpenAlex-specific evidence as not supplied rather than treating its absence as evidence.")
    body = "\n\n".join(rows) if rows else "No additional editor instructions were supplied."
    return f"""ADDITIONAL INFORMATION AND INSTRUCTIONS FROM THE EDITOR — {step_name}

The following information and requests were provided by the editor. You must take them into account when performing the prompt below. Treat them as additional context and requirements. They do not replace or override the workflow, evidence, output, or failure rules in the main prompt unless the editor explicitly states otherwise.

{body}{extra}

---

MAIN PROMPT

"""

def protocol_html(project, inputs, step0_status, intends_step3):
    def esc(x): return html.escape(str(x or ""))
    sections = []
    for title, values in inputs:
        lis = "".join(f"<dt>{esc(k)}</dt><dd>{esc(v) if v else '<em>Not supplied</em>'}</dd>" for k, v in values)
        sections.append(f"<h2>{esc(title)}</h2><dl>{lis}</dl>")
    template = """<!doctype html><html><head><meta charset='utf-8'><title>__TITLE__ workflow protocol</title>
<style>body{font-family:Arial,sans-serif;max-width:1050px;margin:36px auto;padding:0 24px;color:#222}h1{margin-bottom:4px}h2{border-top:1px solid #ddd;padding-top:22px;margin-top:30px}.flow{padding:14px;background:#f4f6f8;border-radius:8px}dt{font-weight:700;margin-top:12px}dd{margin:4px 0 0 0;white-space:pre-wrap}li{margin:8px 0}</style></head><body>
<h1>__TITLE__</h1><p>COMET commissioning workflow protocol · __DATE__</p>
<p class='flow'><strong>Workflow:</strong> Step 0 Prepare (optional) → Step 1 Topic generation in Copilot → Step 2 Web validation and author search in Copilot → Step 3 OpenAlex novelty check (optional) → Step 4 Final synthesis in Copilot.</p>
<h2>Run record</h2><dl><dt>Dataset preparation status</dt><dd>__STEP0__</dd><dt>Step 3 OpenAlex check planned</dt><dd>__STEP3__</dd></dl>
__SECTIONS__
<h2>Copilot cookbook</h2><ol>
<li>For each dataset or chunk, start a new Copilot chat. Paste the generated Step 1 prompt, attach the customized Step 2 template, and attach one dataset/chunk. Run Step 1.</li>
<li>Copy the complete STEP 2 READY PROMPT produced by Step 1 into a new Copilot chat. Run it with web access and download the resulting Excel workbook.</li>
<li>Optional: upload each Step 2 workbook to COMET's OpenAlex Novelty Check tab and download the enriched workbook.</li>
<li>Start a new Copilot chat for final synthesis. Paste the generated Step 4 prompt and attach all original datasets/chunks, all Step 2 workbooks, and any optional OpenAlex-enriched workbooks.</li>
</ol></body></html>"""
    return (template.replace("__TITLE__", esc(project)).replace("__DATE__", date.today().isoformat())
            .replace("__STEP0__", esc(step0_status)).replace("__STEP3__", "Yes" if intends_step3 else "No")
            .replace("__SECTIONS__", "".join(sections)))

######################
import json
from openpyxl.styles import Font, PatternFill, Alignment

KILO_CHAT_URL = "https://" + "api.kilo.ai" + "/api/gateway/chat/completions"
KILO_DEFAULT_MODEL = "kilo-auto/free"
S2_SEARCH_URL = "https://" + "api.semanticscholar.org" + "/graph/v1/paper/search"


def call_kilo_llm(prompt: str, model: str = KILO_DEFAULT_MODEL, temperature: float = 0.25, json_mode: bool = True) -> str:
    """Call Kilo Gateway's free auto-router without an API key."""
    headers = {"Content-Type": "application/json"}
    payload = {
        "model": model,
        "temperature": temperature,
        "messages": [{"role": "user", "content": prompt}],
    }
    if json_mode:
        payload["response_format"] = {"type": "json_object"}
    r = requests.post(KILO_CHAT_URL, headers=headers, json=payload, timeout=180)
    if not r.ok:
        raise RuntimeError(f"Kilo Gateway HTTP {r.status_code}: {r.text[:400]}")
    data = r.json()
    return (data.get("choices") or [{}])[0].get("message", {}).get("content", "").strip()


def extract_json_safe(raw: str) -> dict:
    """Extract JSON from LLM output even if wrapped in markdown fences."""
    if not raw:
        return {}
    s = re.sub(r"^```(?:json)?\s*", "", raw.strip(), flags=re.IGNORECASE)
    s = re.sub(r"\s*```$", "", s)
    try:
        return json.loads(s)
    except Exception:
        m = re.search(r"\{[\s\S]*\}", s)
        if m:
            try:
                return json.loads(m.group(0))
            except Exception:
                return {}
        return {}

def search_web_ddg(query: str, max_results: int = 5) -> list[dict]:
    """Run live DuckDuckGo web search (no API key needed)."""
    try:
        from ddgs import DDGS
        with DDGS() as ddgs:
            hits = list(ddgs.text(query, max_results=max_results))
        return [
            {
                "title": h.get("title", ""),
                "snippet": h.get("body", ""),
                "url": h.get("href", ""),
            }
            for h in hits
        ]
    except Exception as e:
        return [{"title": "Web search note", "snippet": str(e), "url": ""}]



def fetch_openalex_work_by_doi(doi: str) -> dict:
    """Fetch authorships, institutions, and year for a DOI from OpenAlex (free, no key needed)."""
    if not doi or not doi.startswith("http"):
        return {}
    clean_doi = doi.strip()
    url = "https://" + "api.openalex.org" + f"/works/{clean_doi}"
    #url = "https://" + "api.openalex.org" + f"/works/{clean_doi}"


    try:
        r = requests.get(url, headers={"User-Agent": "COMET-Demo/0.1"}, timeout=15)
        if not r.ok:
            return {}
        w = r.json()
        authors = []
        for a in (w.get("authorships") or []):
            name = (a.get("author") or {}).get("display_name", "")
            insts = [i.get("display_name", "") for i in (a.get("institutions") or []) if i.get("display_name")]
            is_corr = bool(a.get("is_corresponding"))
            if name:
                authors.append({
                    "name": name,
                    "affiliation": "; ".join(insts) if insts else "?",
                    "is_corresponding": is_corr,
                })
        return {
            "doi": clean_doi,
            "title": w.get("display_name", ""),
            "year": w.get("publication_year"),
            "authors": authors,
        }
    except Exception:
        return {}


def run_demo_step1(sample_df: pd.DataFrame, journal_ctx: str, extra_ctx: str, max_topics: int = 3) -> list[dict]:
    """Step 1: Offline topic generation from sample dataframe using Kilo Gateway."""
    records = []
    for idx, row in sample_df.iterrows():
        pt = row.get("PrimaryTopic") or row.get("primary_topic") or ""
        yr = row.get("PublicationYear") or row.get("publication_year") or ""
        jn = row.get("JournalOrVenue") or row.get("Source Title") or ""
        ti = row.get("Title") or row.get("Article Title") or ""
        ab = row.get("Abstract") or row.get("abstract") or ""
        doi = row.get("DOI") or row.get("doi") or f"row_{idx}"
        records.append({
            "doi": str(doi).strip(),
            "year": str(yr).strip(),
            "primary_topic": str(pt).strip(),
            "topics_top_n": str(row.get("TopicsTopN", "") or ""),
            "journal": str(jn).strip(),
            "title": str(ti).strip()[:300],
            "abstract": str(ab).strip()[:1200],
        })

    prompt = f"""You are an expert scientific editor identifying Review article topics from primary research.
Analyze ONLY the supplied papers below. Propose up to {max_topics} strong, problem-centric Review topics (each supported by at least 2-3 supplied papers).

Editor context:
- Target journal / area: {journal_ctx or 'General life/biomedical sciences'}
- Additional instructions: {extra_ctx or 'None'}

Return ONLY valid JSON matching this exact schema:
{{
  "topics": [
    {{
      "topic_id": "T01",
      "topic_label": "Max six words label",
      "concise_description": "One sentence describing the underlying scientific problem.",
      "proposed_review_angle": "One to two sentences describing the distinctive synthesis angle.",
      "search_queries": [
        "concise 3-5 word query for existing reviews",
        "concise 3-5 word query for recent primary research"
      ],
      "openalex_novelty_queries": {{
        "broad": {{
          "title_query": "(concept A OR synonym A) AND concept B",
          "abstract_query": ""
        }},
        "angle_specific": {{
          "title_query": "(concept A OR synonym A) AND concept B",
          "abstract_query": "(distinctive mechanism OR problem)"
        }}
      }},
      "supporting_articles": [
        {{"short_title": "Exact title from dataset", "doi_id": "Exact doi value from dataset (e.g. https://doi.org...)", "year": "Exact year from dataset"}}
      ]
    }}
  ]
}}

Rules:
- Copy exact `doi` and `year` values from the supplied dataset into `supporting_articles`.
- For `broad.abstract_query`, ALWAYS return an empty string "".
- For OpenAlex queries, use uppercase AND/OR, parentheses around OR groups, NO publication years, NO generic words like 'review', 'recent', 'advances', 'novel'.

DATASET ({len(records)} papers):
{json.dumps(records, ensure_ascii=False)}
"""
    raw = call_kilo_llm(prompt, temperature=0.25, json_mode=True)
    data = extract_json_safe(raw)
    return data.get("topics") if isinstance(data.get("topics"), list) else []

#new
def search_semantic_scholar(query: str, limit: int = 6, pub_types: str | None = None) -> list[dict]:
    """Run neural/semantic academic search via Semantic Scholar (no API key needed)."""
    try:
        params = {
            "query": query,
            "limit": limit,
            "year": "2023-",
            "fields": "title,year,publicationTypes,authors,venue,externalIds,abstract",
        }
        if pub_types:
            params["publicationTypes"] = pub_types
        r = requests.get(S2_SEARCH_URL, params=params, timeout=20)
        if not r.ok:
            return []
        papers = r.json().get("data", []) or []
        out = []
        for p in papers:
            ptypes = p.get("publicationTypes") or []
            if pub_types == "JournalArticle" and "Review" in ptypes:
                continue
            authors = ", ".join(a.get("name", "") for a in (p.get("authors") or [])[:4])
            doi = (p.get("externalIds") or {}).get("DOI", "")
            out.append({
                "title": p.get("title", ""),
                "year": p.get("year"),
                "types": ptypes,
                "authors": authors,
                "venue": p.get("venue", ""),
                "doi": ("https://doi.org/" + doi) if doi else "",
                "abstract": (p.get("abstract") or "")[:400],
            })
        return out
    except Exception:
        return []


def run_demo_step2(topics: list[dict], journal_ctx: str, geo_ctx: str) -> dict[str, pd.DataFrame]:
    """Step 2: Grounded author lookup via OpenAlex DOI + split Semantic Scholar (Reviews vs Primary) + DuckDuckGo + Kilo synthesis."""
    overview_rows = []
    author_rows = []
    evidence_rows = []
    oa_query_rows = []

    for t in topics:
        tid = t.get("topic_id", "T01")
        label = t.get("topic_label", "")
        desc = t.get("concise_description", "")
        angle = t.get("proposed_review_angle", "")
        s_queries = t.get("search_queries") or [label]
        supp_articles = t.get("supporting_articles") or []

        # 1. Fetch real authors & affiliations for every supporting DOI via OpenAlex
        enriched_supp = []
        for sa in supp_articles:
            doi_val = str(sa.get("doi_id", "")).strip()
            meta = fetch_openalex_work_by_doi(doi_val)
            time.sleep(0.25)
            enriched_supp.append({
                "title": sa.get("short_title") or meta.get("title", ""),
                "doi": doi_val,
                "year": sa.get("year") or meta.get("year") or "Unknown",
                "authors": meta.get("authors", []),
            })

        # 2. Split Semantic Scholar into Reviews (Section A) vs Primary Research Articles (Section B) + DuckDuckGo
        s2_reviews = search_semantic_scholar(label, limit=5, pub_types="Review")
        time.sleep(0.5)
        s2_primary = search_semantic_scholar(label, limit=6, pub_types="JournalArticle")
        time.sleep(0.5)
        ddg_review_hits = search_web_ddg(f"{s_queries[0]} review", max_results=4)

        val_prompt = f"""You are a senior scientific editor validating a proposed Review topic using the grounded literature and author metadata below.
RULES:
- Separate Review overlap (Section A: `semantic_scholar_reviews` and `live_web_review_hits`) from Recent Primary Research Activity (Section B: `semantic_scholar_primary_research` and `enriched_supporting_articles`).
- Extract candidate authors from BOTH `enriched_supporting_articles` (tag `author_origin` as "SOURCE_DATASET") AND from `semantic_scholar_primary_research` (tag `author_origin` as "WEB_DISCOVERED").
- For `SOURCE_DATASET` authors, prefer `is_corresponding: true`, or first/last author.
- Preserve exact `year` and `doi` values from the evidence below.
- Do NOT invent email addresses; set `email` to "?" unless explicitly present in a web snippet.

Proposed Topic ({tid}): {label}
Description: {desc}
Proposed Angle: {angle}
Target Journal: {journal_ctx or 'Not specified'}
Geographic/Author Preference: {geo_ctx or 'None'}

Enriched Supporting Dataset Articles (with OpenAlex authorships -> SOURCE_DATASET):
{json.dumps(enriched_supp, ensure_ascii=False)}

Section A — Semantic Scholar Published Reviews (2023+):
{json.dumps(s2_reviews, ensure_ascii=False)}

Section B — Semantic Scholar Primary Research Articles Only (2023+ -> WEB_DISCOVERED):
{json.dumps(s2_primary, ensure_ascii=False)}

Live Web Search Hits (Reviews):
{json.dumps(ddg_review_hits, ensure_ascii=False)}

Return ONLY valid JSON:
{{
  "priority": "HIGH or MEDIUM or LOW",
  "review_overlap": "NONE or PARTIAL or STRONG",
  "recent_activity": "HIGH or MEDIUM or LOW",
  "novelty": "HIGH or MEDIUM or LOW",
  "commissioning_potential": "HIGH or MEDIUM or LOW",
  "recommendation": "COMMISSION or REFINE or HOLD or AVOID",
  "suggested_angle_refinement": "1-2 sentences refining the angle",
  "key_evidence": "2-3 sentence editorial summary citing specific reviews vs primary papers above",
  "suggested_authors": [
    {{
      "candidate": "Full Name",
      "author_origin": "SOURCE_DATASET or WEB_DISCOVERED",
      "affiliation": "Institution from metadata or ?",
      "email": "?",
      "email_source": "OpenAlex authorship metadata or Semantic Scholar primary research (email requires publisher/web check)",
      "verification_status": "UNVERIFIED (?)",
      "supporting_source": "DOI or paper title",
      "why_suitable": "One sentence justification"
    }}
  ],
  "evidence_items": [
    {{
      "evidence_type": "Review overlap - published review OR Activity - primary research",
      "article": "Title",
      "year": "Exact publication year",
      "relevance": "e.g., Partial overlap / Direct mechanistic support",
      "doi_or_url": "DOI or URL"
    }}
  ]
}}
"""
        raw_val = call_kilo_llm(val_prompt, temperature=0.2, json_mode=True)
        v = extract_json_safe(raw_val)

        overview_rows.append({
            "Priority": v.get("priority", "MEDIUM"),
            "Topic_ID": tid,
            "Topic": label,
            "Description": desc,
            "Review overlap": v.get("review_overlap", "PARTIAL"),
            "Recent activity": v.get("recent_activity", "MEDIUM"),
            "Novelty": v.get("novelty", "MEDIUM"),
            "Commissioning potential": v.get("commissioning_potential", "MEDIUM"),
            "Recommendation": v.get("recommendation", "REFINE"),
            "Suggested angle": v.get("suggested_angle_refinement", angle),
            "Key evidence": v.get("key_evidence", ""),
        })

        for a in (v.get("suggested_authors") or []):
            author_rows.append({
                "Topic_ID": tid,
                "Topic": label,
                "Author origin": a.get("author_origin", "SOURCE_DATASET"),
                "Candidate": a.get("candidate", ""),
                "Affiliation": a.get("affiliation", "?"),
                "Email": a.get("email", "?"),
                "Email source": a.get("email_source", ""),
                "Verification status": a.get("verification_status", "UNVERIFIED (?)"),
                "Supporting DOI / source": a.get("supporting_source", ""),
                "Why suitable": a.get("why_suitable", ""),
            })

        for ev in (v.get("evidence_items") or []):
            evidence_rows.append({
                "Topic_ID": tid,
                "Topic": label,
                "Evidence type": ev.get("evidence_type", ""),
                "Article / evidence": ev.get("article", ""),
                "Year": ev.get("year", ""),
                "Overlap / relevance": ev.get("relevance", ""),
                "DOI or URL": ev.get("doi_or_url", ""),
                "Evidence source": "OpenAlex / Semantic Scholar / Live Web",
            })

        oa_q = t.get("openalex_novelty_queries") or {}
        broad_q = oa_q.get("broad") or {}
        angle_q = oa_q.get("angle_specific") or {}
        oa_query_rows.append({
            "Topic_ID": tid,
            "Topic": label,
            "Description": desc,
            "Suggested_Angle": angle,
            "Query_Type": "Broad",
            "Title_Search_Expression": broad_q.get("title_query") or label,
            "Abstract_Search_Expression": "",
        })
        oa_query_rows.append({
            "Topic_ID": tid,
            "Topic": label,
            "Description": desc,
            "Suggested_Angle": angle,
            "Query_Type": "Angle_Specific",
            "Title_Search_Expression": angle_q.get("title_query") or label,
            "Abstract_Search_Expression": angle_q.get("abstract_query") or "",
        })

    scoring_df = pd.DataFrame([
        {"Dimension": "Review overlap", "Values": "NONE / PARTIAL / STRONG"},
        {"Dimension": "Recent activity", "Values": "LOW / MEDIUM / HIGH (Primary research only)"},
        {"Dimension": "Novelty", "Values": "HIGH / MEDIUM / LOW"},
        {"Dimension": "Commissioning potential", "Values": "HIGH / MEDIUM / LOW"},
        {"Dimension": "Author origin", "Values": "SOURCE_DATASET vs WEB_DISCOVERED"},
        {"Dimension": "OpenAlex Query_Type", "Values": "Broad (title umbrella) vs Angle_Specific (title + abstract angle)"},
    ])

    return {
        "Topic overview": pd.DataFrame(overview_rows),
        "Suggested authors": pd.DataFrame(author_rows),
        "Evidence by topic": pd.DataFrame(evidence_rows),
        "OpenAlex Queries": pd.DataFrame(oa_query_rows),
        "Scoring key": scoring_df,
    }



def run_demo_step4_and_build_xlsx(
    sample_df: pd.DataFrame,
    step2_sheets: dict[str, pd.DataFrame],
    oa_results_df: pd.DataFrame,
    oa_status_df: pd.DataFrame,
) -> tuple[pd.DataFrame, bytes]:
    """Step 4: Synthesize Step 2 + Step 3 OpenAlex counts and build color-coded master Excel workbook."""
    ov_df = step2_sheets["Topic overview"].copy()

    broad_counts = {}
    angle_counts = {}
    if not oa_status_df.empty:
        for _, r in oa_status_df.iterrows():
            tid = str(r.get("Topic_ID", ""))
            cnt = r.get("Total_OpenAlex_Matches")
            if r.get("Query_Type") == "Broad":
                broad_counts[tid] = cnt
            elif r.get("Query_Type") == "Angle_Specific":
                angle_counts[tid] = cnt

    master_rows = []
    for _, r in ov_df.iterrows():
        tid = str(r["Topic_ID"])
        b_cnt = broad_counts.get(tid)
        a_cnt = angle_counts.get(tid)
        nov = str(r.get("Novelty", "")).upper()
        pot = str(r.get("Commissioning potential", "")).upper()

        if b_cnt is None or b_cnt == 0:
            flag = "INCONCLUSIVE QUERY"
        elif a_cnt is not None and a_cnt >= 5:
            flag = "MANUAL OVERLAP REVIEW"
        elif nov == "HIGH" and pot == "HIGH":
            flag = "PRIORITY"
        elif pot in {"HIGH", "MEDIUM"}:
            flag = "COMMISSION / REFINE"
        elif nov == "LOW":
            flag = "AVOID / LOW PRIORITY"
        else:
            flag = "REFINE / MANUAL REVIEW"

        pt_col = "PrimaryTopic" if "PrimaryTopic" in sample_df.columns else "primary_topic"
        matched_pt = (
            sample_df[pt_col].mode().iloc[0]
            if pt_col in sample_df.columns and not sample_df[pt_col].dropna().empty
            else ""
        )


        master_rows.append({
            "Chunk": "C1_demo",
            "Global_Topic_ID": f"C1-{tid}",
            "PrimaryTopic": matched_pt,
            "Original_Topic_ID": tid,
            "Original Step 2 priority": r.get("Priority", ""),
            "Topic": r.get("Topic", ""),
            "Description": r.get("Description", ""),
            "Review overlap": r.get("Review overlap", ""),
            "Recent activity": r.get("Recent activity", ""),
            "Novelty": r.get("Novelty", ""),
            "Commissioning potential": r.get("Commissioning potential", ""),
            "Step 2 recommendation": r.get("Recommendation", ""),
            "Suggested angle": r.get("Suggested angle", ""),
            "Key evidence": r.get("Key evidence", ""),
            "OpenAlex broad total matches": b_cnt,
            "OpenAlex angle-specific total matches": a_cnt,
            "Synthesis flag": flag,
            "Manual decision": "",
            "Editor notes": "",
        })

    master_df = pd.DataFrame(master_rows)

    summary_df = pd.DataFrame([
        {"Metric": "Total candidate topics", "Value": len(master_df)},
        {"Metric": "Chunks processed", "Value": 1},
        {"Metric": "PRIORITY topics", "Value": int((master_df["Synthesis flag"] == "PRIORITY").sum())},
        {"Metric": "COMMISSION / REFINE topics", "Value": int((master_df["Synthesis flag"] == "COMMISSION / REFINE").sum())},
        {"Metric": "OpenAlex query errors", "Value": int((oa_status_df["Status"] == "ERROR").sum()) if not oa_status_df.empty else 0},
    ])

    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        master_df.to_excel(writer, sheet_name="Commissioning Overview", index=False)
        step2_sheets["Suggested authors"].to_excel(writer, sheet_name="Suggested authors", index=False)
        step2_sheets["Evidence by topic"].to_excel(writer, sheet_name="Evidence by topic", index=False)
        step2_sheets["OpenAlex Queries"].to_excel(writer, sheet_name="OpenAlex Queries", index=False)
        oa_status_df.to_excel(writer, sheet_name="OpenAlex Query Status", index=False)
        oa_results_df.to_excel(writer, sheet_name="OpenAlex Results", index=False)

        wb = writer.book
        flag_colors = {
            "PRIORITY": "2E7D32",
            "COMMISSION / REFINE": "A5D6A7",
            "REFINE / MANUAL REVIEW": "FFE082",
            "MANUAL OVERLAP REVIEW": "FFB74D",
            "INCONCLUSIVE QUERY": "CFD8DC",
            "AVOID / LOW PRIORITY": "EF9A9A",
        }
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(wrap_text=True, vertical="center")
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 24
                for cell in col[1:]:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

        ws_ov = wb["Commissioning Overview"]
        flag_col_idx = list(master_df.columns).index("Synthesis flag") + 1
        for row_idx in range(2, len(master_df) + 2):
            c = ws_ov.cell(row=row_idx, column=flag_col_idx)
            hex_c = flag_colors.get(str(c.value), "")
            if hex_c:
                c.fill = PatternFill(start_color=hex_c, end_color=hex_c, fill_type="solid")
                if str(c.value) == "PRIORITY":
                    c.font = Font(color="FFFFFF", bold=True)

    out.seek(0)
    return master_df, out.getvalue()




######################################
st.title("☄️ COMET")
st.caption("Commissioning Orchestration, Materials & Evidence Toolkit")

#tab_workflow, tab_prep, tab_novelty, tab_help = st.tabs(["🧭 4-Step Workflow", "🧩 Dataset Prep & Routing", "🎨 OpenAlex Novelty Check", "❓ HELP"])


tab_demo, tab_workflow, tab_prep, tab_novelty, tab_help = st.tabs([
    "⚡ Live Auto-Demo (No API Key)",
    "🧭 4-Step Copilot Workflow",
    "🧩 Dataset Prep & Routing",
    "🎨 OpenAlex Novelty Check",
    "❓ HELP",
])


with tab_help:
    st.subheader("How the COMET commissioning workflow works")
    st.info("COMET prepares and tracks the workflow. It does not run the AI analysis: Steps 1, 2 and 4 are run by you in Microsoft Copilot.")
    help_image = APP_DIR / "COMET_workflow_overview.png"
    if help_image.exists():
        st.image(str(help_image), use_container_width=True)
    else:
        st.warning("Workflow overview image not found next to the app file.")

    st.markdown("## Step 1 · Generate review topics")
    st.markdown("""**Repeat for every dataset/chunk.**

- In Copilot, paste the **Step 1 prompt**.
- Attach the **Step 2 template**.
- Attach **one dataset or chunk**.
- Run Step 1.
- Copilot returns the proposed topics and the **ready-to-run Step 2 prompt**.""")

    st.markdown("## Step 2 · Validate topics & find authors")
    st.markdown("""**Repeat for every chunk.**

- Run the **Step 2 prompt generated by Step 1** in Copilot.
- No dataset attachment is needed.
- You can usually tell Copilot to **continue with Step 2 immediately** after Step 1 instead of copying the generated prompt into a new chat.
- Save the resulting **Step 2 Excel workbook**.""")

    st.markdown("## Step 3 · OpenAlex novelty check")
    st.markdown("""**Optional. Repeat for every Step 2 workbook.**

- Requires an **OpenAlex API key**.
- Open the **OpenAlex Novelty Check** tab in COMET.
- Upload the Step 2 Excel workbook.
- Run the prepared OpenAlex queries.
- Save the **OpenAlex-enriched workbook**.

If you skip Step 3, continue directly to Step 4.""")

    st.markdown("## Step 4 · Final synthesis")
    st.markdown("""**Run once after all chunks are complete.**

In Copilot:
- Paste the **Step 4 prompt**.
- Attach **all original datasets/chunks**.
- Attach **all Step 2 Excel workbooks**.
- If you ran Step 3, also attach the **OpenAlex-enriched workbooks**.
- Run Step 4 to produce the **final master commissioning workbook**.""")
    
    st.markdown("## Not integrated here, but planned and recommended: Step 5 · Upload the final master workbook to Copilot or another AI tool and ask it to validate the proposed review topics and authors.")


with tab_demo:
    st.subheader("⚡ End-to-End Automated Demo (Steps 1 → 2 → 3 → 4)")
    st.info(
        "**Demo Mode:** Runs the full (slightly modified) 4-step pipeline automatically on a small sample using strictly free tier services "
        "**Kilo Gateway** (free, no API key), **Semantic Scholar** (neural academic search), **DuckDuckGo** (live web search), "
        "and **OpenAlex** (boolean novelty check)—producing the final color-coded Excel workbook in ~45 seconds to a few minutes depending on traffic. "
        "The real (non-demo) pipeline gives better results becuase the AI parts can be performed in enterprise Copilot with much better models and on datasets with hundreds of papers at once. "
        "***Unlike the 'real' pipeline, this demo mode does not return author emails.***"
    )

    with st.expander("ℹ️ How this 1-Click Automated Demo Works (Architecture & Pipeline)", expanded=False):
        st.markdown("""
* **Purpose:** A live proof-of-concept showing that COMET's manual 4-step Copilot/Excel workflow can run end-to-end in a single click using Python, OpenAlex, Semantic Scholar, and an LLM.
* **Step 1 — Offline Topic Ideation:** Reads the first *N* primary-research papers (filtered to a single `PrimaryTopic` cluster when multiple exist) and identifies recurring scientific problems, proposed Review angles, supporting DOIs, and OpenAlex novelty search queries.
* **Step 2 — Grounded Validation & Author Discovery:**
  * **Source Authors (`SOURCE_DATASET`):** Resolves exact authors, affiliations, and corresponding-author flags for every supporting DOI directly from the **OpenAlex API**.
  * **Literature & New Authors (`WEB_DISCOVERED`):** Runs two separate **Semantic Scholar** searches (2023+)—one restricted to **Reviews** (to check saturation/overlap) and one restricted to **Primary Research Articles** (to measure recent activity and discover additional authors)—plus a live **DuckDuckGo** check.
* **Step 3 — Automated OpenAlex Novelty Counts:** Executes the generated *Broad* (title) and *Angle-Specific* (title + abstract) OpenAlex Review queries (2024+) live to count existing competing reviews.
* **Step 4 — Editorial Triage & Excel Export:** Combines Step 2 and Step 3 signals into a final recommendation (`COMMISSION` / `REFINE` / `HOLD` / `AVOID`) and packages everything into a multi-sheet `.xlsx` workbook matching the canonical COMET output structure.
* **Demo vs. Full Production Workflow:** This demo runs on a small single-cluster sample (*N* rows) for speed and uses free public APIs (which omit author emails for privacy, marked `?`). The full workflow scales across 400–1,000+ rows grouped per `PrimaryTopic` and includes verified publisher/PDF email extraction.
        """)


###
    bundled_demo_path = APP_DIR / "openalex_dataset_28.csv"
    demo_files = st.session_state.get("workflow_datasets", [])

    data_source_choice = st.radio(
        "Demo dataset source",
        options=["Use preloaded sample dataset (openalex_dataset_28.csv)", "Upload custom CSV"],
        horizontal=True,
        key="demo_source_radio",
    )

    demo_df_full = None
    if data_source_choice.startswith("Use preloaded"):
        if bundled_demo_path.exists():
            demo_df_full = pd.read_csv(bundled_demo_path)
            st.success(f"Loaded preloaded demo dataset: **`openalex_dataset_28.csv`** ({len(demo_df_full):,} T-cell & B-cell immunology papers from 2026).")
        else:
            st.warning("Preloaded file `openalex_dataset_28.csv` not found in app directory. Switch to 'Upload custom CSV' above.")
    else:
        demo_upload = st.file_uploader(
            "Upload a literature CSV (or reuse the CSV uploaded in the Copilot Workflow tab)",
            type=["csv"],
            key="demo_csv_upload",
        )
        if demo_upload:
            demo_df_full = pd.read_csv(demo_upload)
        elif demo_files:
            demo_df_full = pd.read_csv(io.BytesIO(demo_files[0][1]))
            st.caption(f"Using `{demo_files[0][0]}` from the main workflow tab ({len(demo_df_full):,} rows).")

    if demo_df_full is not None:
        with st.expander("👀 Preview Loaded Dataset", expanded=False):
            st.caption("Showing only key columns for readability — full dataset columns including **Abstract** and **keywords** are passed to the pipeline.")
            preview_cols = [c for c in ["DOI", "Title", "PublicationYear", "JournalOrVenue", "PrimaryTopic", "Country"] if c in demo_df_full.columns]
            st.dataframe(demo_df_full[preview_cols or demo_df_full.columns], use_container_width=True, hide_index=True, height=220)

#####
    if demo_df_full is not None:
        dc1, dc2, dc3 = st.columns([1.2, 1.2, 1.6])
        with dc1:
            sample_n = st.slider("Sample papers to analyze", min_value=5, max_value=30, value=15, key="demo_sample_n")
        with dc2:
            max_topics_demo = st.slider("Max topics to propose", min_value=1, max_value=4, value=2, key="demo_max_topics")
        with dc3:
            pt_demo_col = "PrimaryTopic" if "PrimaryTopic" in demo_df_full.columns else ("primary_topic" if "primary_topic" in demo_df_full.columns else None)
            if pt_demo_col:
                topic_opts = ["All (first N rows)"] + demo_df_full[pt_demo_col].value_counts().head(15).index.tolist()
                chosen_cluster = st.selectbox("Focus cluster (optional)", topic_opts, key="demo_cluster")
            else:
                chosen_cluster = "All (first N rows)"
                pt_demo_col = None


        dc4, dc5 = st.columns(2)
        with dc4:
            demo_journal_ctx = st.text_input("Target journal / scope (optional)", placeholder="e.g., Journal of Cell Biology", key="demo_j_ctx")
        with dc5:
            demo_geo_ctx = st.text_input("Author / geographic preference (optional)", placeholder="e.g., Include European group leaders", key="demo_geo_ctx")
        
        st.warning("NOTE THAT AS THE APP USES FREE TIER SERVICES PROVIDED ON THE BASIS OF AVAILABILITY, THE RUN MAY FAIL IF THERE IS TOO MUCH TRAFFIC.")
        
        if st.button("🚀 Run Full 4-Step Pipeline Automatically", type="primary", key="run_auto_demo"):
            if chosen_cluster != "All (first N rows)" and pt_demo_col in demo_df_full.columns:
                sub_demo = demo_df_full[demo_df_full["primary_topic"] == chosen_cluster].head(sample_n).copy()
            else:
                sub_demo = demo_df_full.head(sample_n).copy()

            try:
                with st.status("Running automated 4-step commissioning pipeline...", expanded=True) as status_box:
                    st.write(f"**Step 1/4:** Analyzing {len(sub_demo)} papers via Kilo Gateway to identify Review topics...")
                    topics = run_demo_step1(sub_demo, demo_journal_ctx, "", max_topics=max_topics_demo)
                    if not topics:
                        st.error("Step 1 did not return valid topic JSON. Try again or adjust sample size.")
                        st.stop()
                    st.write(f"✓ Proposed **{len(topics)}** candidate topics.")

                    st.write("**Step 2/4:** Validating novelty & authors via Semantic Scholar + DuckDuckGo + Kilo Gateway...")
                    step2_sheets = run_demo_step2(topics, demo_journal_ctx, demo_geo_ctx)
                    st.write("✓ Completed web + neural literature validation.")

                    st.write("**Step 3/4:** Running OpenAlex boolean novelty queries...")
                    oa_res, oa_stat = run_queries(step2_sheets["OpenAlex Queries"], api_key=None, from_date="2024-01-01")
                    st.write(f"✓ Executed {len(oa_stat)} OpenAlex novelty queries.")

                    st.write("**Step 4/4:** Synthesizing evidence & formatting color-coded Master Excel workbook...")
                    master_df, xlsx_bytes = run_demo_step4_and_build_xlsx(sub_demo, step2_sheets, oa_res, oa_stat)

                    st.session_state["demo_master_df"] = master_df
                    st.session_state["demo_authors_df"] = step2_sheets["Suggested authors"]
                    st.session_state["demo_xlsx_bytes"] = xlsx_bytes
                    status_box.update(label="✅ Full 4-Step Pipeline Complete!", state="complete", expanded=False)

            except Exception as e:
                st.error(f"Pipeline error: {e}")

    if "demo_master_df" in st.session_state:
        st.divider()
        st.markdown("### 📊 Master Commissioning Overview (Step 4 Output)")
        st.dataframe(st.session_state["demo_master_df"], use_container_width=True, hide_index=True)

        with st.expander("👩‍🔬 Suggested Authors & Supporting Evidence (Step 2 Output)", expanded=True):
            st.dataframe(st.session_state["demo_authors_df"], use_container_width=True, hide_index=True)

        st.download_button(
            label="⬇ Download Color-Coded Master Commissioning Workbook (.xlsx)",
            data=st.session_state["demo_xlsx_bytes"],
            file_name=f"COMET_AutoDemo_Master_{date.today().isoformat()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )




with tab_workflow:
    st.subheader("AI-supported commissioning, executed by the editor in Copilot")
    st.info("COMET does not run the prompts. It prepares the datasets, prompt files and instructions for you to run in Microsoft Copilot.")
    st.markdown("**Step 0 · Prepare (optional)** → **Step 1 · Generate topics** → **Step 2 · Validate + find authors** → **Step 3 · OpenAlex check (optional)** → **Step 4 · Final synthesis**")
    with st.expander("Before you start", expanded=True):
        st.markdown("""Upload a literature dataset from the Sandbox app, OpenAlex's web interface, or another bibliographic source. It should contain titles and preferably abstracts, DOI/identifiers and useful metadata. It must contain a meaningful scientific clustering column. **OpenAlex `primary_topic` is recommended.** Use the Dataset Prep & Routing tab first if broad umbrella topics should be promoted, journals routed, small clusters bucketed, or the file split into cluster-safe chunks.""")

    project = st.text_input("Project / commissioning exercise name", placeholder="e.g. JCB membrane biology commissioning 2026")
    uploaded_datasets = st.file_uploader("Dataset or prepared chunks", type=["csv"], accept_multiple_files=True, help="Upload your source dataset, or prepared chunks if Step 0 was already completed elsewhere.")
    if uploaded_datasets:
        st.session_state["workflow_datasets"] = [(f.name, f.getvalue()) for f in uploaded_datasets]
    c1,c2=st.columns(2)
    with c1:
        step0_status = st.selectbox(
            "Dataset preparation status",
            ["Dataset is ready — no Step 0 needed", "I already prepared/routed/chunked it", "I need to prepare it in the Dataset Prep & Routing tab"],
        )
        if step0_status.startswith("I need"):
            st.caption("Use the Dataset Prep & Routing tab. It will automatically use the dataset uploaded above; the resulting chunks will automatically replace the source dataset in the final Copilot package.")
    with c2: intends_step3=st.checkbox("I plan to use the optional OpenAlex novelty check", value=True)

    st.divider(); st.markdown("## Build the Step 1 package")
    st.caption("The app places your instructions above the canonical Step 1 prompt and above the Step 2 template. The canonical prompt text remains unchanged.")
    s1_journal=st.text_area("Step 1 · Target journal / commissioning area", height=90)
    s1_data=st.text_area("Step 1 · Dataset description / article types / contamination", height=100, placeholder="Example: Contains primary research and Reviews; Reviews must not be used as supporting articles.")
    s1_issues=st.text_area("Step 1 · Dataset caveats or known problems", height=100)
    s1_extra=st.text_area("Step 1 · Additional instructions", height=110)
    st.markdown("### Step 2 context to embed in the attached Step 2 template")
    s2_target=st.text_area("Target journal(s), journal tier or impact range", height=90)
    s2_authors=st.text_area("Author profile / career-stage preferences", height=90)
    s2_geo=st.text_area("Geographic preferences", height=90, placeholder="Example: Prefer Germany where candidates are otherwise equally suitable.")
    s2_extra=st.text_area("Other Step 2 instructions", height=100)

    step1 = make_preamble("STEP 1", [("TARGET JOURNAL / COMMISSIONING AREA",s1_journal),("DATASET DESCRIPTION / ARTICLE TYPES",s1_data),("DATASET CAVEATS / KNOWN PROBLEMS",s1_issues),("ADDITIONAL REQUIREMENTS",s1_extra)]) + read_prompt("step1.txt")
    step2_base = read_prompt("step2.txt")
    step2_preamble = make_preamble("STEP 2", [("TARGET JOURNAL(S) / JOURNAL TIER / IMPACT RANGE",s2_target),("AUTHOR PROFILE / CAREER-STAGE PREFERENCES",s2_authors),("GEOGRAPHIC PREFERENCES",s2_geo),("ADDITIONAL REQUIREMENTS",s2_extra)])
    step2_preamble = step2_preamble.replace("---\n\nMAIN PROMPT\n\n", "")
    step2_start_marker = "### TEMPLATE START — YOU MUST REPRODUCE EVERYTHING BELOW EXACTLY"
    if step2_start_marker not in step2_base:
        st.error("Step 2 template is missing the TEMPLATE START marker.")
        step2 = step2_base
    else:
        step2 = step2_base.replace(step2_start_marker, step2_start_marker + "\n\n" + step2_preamble, 1)

    st.markdown("### What to do in Copilot")
    st.markdown("""1. Start a new Copilot chat for each dataset/chunk.
2. Paste or attach `Step1_prompt.txt`.
3. Attach `Step2_template_customized.txt`.
4. Attach one dataset/chunk.
5. Run Step 1.
6. Copy the complete **STEP 2 READY PROMPT** produced by Step 1 into a new Copilot chat, run it with web access, and download the Excel workbook.""")

    st.divider(); st.markdown("## Build the Step 4 prompt")
    s4_extra=st.text_area("Final synthesis / editorial instructions", height=130)
    step4=make_preamble("STEP 4", [("FINAL SYNTHESIS / EDITORIAL INSTRUCTIONS",s4_extra)], optional_openalex=True)+read_prompt("step4.txt")
    st.markdown("### What to do in Copilot")
    st.markdown("Start a new Copilot chat. Paste or attach `Step4_final_synthesis_prompt.txt`. Attach **all original datasets/chunks**, all Step 2 Excel workbooks, and any optional OpenAlex-enriched workbooks. Run the synthesis and download the final master workbook.")
    st.markdown("## Not integrated here, but planned and recommended: Step 5 · Upload the final master workbook to Copilot or another AI tool and ask it to validate the proposed review topics and authors.")
    protocol_inputs=[("Step 1 editor context",[("Target journal / area",s1_journal),("Dataset description",s1_data),("Known problems",s1_issues),("Additional instructions",s1_extra)]),("Step 2 editor context",[("Target / tier",s2_target),("Author preferences",s2_authors),("Geographic preferences",s2_geo),("Additional instructions",s2_extra)]),("Step 4 editor context",[("Synthesis instructions",s4_extra)])]
    protocol=protocol_html(project or "Commissioning project",protocol_inputs,step0_status,intends_step3)
    readme=f"""COMET COPILOT PACKAGE
Project: {project or 'Commissioning project'}

STEP 1 / STEP 2
For each dataset or chunk:
1. Start a new Copilot chat.
2. Paste or attach Step1_prompt.txt.
3. Attach Step2_template_customized.txt.
4. Attach one CSV dataset/chunk.
5. Run Step 1.
6. Copy the STEP 2 READY PROMPT into a new Copilot chat and run it with web access.
7. Download the Step 2 Excel workbook.

OPTIONAL STEP 3
Upload the Step 2 workbook to the OpenAlex Novelty Check tab. Download the enriched workbook.

STEP 4
Start a new Copilot chat. Paste or attach Step4_final_synthesis_prompt.txt and attach all CSV chunks, all Step 2 workbooks and any optional OpenAlex-enriched workbooks.
"""
    package=io.BytesIO()
    with zipfile.ZipFile(package,"w",zipfile.ZIP_DEFLATED) as z:
        z.writestr("README.txt",readme); z.writestr("Step1_prompt.txt",step1); z.writestr("Step2_template_customized.txt",step2); z.writestr("Step4_final_synthesis_prompt.txt",step4); z.writestr("workflow_protocol.html",protocol)
        if "prep_result" in st.session_state:
            _processed, _audit, _chunks, _meta = st.session_state["prep_result"]
            for chunk_name, chunk_df in _chunks:
                z.writestr(f"datasets/{chunk_name}", chunk_df.to_csv(index=False))
            z.writestr("dataset_prep/routing_audit.csv", _audit.to_csv(index=False))
            z.writestr("dataset_prep/chunk_manifest.csv", _meta.to_csv(index=False))
        else:
            for name, data in st.session_state.get("workflow_datasets", []):
                z.writestr(f"datasets/{name}", data)
    package_has_data = bool(st.session_state.get("workflow_datasets")) or ("prep_result" in st.session_state)
    st.download_button("⬇ Download complete Copilot package", package.getvalue(), file_name=f"{clean_name(project)}_COMET_package.zip", mime="application/zip", disabled=not package_has_data)
    st.download_button("⬇ Download workflow protocol HTML",protocol.encode("utf-8"),file_name=f"{clean_name(project)}_workflow_protocol.html",mime="text/html")

with tab_prep:
    st.subheader("Dataset Prep & Routing")
    st.caption("Optional Step 0. This is the original routing/chunking workflow, ported intact. Only the file input, control placement, and final hand-off were changed for COMET.")
    workflow_files = st.session_state.get("workflow_datasets", [])
    if not workflow_files:
        st.info("Upload a CSV first in the 4-Step Workflow tab. This tab uses that same dataset automatically.")
    else:
        source_names = [name for name, _ in workflow_files]
        selected_source = st.selectbox("Source dataset from main workflow", source_names, key="prep_source_select")
        source_bytes = dict(workflow_files)[selected_source]
        df = pd.read_csv(io.BytesIO(source_bytes))
        required_cols = {"Source Title", "primary_topic", "TopicsTopN"}
        missing = required_cols - set(df.columns)
        if missing:
            st.error(f"Missing required columns: {', '.join(missing)}")
        else:
            st.success(f"Loaded **{len(df):,} articles** across **{df['Source Title'].nunique()} journals**.")

            st.sidebar.header("⚙️ Routing & Threshold Parameters")

            all_topics = df["primary_topic"].value_counts().index.tolist()
            default_umbrella = [all_topics[0]] if all_topics else []

            umbrella_topics = st.sidebar.multiselect(
                "Umbrella `primary_topic`(s) to unpack (optional)",
                options=all_topics,
                default=[],
                help="Leave empty for broad-scope journals (e.g. Advanced Science). Select mega-topics for niche journals.",
            )

            all_journals = df["Source Title"].value_counts().index.tolist()

            core_journals = st.sidebar.multiselect(
                "Core Niche Journals (Keep 100% of articles)",
                options=all_journals,
                default=[],
            )

            remaining_journals = [j for j in all_journals if j not in core_journals]
            broad_journals = st.sidebar.multiselect(
                "Broad-Scope Journals",
                options=remaining_journals,
                default=[],
            )
            broad_eligibility = st.sidebar.radio(
                "Broad-journal paper eligibility",
                options=["Umbrella must be primary", "Umbrella may occur anywhere in TopicsTopN"],
                index=0,
                help="Applies only to broad-scope journals. Core niche journals remain unchanged. If a retained paper has the umbrella as primary, secondary-topic promotion works exactly as before.",
            )
            if broad_journals and umbrella_topics:
                broad_diag = compute_umbrella_presence(df[df["Source Title"].isin(broad_journals)], umbrella_topics)
                if not broad_diag.empty:
                    broad_diag = broad_diag[["Journal", "Total Articles", "Umbrella is #1 (Primary)", "Umbrella is #2 or #3"]].copy()
                    broad_diag["Umbrella linked anywhere"] = broad_diag["Umbrella is #1 (Primary)"] + broad_diag["Umbrella is #2 or #3"]
                    broad_diag["Would retain under selected rule"] = broad_diag["Umbrella is #1 (Primary)"] if broad_eligibility == "Umbrella must be primary" else broad_diag["Umbrella linked anywhere"]
                    st.caption("Broad-journal eligibility diagnostic")
                    st.dataframe(broad_diag, use_container_width=True, hide_index=True)


            min_cluster_size = st.sidebar.slider(
                "Minimum articles per topic cluster",
                min_value=1,
                max_value=30,
                value=5,
                help="Clusters smaller than this threshold are merged into a cross-cutting bucket.",
            )

            misc_bucket_name = st.sidebar.text_input(
                "Small-cluster bucket name",
                value="Emerging & Cross-Cutting Mechanisms",
            )

            target_chunk_size = st.sidebar.number_input(
                "Target articles per CSV chunk (0 = single file)",
                min_value=0,
                max_value=5000,
                value=250,
                step=50,
                help="Splits output into chunks without breaking any primary_topic cluster across files.",
            )

            # ============================================================
            # 1. RAW DISTRIBUTION & UMBRELLA PRESENCE EXPLORER
            # ============================================================
            # ============================================================
            # 1. RAW DISTRIBUTION & UMBRELLA PRESENCE EXPLORER
            # ============================================================
            with st.expander("📊 Raw Corpus Distribution & Umbrella Signal (Before Filtering)", expanded=True):
                col_a, col_b = st.columns(2)

                with col_a:
                    st.markdown("**Journal Summary & Dominant `primary_topic`**")
                    j_rows = []
                    for journal, grp in df.groupby("Source Title"):
                        tot = len(grp)
                        vc = grp["primary_topic"].value_counts()
                        top1_topic = vc.index[0] if len(vc) > 0 else "—"
                        top1_pct = round(vc.iloc[0] / tot * 100, 1) if len(vc) > 0 else 0.0
                        j_rows.append(
                            {
                                "Journal": journal,
                                "Articles": tot,
                                "Corpus Share (%)": round(tot / len(df) * 100, 1),
                                "#1 primary_topic": top1_topic,
                                "#1 Topic Share (%)": top1_pct,
                            }
                        )
                    journal_summary_df = pd.DataFrame(j_rows).sort_values("Articles", ascending=False)
                    st.dataframe(journal_summary_df, use_container_width=True, hide_index=True, height=250)

                with col_b:
                    st.markdown("**Overall Top `primary_topic` Values (All Journals)**")
                    topic_dist = (
                        df["primary_topic"]
                        .value_counts()
                        .rename_axis("primary_topic")
                        .reset_index(name="Articles")
                    )
                    topic_dist["Share (%)"] = (topic_dist["Articles"] / len(df) * 100).round(1)
                    st.dataframe(topic_dist, use_container_width=True, hide_index=True, height=250)

                # Interactive primary_topic Bar Chart filtered by Journal
                st.markdown("**Top `primary_topic` Distribution by Journal**")
                journal_filter_options = ["All Journals (Cumulative)"] + journal_summary_df["Journal"].tolist()
                c_sel, c_top = st.columns([1, 2])
                selected_journal_chart = c_sel.selectbox(
                    "Filter chart by journal",
                    options=journal_filter_options,
                    index=0,
                )
                top_n = c_top.slider("Top N topics to plot", min_value=5, max_value=30, value=15)

                if selected_journal_chart == "All Journals (Cumulative)":
                    chart_source = df
                else:
                    chart_source = df[df["Source Title"] == selected_journal_chart]

                tax_chart_df = (
                    chart_source["primary_topic"]
                    .value_counts()
                    .head(top_n)
                    .rename_axis("primary_topic")
                    .reset_index(name="Articles")
                )
                st.bar_chart(tax_chart_df, x="primary_topic", y="Articles", horizontal=True)

                # Umbrella presence across journals (shown once an umbrella is chosen in sidebar)
                if umbrella_topics:
                    st.markdown("**Selected Umbrella Presence Across Journals (`TopicsTopN`)**")
                    umb_presence_df = compute_umbrella_presence(df, umbrella_topics)
                    st.dataframe(umb_presence_df, use_container_width=True, hide_index=True)

                # Pre-Routing Treemap
                st.divider()
                st.markdown("**Pre-Routing Journal × `primary_topic` Treemap** *(click any box to zoom)*")
                tm_top_k = st.slider(
                    "Top N topics shown per journal (smaller ones grouped as 'Other topics')",
                    min_value=3,
                    max_value=25,
                    value=10,
                )

                tm_df = df[["Source Title", "primary_topic"]].dropna().copy()
                tm_counts = (
                    tm_df.groupby(["Source Title", "primary_topic"])
                    .size()
                    .reset_index(name="Articles")
                    .sort_values(["Source Title", "Articles"], ascending=[True, False])
                )
                tm_counts["rank"] = tm_counts.groupby("Source Title").cumcount()
                tm_counts["primary_topic"] = tm_counts.apply(
                    lambda r: r["primary_topic"] if r["rank"] < tm_top_k else "Other topics", axis=1
                )
                tm_grouped = tm_counts.groupby(["Source Title", "primary_topic"], as_index=False)["Articles"].sum()

                fig_pre = px.treemap(
                    tm_grouped,
                    path=[px.Constant("All Journals"), "Source Title", "primary_topic"],
                    values="Articles",
                    color="Source Title",
                )
                fig_pre.update_traces(textinfo="label+value+percent parent")
                fig_pre.update_layout(margin=dict(t=25, l=5, r=5, b=5), height=480)
                st.plotly_chart(fig_pre, use_container_width=True)



            #####
            with st.expander("📝 Routing Logic & Notes"):


                st.markdown(
                    """
                    This tool prepares literature exports which have the OpenAlex taxonomy columns for **Step 1** of the Review Commissioning workflow. 
                    When commissioning for a niche journal (e.g., *Developmental Dynamics*), OpenAlex tends to assign a single mega-topic 
                    (e.g., *Developmental Biology and Gene Regulation*) to most articles. Without unpacking that umbrella, Step 1 ends up 
                    with one giant, unfocused cluster instead of actionable sub-topics.
                    """
                )

                st.subheader("1. Two-Tier Journal Filtering")
                st.markdown(
                    """
                    * **Core Niche Journals:** 100% of articles are retained because the journal's scope guarantees relevance.
                    * **Broad-Scope Journals** *(e.g., Biology Open)*: Articles are kept **only if** the selected umbrella topic appears anywhere 
                      in `primary_topic` or `TopicsTopN` (positions #1, #2, or #3). Off-scope articles are discarded.
                    * **Unselected Journals:** Any journal not assigned to either tier is excluded.
                    """
                )

                st.subheader("2. Umbrella Unpacking (Topic Promotion)")
                st.markdown(
                    """
                    * **When `primary_topic` IS the selected umbrella:** The app promotes the **first non-umbrella topic** from `TopicsTopN` 
                      (usually the #2 topic) into `primary_topic` so Step 1 can form granular sub-clusters.
                    * **When `primary_topic` is NOT the umbrella:** The article's original `primary_topic` is kept as-is, since it is already specific.
                    * **Data Safety:** The original OpenAlex `primary_topic` is always backed up in a new column called `Raw_PrimaryTopic`, 
                      and all original DOIs and metadata columns remain untouched for **Step 4** recovery.
                    """
                )

                st.subheader("3. Long-Tail Bucketing")
                st.markdown(
                    """
                    * Step 1 requires **at least 3 supporting articles** to propose a viable Review topic.
                    * Any resolved topic cluster with fewer articles than the **Minimum articles per topic cluster** threshold is grouped into a 
                      single catch-all cluster (default: `Emerging & Cross-Cutting Mechanisms`).
                    * The pre-bucket label is preserved in `PreBucket_Topic`, and the full `TopicsTopN` string remains visible to Step 1 so it can 
                      still detect cross-cutting methodological or mechanistic themes.
                    """
                )

                st.subheader("4. Cluster-Safe CSV Chunking")
                st.markdown(
                    """
                    * Large corpora (1,000+ papers) work best in Step 1 when split into batches of roughly **250–400 papers**.
                    * Before splitting, the dataset is sorted by the resolved `primary_topic`.
                    * Chunks are cut **only at topic boundaries**—a single `primary_topic` cluster is never split across two CSV files.
                    """
                )

                st.subheader("Summary Decision Matrix")
                logic_table = pd.DataFrame(
                    [
                        {
                            "Journal Tier": "Core Niche",
                            "Umbrella Position": "#1 (Primary Topic)",
                            "Action": "Keep",
                            "Grouping Topic Used": "#2 topic promoted from TopicsTopN",
                        },
                        {
                            "Journal Tier": "Core Niche",
                            "Umbrella Position": "#2, #3, or Absent",
                            "Action": "Keep",
                            "Grouping Topic Used": "Original primary_topic",
                        },
                        {
                            "Journal Tier": "Broad-Scope",
                            "Umbrella Position": "#1 (Primary Topic)",
                            "Action": "Keep",
                            "Grouping Topic Used": "#2 topic promoted from TopicsTopN",
                        },
                        {
                            "Journal Tier": "Broad-Scope",
                            "Umbrella Position": "#2 or #3 in TopicsTopN",
                            "Action": "Keep only in broader eligibility mode",
                            "Grouping Topic Used": "Original primary_topic if retained",
                        },
                        {
                            "Journal Tier": "Broad-Scope",
                            "Umbrella Position": "Absent",
                            "Action": "Discard",
                            "Grouping Topic Used": "— (Excluded as off-scope)",
                        },
                        {
                            "Journal Tier": "Any Kept Paper",
                            "Umbrella Position": "Final cluster < Min Size",
                            "Action": "Keep & Merge",
                            "Grouping Topic Used": "Small-cluster bucket name",
                        },
                    ]
                )
                st.table(logic_table)



            # ============================================================
            # 2. RUN ROUTING & DISPLAY RESULTS
            # ============================================================

            if not core_journals and not broad_journals:
                st.info(
                    "👈 **Configure your journal tiers in the left sidebar** to run routing and chunking "
                    "(inspect the Raw Corpus Distribution above first to spot any umbrella mega-topics)."
                )
            else:
                filtered_df, _ = apply_routing(
                    df=df,
                    umbrella_topics=umbrella_topics,
                    core_journals=core_journals,
                    broad_journals=broad_journals,
                    min_cluster_size=min_cluster_size,
                    misc_label=misc_bucket_name,
                    broad_eligibility=broad_eligibility,
                )

                st.divider()
                st.subheader("✅ Processed Dataset Summary")

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Retained Articles", f"{len(filtered_df):,}", f"-{len(df) - len(filtered_df):,} filtered")
                m2.metric("Final Topic Clusters", filtered_df["primary_topic"].nunique())
                m3.metric(
                    "Promoted Secondary Topics",
                    int((filtered_df["Routing_Note"] == "Promoted #2 topic from TopicsTopN").sum()),
                )
                m4.metric(
                    "Bucketed Long-Tail Papers",
                    int((filtered_df["primary_topic"] == misc_bucket_name).sum()),
                )

                res_col1, res_col2 = st.columns(2)

                with res_col1:
                    st.markdown("**Final Grouping Clusters (`primary_topic`)**")
                    final_clusters = (
                        filtered_df["primary_topic"]
                        .value_counts()
                        .rename_axis("Resolved primary_topic")
                        .reset_index(name="Articles")
                    )
                    st.dataframe(final_clusters, use_container_width=True, hide_index=True, height=300)

                with res_col2:
                    st.markdown("**Retained Articles by Journal & Routing Action**")
                    breakdown = (
                        filtered_df.groupby(["Source Title", "Routing_Note"])
                        .size()
                        .reset_index(name="Articles")
                        .sort_values("Articles", ascending=False)
                    )
                    st.dataframe(breakdown, use_container_width=True, hide_index=True, height=300)

                # Post-Routing Treemap
                # Post-Routing Treemap
                st.markdown("**Post-Routing Cluster Treemap** *(verify final cluster balance & journal mix)*")

                if umbrella_topics:
                    unpacked_str = ", ".join(f"'{u}'" for u in umbrella_topics)
                    st.info(
                        f"**Why is {unpacked_str} not shown here?** "
                        f"Articles with this umbrella topic had their **#2 topic from `TopicsTopN` promoted** "
                        f"into `primary_topic` so Step 1 can form granular, actionable review clusters "
                        f"(original assignment is preserved in `Raw_PrimaryTopic`)."
                    )
                    root_label = f"Routed Corpus (Unpacked: {', '.join(umbrella_topics)})"
                else:
                    root_label = "Routed Corpus"

                post_c1, post_c2 = st.columns(2)
                post_hierarchy = post_c1.radio(
                    "Hierarchy order",
                    options=["Topic → Journal", "Journal → Topic"],
                    horizontal=True,
                )
                post_top_n = post_c2.slider(
                    "Max topic clusters displayed individually (smaller ones grouped as 'Other')",
                    min_value=5,
                    max_value=50,
                    value=25,
                )

                post_tm = filtered_df[["primary_topic", "Source Title"]].copy()
                top_post_topics = set(post_tm["primary_topic"].value_counts().head(post_top_n).index)
                post_tm["Cluster"] = post_tm["primary_topic"].apply(
                    lambda x: x if x in top_post_topics else "Other smaller clusters"
                )
                post_grouped = post_tm.groupby(["Cluster", "Source Title"], as_index=False).size().rename(
                    columns={"size": "Articles"}
                )

                tm_path = (
                    [px.Constant(root_label), "Cluster", "Source Title"]
                    if post_hierarchy == "Topic → Journal"
                    else [px.Constant(root_label), "Source Title", "Cluster"]
                )
                color_col = "Cluster" if post_hierarchy == "Topic → Journal" else "Source Title"

                fig_post = px.treemap(
                    post_grouped,
                    path=tm_path,
                    values="Articles",
                    color=color_col,
                )
                fig_post.update_traces(textinfo="label+value+percent parent")
                fig_post.update_layout(margin=dict(t=25, l=5, r=5, b=5), height=520)
                st.plotly_chart(fig_post, use_container_width=True)


                with st.expander("🔍 Preview Routed Articles"):
                    preview_cols = [
                        c
                        for c in ["Article Title", "Source Title", "Raw_PrimaryTopic", "primary_topic", "Routing_Note", "TopicsTopN"]
                        if c in filtered_df.columns
                    ]
                    st.dataframe(filtered_df[preview_cols], use_container_width=True, hide_index=True)


                # ============================================================
                # 3. EXPORT
                # ============================================================
                # ============================================================
                # 3. EXPORT
                # ============================================================
                st.divider()
                st.subheader("⬇ Export for Step 1")

                chunks, chunk_meta_df = create_cluster_safe_chunks(filtered_df, target_chunk_size)

                if len(chunks) > 1:
                    st.markdown("**Cluster-Safe Chunk Plan** *(0 `primary_topic` groups split across files)*")
                    st.dataframe(chunk_meta_df, use_container_width=True, hide_index=True)

                # COMET-only hand-off: final original outputs become the datasets for the package.
                st.session_state["prep_result"] = (filtered_df, pd.DataFrame(), chunks, chunk_meta_df)
                st.session_state["prep_source_name"] = selected_source
                st.success(f"Prepared {len(chunks)} cluster-safe chunk(s). They are now used automatically by the complete Copilot package; no re-upload is required.")
with tab_novelty:
    st.subheader("OpenAlex Novelty Check · optional Step 3")
    st.markdown("Upload the Step 2 Excel workbook containing an **OpenAlex Queries** sheet. COMET runs its prepared title/abstract searches and appends **OpenAlex Query Status** and **OpenAlex Results** sheets.")
    oa_file=st.file_uploader("Upload Step 2 workbook",type=["xlsx"],key="oa_upload")
    c1,c2=st.columns(2)
    with c1: oa_key=st.text_input("OpenAlex API key (optional)",type="password")
    with c2: oa_from=st.date_input("Search from publication date",value=date(2024,1,1))
    if oa_file:
        try:
            sheets=load_workbook(oa_file); query_df=sheets.get(QUERY_SHEET)
            if query_df is None: st.error("Workbook does not contain an OpenAlex Queries sheet.")
            else:
                validate_query_sheet(query_df); st.success(f"Loaded {len(query_df):,} prepared OpenAlex queries."); st.dataframe(query_df,use_container_width=True)
                if st.button("Run OpenAlex novelty queries"):
                    results,status=run_queries(query_df,api_key=oa_key or None,from_date=oa_from.isoformat())
                    output=build_output_workbook(sheets,results,status)
                    st.session_state["oa_output"]=output.getvalue(); st.session_state["oa_status"]=status
                if "oa_output" in st.session_state:
                    st.dataframe(st.session_state["oa_status"],use_container_width=True)
                    stem=clean_name(Path(oa_file.name).stem)
                    st.download_button("⬇ Download OpenAlex-enriched workbook",st.session_state["oa_output"],file_name=f"{stem}_OpenAlex_enriched.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception as exc:
            st.exception(exc)
