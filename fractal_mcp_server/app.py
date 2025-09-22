# app.py  (Python 3.11)
from datetime import datetime
from typing import Any, Dict, List, Optional

import numpy as np
import pandas as pd
from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field
from dateutil.parser import parse as dtparse
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity
import fitz  # PyMuPDF

app = FastAPI(title="Fractal Enterprise Insights (HTTP Tools)")

# --------------------- helpers ---------------------
def read_csv(path: str) -> pd.DataFrame:
    try:
        return pd.read_csv(path)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Failed to read CSV: {e}")

def read_excel(path: str, sheet_name: Optional[str] = None) -> pd.DataFrame:
    try:
        return pd.read_excel(path, sheet_name=sheet_name or 0)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Failed to read Excel: {e}")

def to_date(s: Any) -> Optional[datetime]:
    if pd.isna(s):
        return None
    return dtparse(str(s)).replace(tzinfo=None)

def safe_float(x: Any, default: float = 0.0) -> float:
    try:
        return float(x)
    except Exception:
        return default

def zscore(series: pd.Series) -> pd.Series:
    arr = series.astype(float).replace([np.inf, -np.inf], np.nan).fillna(0.0).values
    if arr.std(ddof=0) == 0:
        return pd.Series(np.zeros_like(arr), index=series.index)
    return pd.Series((arr - arr.mean()) / arr.std(ddof=0), index=series.index)

def read_pdf_pages(pdf_path: str) -> List[str]:
    texts = []
    try:
        with fitz.open(pdf_path) as doc:
            for page in doc:
                texts.append(page.get_text("text") or "")
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Failed to read PDF: {e}")
    return texts

def tfidf_best_chunks(question: str, pages: List[str], top_k: int = 3) -> List[Dict[str, Any]]:
    vect = TfidfVectorizer(stop_words="english")
    X = vect.fit_transform(pages + [question])
    sims = cosine_similarity(X[-1], X[:-1]).flatten()
    top_idx = sims.argsort()[::-1][:top_k]
    out = []
    for i in top_idx:
        out.append({"page": int(i + 1), "score": float(sims[i]), "text": pages[i][:500]})
    return out

analyzer = SentimentIntensityAnalyzer()

# --------------------- schemas ---------------------
class HRFilters(BaseModel):
    dept: Optional[str] = None
    location: Optional[str] = None
    grade: Optional[str] = None

class HRInsightsIn(BaseModel):
    employees_csv: str
    leaves_csv: Optional[str] = None
    period: str = Field(default="LAST_12M", pattern="^(QTD|YTD|LAST_12M)$")
    metrics: List[str] = Field(default_factory=lambda: ["attrition_rate", "avg_tenure"])
    filters: Optional[HRFilters] = None

class FMSSchemaIn(BaseModel):
    expenses_xlsx: str
    date_start: Optional[str] = None
    date_end: Optional[str] = None
    granularity: str = Field(default="month", pattern="^(month|quarter)$")
    group_by: List[str] = Field(default_factory=lambda: ["category"])
    anomaly_detection: Optional[Dict[str, Any]] = Field(
        default_factory=lambda: {"enabled": True, "method": "zscore", "sensitivity": 2.5}
    )

class SurveyIn(BaseModel):
    engagement_csv: str
    min_comment_len: int = 10

class PolicyQAIn(BaseModel):
    question: str
    pdf_paths: List[str]
    k: int = 3

# --------------------- endpoints ---------------------
@app.post("/tools/hr_insights")
def hr_insights(body: HRInsightsIn):
    df = read_csv(body.employees_csv)
    # expected cols: emp_id, dept, grade, location, doj, separation_date, manager_id
    for col in ["doj", "separation_date"]:
        if col in df.columns:
            df[col] = df[col].apply(to_date)

    # filters
    if body.filters:
        if body.filters.dept:
            df = df[df["dept"] == body.filters.dept]
        if body.filters.location:
            df = df[df["location"] == body.filters.location]
        if body.filters.grade:
            df = df[df["grade"] == body.filters.grade]

    now = datetime.utcnow()
    if body.period == "QTD":
        start = datetime(now.year, ((now.month - 1)//3)*3 + 1, 1)
    elif body.period == "YTD":
        start = datetime(now.year, 1, 1)
    else:
        # simple 12-month lookback start = first day of next month last year
        start = datetime(now.year - 1 if now.month != 12 else now.year,
                         (now.month % 12) + 1 if now.month != 12 else 1, 1)

    def calc_attrition(d: pd.DataFrame) -> float:
        if "separation_date" not in d.columns or "doj" not in d.columns:
            return 0.0
        sep = d[(~d["separation_date"].isna()) & (d["separation_date"] >= start) & (d["separation_date"] <= now)]
        headcount = len(d[(d["doj"] <= now) & ((d["separation_date"].isna()) | (d["separation_date"] > now))])
        return round((len(sep) / max(headcount, 1)) * 100.0, 2)

    out_kpis = []
    if "attrition_rate" in body.metrics:
        out_kpis.append({"name": "attrition_rate", "value": calc_attrition(df), "unit": "%", "period": body.period})

    if "avg_tenure" in body.metrics:
        active = df[(df.get("doj").notna()) & ((df.get("separation_date").isna()) | (df.get("separation_date") > now))]
        tenure_days = [(now - d).days for d in active["doj"] if d]
        avg_years = round((np.mean(tenure_days) / 365.25) if len(tenure_days) else 0.0, 2)
        out_kpis.append({"name": "avg_tenure", "value": avg_years, "unit": "years", "period": body.period})

    if "span_of_control" in body.metrics:
        span = 0.0
        if "manager_id" in df.columns:
            mgr_counts = df["manager_id"].value_counts()
            span = round(mgr_counts.mean() if len(mgr_counts) else 0.0, 2)
        out_kpis.append({"name": "span_of_control", "value": span, "unit": "directs/manager", "period": body.period})

    leave_breakdown = []
    if "leave_days_per_emp" in body.metrics and body.leaves_csv:
        lv = read_csv(body.leaves_csv)
        # expected: emp_id, leave_type, start_date, end_date, days
        lv["days"] = lv["days"].apply(lambda x: safe_float(x, 0.0))
        by_emp = lv.groupby("emp_id")["days"].sum().reset_index()
        avg_leave = round(by_emp["days"].mean() if len(by_emp) else 0.0, 2)
        out_kpis.append({"name": "leave_days_per_emp", "value": avg_leave, "unit": "days/emp", "period": body.period})
        leave_breakdown = (
            lv.groupby("leave_type")["days"].sum().reset_index().sort_values("days", ascending=False)
        ).to_dict(orient="records")

    return {"kpis": out_kpis, "leave_breakdown": leave_breakdown}

@app.post("/tools/spend_tracker")
def spend_tracker(body: FMSSchemaIn):
    df = read_excel(body.expenses_xlsx)
    # expected: date, cost_center, project, vendor, category, amount, currency
    df["date"] = df["date"].apply(to_date)
    df["amount"] = df["amount"].apply(safe_float)

    if body.date_start:
        df = df[df["date"] >= dtparse(body.date_start)]
    if body.date_end:
        df = df[df["date"] <= dtparse(body.date_end)]

    if body.granularity == "month":
        df["bucket"] = df["date"].apply(lambda d: d.strftime("%Y-%m") if d else None)
    else:
        df["bucket"] = df["date"].apply(lambda d: f"Q{((d.month-1)//3)+1}-{d.year}" if d else None)

    spend_series = df.groupby("bucket")["amount"].sum().reset_index().sort_values("bucket")

    summary = []
    for g in body.group_by:
        s = df.groupby(g)["amount"].sum().reset_index().sort_values("amount", ascending=False)
        total = s["amount"].sum() or 1.0
        s["share"] = (s["amount"] / total * 100.0).round(2)
        summary.append({"group": g, "table": s.to_dict(orient="records")})

    anomalies = []
    ad = body.anomaly_detection or {}
    if ad.get("enabled", True) and len(spend_series) >= 6:
        zs = zscore(spend_series["amount"])
        thresh = float(ad.get("sensitivity", 2.5))
        for i, row in spend_series.iterrows():
            if abs(zs.iloc[i]) >= thresh:
                anomalies.append({
                    "bucket": row["bucket"],
                    "amount": float(row["amount"]),
                    "zscore": float(zs.iloc[i]),
                    "reason": "High/Low vs historical mean",
                })

    return {
        "spend_over_time": spend_series.to_dict(orient="records"),
        "summary": summary,
        "anomalies": anomalies
    }

@app.post("/tools/survey_insights")
def survey_insights(body: SurveyIn):
    df = read_csv(body.engagement_csv)
    comments = df["comment_text"].fillna("").astype(str).tolist()
    comments = [c.strip() for c in comments if len(c.strip()) >= body.min_comment_len]

    sent = {"pos": 0, "neu": 0, "neg": 0}
    pos_examples, neg_examples = [], []
    for c in comments:
        s = analyzer.polarity_scores(c)["compound"]
        if s >= 0.2:
            sent["pos"] += 1
            if len(pos_examples) < 5:
                pos_examples.append(c[:200])
        elif s <= -0.2:
            sent["neg"] += 1
            if len(neg_examples) < 5:
                neg_examples.append(c[:200])
        else:
            sent["neu"] += 1

    total = max(sum(sent.values()), 1)
    dist = {k: round(v / total * 100.0, 1) for k, v in sent.items()}

    # simple TF-IDF keyword themes
    vect = TfidfVectorizer(stop_words="english", max_features=5000, ngram_range=(1,2))
    X = vect.fit_transform(comments) if comments else None
    themes = []
    if X is not None:
        scores = np.asarray(X.sum(axis=0)).flatten()
        idx = scores.argsort()[::-1][:8]
        feats = np.array(vect.get_feature_names_out())[idx]
        themes = [{"theme": t} for t in feats.tolist()]

    recommendations = []
    if dist["neg"] > 30:
        recommendations.append("Launch manager listening sessions in negatively trending teams.")
    if dist["pos"] > 50:
        recommendations.append("Identify positive deviants and scale their practices org-wide.")

    return {
        "sentiment_distribution": dist,
        "top_positives": pos_examples,
        "top_concerns": neg_examples,
        "themes": themes,
        "recommendations": recommendations[:5],
    }

@app.post("/tools/policy_qa")
def policy_qa(body: PolicyQAIn):
    citations = []
    for p in body.pdf_paths:
        pages = read_pdf_pages(p)
        hits = tfidf_best_chunks(body.question, pages, top_k=body.k)
        for h in hits:
            citations.append({"doc": p, "page": h["page"], "score": round(h["score"], 4), "snippet": h["text"]})

    answer = citations[0]["snippet"] if citations else "No relevant content found."
    confidence = float(citations[0]["score"]) if citations else 0.0
    return {"answer": answer, "citations": citations[:body.k], "confidence": confidence}
