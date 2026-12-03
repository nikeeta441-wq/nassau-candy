# Nassau Candy · Reallocation Lab

Factory reallocation & shipping optimisation: predict lead time, simulate every product-factory pairing, recommend moves.

```
pip install -r requirements.txt
python pipeline.py          # cleans data, trains 3 models, clusters routes, builds scenario grid -> artifacts/
streamlit run app.py        # dashboard
python reports/make_figures.py && node reports/build_docs.js   # (optional) rebuild paper figures / Word docs
```

Files: `pipeline.py` (data + ML) · `engine.py` (scoring, guard-rails, capacity cap) · `geo.py` (factories, distances) · `app.py` (Streamlit).

Key caveat: raw ship dates are shifted by years; the pipeline recovers real lead time (0-8 days). Distance shows no effect on lead time in this data, so the transit penalty and freight rates in the sidebar are explicit, editable assumptions.
