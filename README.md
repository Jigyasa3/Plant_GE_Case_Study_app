# Gene-Edited Crop Evaluator

A Streamlit workshop app that guides users through a 5-step evaluation of
**Case Study A: Sanatech Seed *Sicilian Rouge High GABA* Tomato (#87-17, Japan)**
and produces a downloadable Word report. It runs entirely locally: no API key or
external AI service is needed.

## Repository layout

```
gmo_evaluator/
├── app.py             # the Streamlit app
└── requirements.txt   # streamlit, python-docx
docs/                  # case study (SDN1_case_studyA.docx) and reference papers
```

The earlier Gemini-powered version of the app is on the `gemini_AI` branch.

## Run locally

```bash
git clone https://github.com/Jigyasa3/Plant_GE_Case_Study_app.git
cd Plant_GE_Case_Study_app/gmo_evaluator
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud

1. Go to Streamlit Community Cloud (share.streamlit.io) and sign in with GitHub.
2. Click **Create app** → select your repository, branch (`main`), and `gmo_evaluator/app.py`.
3. Click **Deploy**.
4. App link **https://plant-ge-case-study-app.streamlit.app/**
