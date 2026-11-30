# RISA Labs — Sponsorship Growth Center

## Overview
A Streamlit-based sponsorship growth decision-support application for analyzing sponsor acquisition performance, managing pipeline opportunities, planning growth experiments, tracking experiment outcomes, and supporting decisions through its AI Analyst interface.

## Core capabilities
- Sponsorship performance dashboard and target-gap analysis
- Sponsorship opportunity pipeline tracking
- Campaign performance analysis
- Strategy planning, experiment prioritization, budget allocation, and scenario modelling
- Experiment tracking with outcome thresholds
- AI Analyst for data-backed sponsorship-growth analysis
- Three-slide strategy presentation generation

## Project files
- `app.py` — Streamlit application
- `data/` — dataset files used by the application
- `experiments.json` — saved experiment tracking records
- `requirements.txt` — Python dependencies

## Run locally
Install Python, then install dependencies:

```bash
pip install -r requirements.txt
```

Launch the application:

```bash
streamlit run app.py
```

## Data notes
The app uses the supplied historical sponsorship dataset and modelled scenarios. Scenario projections and experiment thresholds are planning assumptions, not observed outcomes. Recorded confirmed sponsorship values should not be interpreted as cash received unless payment data is available.
