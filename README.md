# API Pipeline Conference 2026

Python PPTX generation script and presentation for the 2026 API Pipeline Conference & Expo.

The presentation covers the use of TabPFN — an open-source transformer model published in Nature (2025) — for pipe grade verification under 49 CFR §192.607, as part of the broader §192.624 MAOP reconfirmation process. It demonstrates a GUI implementation developed by Kiefner & Associates with Monte Carlo simulation to help pipeline operators determine historical API 5L pipe grades when traceable, verifiable, complete (TVC) records are unavailable.

## Usage

```bash
pip install -r requirements.txt
python generate_presentation.py
```

This generates `pipe_grade_ai_presentation.pptx` in the project root.
