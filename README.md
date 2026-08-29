# FraudShield — Credit Card Fraud Analytics

A rule-based data analytics dashboard built from the supplied Excel dataset.

## Features
- Excel-powered transaction analytics
- Interactive filters
- KPI cards
- Fraud vs legitimate chart
- Date trend
- Merchant, location, transaction-type and international analysis
- Risk-score bands
- Amount vs risk scatter plot
- Searchable transaction explorer
- No machine learning

## Run locally

1. Install Python 3.10+.
2. Open a terminal in this folder.
3. Install dependencies:

   pip install -r requirements.txt

4. Start the application:

   python app.py

5. Open:

   http://127.0.0.1:5000

## Risk rules
- 0–30: Low
- 31–60: Medium
- 61–80: High
- 81–100: Critical

The dashboard does not create an ML prediction. It analyzes the existing transaction data and Fraud_Status field using descriptive statistics and rule-based risk bands.
