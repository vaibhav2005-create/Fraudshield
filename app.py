from flask import Flask, render_template, jsonify
import pandas as pd

app = Flask(__name__)

DATA_FILE = "data/fraud_data.xlsx"


def load_data():
    df = pd.read_excel(DATA_FILE)

    df["Transaction_Date"] = pd.to_datetime(
        df["Transaction_Date"],
        errors="coerce"
    )

    return df


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/api/data")
def get_data():

    df = load_data()

    total_transactions = len(df)

    fraud_transactions = (
        df["Fraud_Status"]
        .astype(str)
        .str.lower()
        .eq("fraud")
        .sum()
    )

    legitimate_transactions = (
        total_transactions - fraud_transactions
    )

    fraud_rate = (
        fraud_transactions / total_transactions * 100
        if total_transactions > 0
        else 0
    )

    total_amount = df["Transaction_Amount"].sum()

    fraud_amount = df.loc[
        df["Fraud_Status"].astype(str).str.lower() == "fraud",
        "Transaction_Amount"
    ].sum()

    average_risk = df["Risk_Score"].mean()

    return jsonify({
        "total_transactions": int(total_transactions),
        "fraud_transactions": int(fraud_transactions),
        "legitimate_transactions": int(legitimate_transactions),
        "fraud_rate": round(fraud_rate, 2),
        "total_amount": float(total_amount),
        "fraud_amount": float(fraud_amount),
        "average_risk": round(float(average_risk), 2)
    })


if __name__ == "__main__":
    app.run(debug=True)