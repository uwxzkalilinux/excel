# Excel Automation & Reporting Hub 🚢

A Streamlit-based Business Intelligence tool designed for Port Operations. Automate data cleaning, reconciliation, anomaly detection, and reporting.

## 📂 Project Structure

```
/
├── app.py                # Main application file containing all modules
├── requirements.txt      # List of dependencies for Streamlit Cloud
└── README.md             # This documentation
```

## 🚀 How to Run Locally

1.  **Install Python 3.9+**
2.  **Install Dependencies**:
    ```bash
    pip install -r requirements.txt
    ```
3.  **Run the App**:
    ```bash
    streamlit run app.py
    ```

## ☁️ Deployment Guide (Streamlit Cloud - Free)

1.  **Push to GitHub**:
    *   Create a new repository on GitHub.
    *   Upload `app.py` and `requirements.txt` to the root of the repository.

2.  **Deploy**:
    *   Go to [share.streamlit.io](https://share.streamlit.io/) and log in.
    *   Click "New app".
    *   Select your GitHub repository.
    *   Set **Main file path** to `app.py`.
    *   Click **Deploy**.

## 🛠 Features

1.  **Data Laundry**: Upload distinct Excel/CSV files, remove duplicates, fill missing values, and trim whitespace.
2.  **Smart Reconciler**: Compare two files (e.g., Finance vs Operations) and identify missing records.
3.  **Anomaly Detector**: Define business logic rules to automatically flag critical errors.
4.  **Dashboard**: Visualize data distributions and trends (if time data exists).
5.  **PDF Reporting**: Select filtered error rows and generate a professional PDF report.
