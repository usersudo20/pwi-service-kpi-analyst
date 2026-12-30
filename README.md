# PWI Service KPI Analyst

Keep `PWI Service KPIs.xlsx` beside `app.py`. From this directory, run the following in a Python virtual environment.

```sh
pip install -r requirements.txt
streamlit run app.py
```

## OpenAI
Set `OPENAI_API_KEY` in your environment or in a private `.streamlit/secrets.toml` file. Keep secrets out of version control. Optionally set the environment variable `OPENAI_MODEL` to override `gpt-4.1-mini`.

With a key, opening the app or changing filters sends the filtered synthetic KPI table to OpenAI for a brief. Each question sends that table, KPI definitions and the question. API charges may apply. Without a key, the dashboard works locally and the AI tab previews the table.

## Reading the report
Use **View** at the top of the sidebar to switch between **By theme** (default) and **By KPI sheet**. Switching views preserves filters and the current analyst conversation. The sheet view compares both fiscal years for the selected products and quarters. The selected fiscal year determines status, weakest product, bars, raw rows and the closing adoption snapshot. Trends include matching quarters through that year. Sheet status always compares against target.

FY26 defaults to all products and quarters. Comparisons use the same quarters last year. FY24 is unavailable, so FY25 growth and the change in growth rate are unavailable. The growth card shows the revenue change in millions. Other changes use percentage points.

Retention uses the first selected quarter's opening customers. Attach and adoption use the last selected quarter's press counts. Launches are grouped by launch quarter and scored on 12-month outcomes. N/A means missing history or no eligible observations. The scorecard shows the lowest product rate. OpenAI receives the product contributing the largest denominator-weighted shortfall for each missed target.
