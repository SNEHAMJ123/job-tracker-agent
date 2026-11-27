# AI Job Application Tracker
Type where you applied (or use the form). Everything is saved to `applications.xlsx`: company, job title, location,
date applied, status, interview date/time/type, job link, job description, notes. A Summary sheet counts statuses with live formulas.

- **Agent**: “Applied to Infosys as Data Analyst in Pune yesterday” · “Infosys interview next Tuesday 11am video” · “Got an offer from TCS”
- **Dashboard**: upcoming interviews (highlighted when ≤2 days), follow-up reminders, pipeline chart, `.ics` calendar export
- You can edit the Excel file directly (close it before saving from the app).

    python -m venv .venv && source .venv/bin/activate
    pip install -r requirements.txt
    cp .env.example .env      # add OPENAI_API_KEY
    streamlit run app.py
