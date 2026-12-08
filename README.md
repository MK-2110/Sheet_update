<div align="center">

# 🗓️ Timesheet Builder

**Build a month's timesheet and export it to Excel**

![Python](https://img.shields.io/badge/Python-3776AB?logo=python&logoColor=white) ![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?logo=streamlit&logoColor=white)

</div>

## ✨ Features
- Lays out the days of the chosen month
- AI help to fill entries from a text prompt
- Formatted Excel export

## 🔄 How it works
```mermaid
flowchart LR
  A[Month and details] --> B[Timesheet table]
  C[Text prompt] --> D[AI model] --> B
  B --> E[Excel file]
```

## 📁 Project layout
```
timesheet_streamlit.py   the whole app
.streamlit/config.toml   theme and server settings
requirements.txt
```

## 🚀 Run it
```bash
pip install -r requirements.txt
streamlit run timesheet_streamlit.py
```

---
<div align="center"><sub>Made by <a href="https://github.com/MK-2110">Mithun Kumar N</a></sub></div>
