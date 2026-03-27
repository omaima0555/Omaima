Groundup Chatbot

Local run steps:
1) Open terminal in this folder
2) pip install -r requirements.txt
3) streamlit run src/chatbot_app.py --server.port 8503

Open in browser:
http://localhost:8503

What this app does:
1) Greets user by time (Good Morning / Good Afternoon / Good Evening from GroundUp team).
2) Collects 20 screening questions in chat-style UI (black visible text).
3) Generates screening Word report with benchmark summary and emails to omaima.irfan@groundup.pk.
4) Asks if financial statements are available:
	- Yes: upload financial files and run hidden analysis.
	- No: collect assumption-based financial questions and generate projections.
5) Uses fixed Pakistan tax slab logic and fixed Pakistan KIBOR debt rate.
6) Runs backend-only financial analysis + valuation and emails reports (not shown on frontend).
7) Shows frontend completion message: "Thank you. We will reach out to you if you meet our requirements."

Optional question source:
- Upload a .docx in sidebar (Question Source) to auto-load first 20 detected questions.

Public deployment (works even when your laptop is closed):
Option A - Render (recommended)
1) Push this folder to GitHub.
2) Create new Web Service on Render from that repo.
3) Render will use Procfile and setup.sh automatically.
4) Add environment variables in Render dashboard:
	- SMTP_HOST
	- SMTP_PORT
	- SMTP_USER
	- SMTP_PASSWORD
	- SENDER_EMAIL
5) Deploy; Render gives a permanent public URL.

Option B - Streamlit Community Cloud
1) Push code to GitHub.
2) Create app on share.streamlit.io pointing to src/chatbot_app.py.
3) Add SMTP values in app Secrets.
4) Publish to get a public URL.
