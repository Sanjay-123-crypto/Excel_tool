<!--python -m venv venv
# On Windows: venv\Scripts\activate
# On Mac/Linux: source venv/bin/activate>
pip install -r requirements.txt
cd backend
uvicorn main:app --reload --host 0.0.0.0 --port 8000
cd streamlit_app
streamlit run app.py
API Documentation: http://localhost:8000/docs