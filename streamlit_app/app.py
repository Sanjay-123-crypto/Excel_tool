# app.py
import streamlit as st
import requests
import json
import pandas as pd
import time

st.set_page_config(page_title="Advanced Excel Tracker Updater", layout="wide")

st.title("🤖 Advanced Excel Tracker Updater")

BACKEND = "http://localhost:8000"

# Health check
with st.expander("🔧 Check Backend Health"):
    if st.button("Ping Backend"):
        try:
            resp = requests.get(f"{BACKEND}/health")
            st.write("Response:", resp.status_code, resp.json())
        except Exception as e:
            st.error(f"Health check failed: {e}")

# Predefined tracker templates
TRACKER_TEMPLATES = {
    "attendance": ["date", "employee_id", "employee_name", "check_in", "check_out", "status", "remarks"],
    "leave": ["employee_id", "employee_name", "leave_type", "start_date", "end_date", "days", "status", "approver"],
    "effort": ["date", "employee_id", "employee_name", "project", "task", "hours", "description"],
    "team": ["employee_id", "employee_name", "role", "department", "join_date", "email", "phone"],
    "project": ["project_id", "project_name", "start_date", "end_date", "status", "manager", "budget"]
}

# Template selector
st.sidebar.header("📋 Tracker Templates")
selected_template = st.sidebar.selectbox(
    "Choose tracker type:",
    ["Custom"] + list(TRACKER_TEMPLATES.keys())
)

if selected_template != "Custom":
    template_keys = TRACKER_TEMPLATES[selected_template]
    keys_input = ", ".join(template_keys)
    st.sidebar.info(f"Using {selected_template} template with {len(template_keys)} fields")
else:
    keys_input = ""

# Main functionality
st.header("📊 Step 1: Upload Tracker Excel Files")
col1, col2 = st.columns([2, 1])

with col1:
    uploaded_files = st.file_uploader("Upload .xlsx files", type="xlsx", 
                                    accept_multiple_files=True, key="main_uploader")

with col2:
    keys_input = st.text_area("Enter keys (comma separated)", 
                            value=keys_input,
                            height=150,
                            placeholder="date, employee_id, employee_name, hours, project...")

predict_btn = st.button("🔍 Predict Target Cells")

if predict_btn and uploaded_files and keys_input:
    with st.spinner("Analyzing tracker files with ML..."):
        keys_list = [k.strip() for k in keys_input.split(",") if k.strip()]
        
        # Store file contents in session state for later use
        file_contents = []
        for f in uploaded_files:
            # Reset file pointer and read content
            f.seek(0)
            content = f.getvalue()
            file_contents.append((f.name, content))
        
        st.session_state['file_contents'] = file_contents
        
        files = [("files", (name, content, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")) 
                for name, content in file_contents]
        data = {"keys": json.dumps(keys_list)}
        try:
            resp = requests.post(f"{BACKEND}/predict", files=files, data=data)
            if resp.ok:
                prediction_data = resp.json()
                predictions = prediction_data.get('predictions', [])
                st.success(f"Found {len(predictions)} predictions across {len(uploaded_files)} files!")
                st.session_state['prediction_data'] = prediction_data
                st.session_state['keys_list'] = keys_list
                
                # Show tracker type analysis
                if predictions:
                    tracker_types = [p.get('tracker_type', 'unknown') for p in predictions]
                    type_counts = pd.Series(tracker_types).value_counts()
                    st.write("**Detected Tracker Types:**")
                    for tracker_type, count in type_counts.items():
                        st.write(f"- {tracker_type}: {count} predictions")
            else:
                st.error("Prediction failed: " + resp.text)
        except Exception as e:
            st.error(f"Prediction failed: {e}")

prediction_data = st.session_state.get('prediction_data')
file_contents = st.session_state.get('file_contents')
keys_list = st.session_state.get('keys_list', [])

# Display predictions and get user input
if prediction_data and file_contents and prediction_data.get('predictions'):
    st.header("✅ Step 2: Review & Update Tracker Data")
    
    # Group predictions by tracker type for better organization
    predictions_by_type = {}
    for pred in prediction_data.get('predictions', []):
        tracker_type = pred.get('tracker_type', 'general')
        if tracker_type not in predictions_by_type:
            predictions_by_type[tracker_type] = []
        predictions_by_type[tracker_type].append(pred)
    
    # Display predictions by tracker type
    for tracker_type, type_predictions in predictions_by_type.items():
        with st.expander(f"📁 {tracker_type.upper()} Trackers ({len(type_predictions)} predictions)"):
            # Filter by confidence
            confidence_threshold = st.slider(
                f"Confidence Threshold for {tracker_type}",
                0.0, 1.0, 0.7, 0.05,
                key=f"conf_{tracker_type}"
            )
            
            predictions_df = []
            for i, pred in enumerate(type_predictions):
                pred_dict = {
                    "Select": False,
                    "File": pred.get("filename", ""),
                    "Sheet": pred.get("sheet_name", ""),
                    "Cell": pred.get("cell", ""),
                    "Key": pred.get("key", ""),
                    "Confidence": round(pred.get("confidence", 0), 3),
                    "Reason": pred.get("reason", ""),
                    "Header Match": "✅" if pred.get("is_header_match") else "❌",
                    "Original_Index": i
                }
                predictions_df.append(pred_dict)
            
            df = pd.DataFrame(predictions_df)
            high_conf_df = df[df["Confidence"] >= confidence_threshold].copy()
            
            if not high_conf_df.empty:
                st.dataframe(high_conf_df, use_container_width=True)
    
    # Unified value input section
    st.header("📝 Enter Values for Update")
    
    # Create a clean form for value input
    value_inputs = {}
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("Key Values")
        for key in keys_list:
            value = st.text_input(
                f"Value for '{key}'",
                key=f"value_{key}",
                placeholder=f"Enter value for {key}..."
            )
            if value:
                value_inputs[key] = value
    
    with col2:
        st.subheader("Quick Templates")
        if st.button("Fill Current Date"):
            current_date = pd.Timestamp.now().strftime("%Y-%m-%d")
            for key in keys_list:
                if 'date' in key.lower():
                    st.session_state[f"value_{key}"] = current_date
        
        if st.button("Fill Default Status"):
            for key in keys_list:
                if 'status' in key.lower():
                    st.session_state[f"value_{key}"] = "Active"
    
    # Bulk operations
    st.header("🔄 Bulk Operations")
    
    # Select all high confidence predictions
    all_predictions = prediction_data.get('predictions', [])
    high_confidence_predictions = [p for p in all_predictions if p.get('confidence', 0) >= 0.7]
    
    if high_confidence_predictions:
        st.info(f"Found {len(high_confidence_predictions)} high-confidence predictions (≥70%)")
        
        if st.button("✅ Select All High-Confidence Predictions"):
            st.session_state['selected_predictions'] = high_confidence_predictions
            st.success(f"Selected {len(high_confidence_predictions)} predictions")
    
    # Manual selection override
    st.subheader("Manual Selection")
    selected_indices = st.multiselect(
        "Select specific predictions to use:",
        options=[f"{i}: {p['key']} -> {p['cell']} ({p['filename']})" 
                for i, p in enumerate(all_predictions)],
        default=None,
        help="Hold Ctrl to select multiple"
    )
    
    # Parse selected indices
    selected_predictions = []
    if selected_indices:
        for selection in selected_indices:
            idx = int(selection.split(":")[0])
            selected_predictions.append(all_predictions[idx])
    
    # Use session state selections if no manual selection
    if not selected_predictions and 'selected_predictions' in st.session_state:
        selected_predictions = st.session_state['selected_predictions']
    
    # Execute button
    if st.button("🚀 Update Trackers & Download ZIP", type="primary"):
        if value_inputs and selected_predictions:
            assignments = selected_predictions
            
            files = [("files", (name, content, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")) 
                    for name, content in file_contents]
            exec_data = {
                "assignments": json.dumps(assignments),
                "values": json.dumps(value_inputs),
                "corrections": "[]"  # Optional: add correction feedback
            }
            
            with st.spinner("Updating tracker files..."):
                try:
                    resp = requests.post(f"{BACKEND}/execute", files=files, data=exec_data)
                    if resp.ok:
                        st.success("✅ Trackers updated successfully!")
                        
                        # Show summary
                        st.info(f"""
                        **Update Summary:**
                        - Updated {len(assignments)} cells
                        - Processed {len(value_inputs)} values
                        - Modified {len(uploaded_files)} files
                        
                        **Values inserted:**
                        {chr(10).join([f"- {k}: {v}" for k, v in value_inputs.items()])}
                        """)
                        
                        # Download button
                        st.download_button(
                            "📥 Download Updated Trackers (ZIP)",
                            data=resp.content,
                            file_name="updated_trackers.zip",
                            mime="application/zip",
                            key="download_zip"
                        )
                        
                    else:
                        st.error(f"Update failed: {resp.text}")
                except Exception as e:
                    st.error(f"Update error: {e}")
        else:
            st.warning("Please select predictions and enter values.")

# File metadata display
if prediction_data and prediction_data.get('files_meta'):
    with st.expander("📁 Uploaded Files Analysis"):
        for meta in prediction_data['files_meta']:
            st.write(f"**{meta['filename']}**")
            for sheet in meta.get('sheets', []):
                if isinstance(sheet, dict):
                    st.write(f"  - {sheet.get('name', 'Unknown')}: {sheet.get('row_count', 0)} rows, {sheet.get('col_count', 0)} columns")
                else:
                    st.write(f"  - {sheet}")