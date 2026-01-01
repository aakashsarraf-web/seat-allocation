import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import io
import logging
import gspread
from google.oauth2.service_account import Credentials
import re
import time

# --- GOOGLE SHEETS FUNCTIONS ---
CREDENTIALS_FILE = "credentials.json"
SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

@st.cache_resource
def get_gspread_client():
    """Create and cache gspread client. Supports both local file and Streamlit Cloud secrets."""
    try:
        # Try Streamlit Cloud secrets first
        if "gcp_service_account" in st.secrets:
            creds = Credentials.from_service_account_info(
                st.secrets["gcp_service_account"], 
                scopes=SCOPES
            )
            return gspread.authorize(creds)
        # Fall back to local credentials file
        else:
            creds = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=SCOPES)
            return gspread.authorize(creds)
    except Exception as e:
        st.error(f"Failed to connect to Google Sheets: {e}")
        return None

def load_seats_from_gsheets(sheet_url, worksheet_name=None):
    """Load seat data from Google Sheets. Tries first sheet if worksheet_name not specified."""
    try:
        client = get_gspread_client()
        if not client:
            st.error("Could not create Google Sheets client")
            return None
        
        spreadsheet = client.open_by_url(sheet_url)
        available_sheets = [ws.title for ws in spreadsheet.worksheets()]
        st.info(f"Available worksheets: {available_sheets}")
        
        # Try to find the right worksheet
        if worksheet_name and worksheet_name in available_sheets:
            worksheet = spreadsheet.worksheet(worksheet_name)
        elif "Seating Plan" in available_sheets:
            worksheet = spreadsheet.worksheet("Seating Plan")
        elif "Seats" in available_sheets:
            worksheet = spreadsheet.worksheet("Seats")
        elif "Sheet1" in available_sheets:
            worksheet = spreadsheet.worksheet("Sheet1")
        else:
            worksheet = spreadsheet.sheet1
        
        st.info(f"Loading from worksheet: {worksheet.title}")
        data = worksheet.get_all_records()
        
        if not data:
            st.warning("Worksheet is empty or has no header row")
            return None
            
        df = pd.DataFrame(data)
        df.columns = [c.strip() for c in df.columns]
        
        # Check for required columns
        if 'SeatNo' not in df.columns:
            st.error(f"Missing 'SeatNo' column. Found columns: {list(df.columns)}")
            return None
            
        if 'Bay' in df.columns: 
            df['Bay'] = df['Bay'].astype(str).str.strip()
        if 'Participant Details' in df.columns:
            df['Participant Details'] = df['Participant Details'].fillna("").astype(str)
        else:
            df['Participant Details'] = ""
            
        return df
    except gspread.exceptions.SpreadsheetNotFound:
        st.error("Spreadsheet not found. Make sure the URL is correct and shared with the service account.")
        return None
    except gspread.exceptions.APIError as e:
        st.error(f"Google API Error: {e}. Make sure the sheet is shared with: allocator-test@seat-allocator-482017.iam.gserviceaccount.com")
        return None
    except Exception as e:
        st.error(f"Error loading from Google Sheets: {type(e).__name__}: {e}")
        return None

def load_participants_from_gsheets(sheet_url, worksheet_name="Participants"):
    """Load participants from Google Sheets."""
    try:
        client = get_gspread_client()
        if not client:
            return pd.DataFrame()
        spreadsheet = client.open_by_url(sheet_url)
        worksheet = spreadsheet.worksheet(worksheet_name)
        data = worksheet.get_all_records()
        df = pd.DataFrame(data)
        if 'Full_Label' in df.columns:
            df['Search_Label'] = df['Full_Label'].astype(str)
        else:
            df['Search_Label'] = df.iloc[:, 0].astype(str) + " | " + df.iloc[:, 1].astype(str)
        return df
    except gspread.exceptions.WorksheetNotFound:
        st.warning(f"Worksheet '{worksheet_name}' not found.")
        return pd.DataFrame()
    except Exception as e:
        st.error(f"Error loading participants: {e}")
        return pd.DataFrame()

def sync_seat_to_gsheets(sheet_url, seat_no, participant_details, worksheet_name="Seating Plan"):
    """Update a single seat assignment in Google Sheets."""
    try:
        client = get_gspread_client()
        if not client:
            return False
        spreadsheet = client.open_by_url(sheet_url)
        try:
            worksheet = spreadsheet.worksheet(worksheet_name)
        except:
            worksheet = spreadsheet.sheet1
        
        # Find the cell with the seat number
        cell = worksheet.find(seat_no)
        if cell:
            # Participant Details is typically column 5 (E)
            worksheet.update_cell(cell.row, 5, participant_details)
            return True
        return False
    except Exception as e:
        st.error(f"Error syncing to Google Sheets: {e}")
        return False


# --- 1. DATA LOADING FUNCTIONS ---
def load_seat_data(uploaded_file):
    """Loads the Map Layout"""
    if uploaded_file:
        try:
            if uploaded_file.name.endswith('.csv'): df = pd.read_csv(uploaded_file)
            else: df = pd.read_excel(uploaded_file)
            
            df.columns = [c.strip() for c in df.columns]
            if 'Bay' in df.columns: df['Bay'] = df['Bay'].astype(str).str.strip()
            if 'Participant Details' in df.columns: 
                df['Participant Details'] = df['Participant Details'].fillna("").astype(str)
            return df
        except (ValueError, KeyError, pd.errors.ParserError) as e:
            st.warning(f"Error loading seat file: {e}. Using synthetic data.")
            return get_synthetic_seats()
    return get_synthetic_seats()

def get_synthetic_seats():
    data = []
    # All 13 bays with correct dimensions from layout
    bays = {
        'G1': (18, 12), 'G2': (18, 12), 'G3': (18, 12), 'G4': (18, 12), 'G5': (12, 18),
        'L1': (18, 12), 'L2': (18, 12), 'L3': (18, 12), 'L4': (18, 12), 'L5': (12, 18),
        'C1': (5, 30), 'C2': (5, 30), 'C3': (5, 30)
    }
    for bay, (rows, cols) in bays.items():
        for r in range(1, rows+1):
            for c in range(1, cols+1):
                data.append({'SeatNo': f"{bay}-{r}-{c}", 'Bay': bay, 'Row': r, 'Column': c, 'Participant Details': ''})
    return pd.DataFrame(data)

def load_participants(uploaded_file):
    if uploaded_file:
        try:
            if uploaded_file.name.endswith('.csv'): df = pd.read_csv(uploaded_file)
            else: df = pd.read_excel(uploaded_file)
            # Use Full_Label if exists, otherwise create from first two columns
            if 'Full_Label' in df.columns:
                df['Search_Label'] = df['Full_Label'].astype(str)
            else:
                df['Search_Label'] = df.iloc[:, 0].astype(str) + " | " + df.iloc[:, 1].astype(str)
            return df
        except (ValueError, KeyError, pd.errors.ParserError) as e:
            st.warning(f"Error loading participant file: {e}")
            return pd.DataFrame()
    return pd.DataFrame()

# --- 2. COORDINATE MAPPING ---
def generate_coordinates(df):
    layout_map = {
        'G5': (-45, 10), 'G1': (-13, 20), 'G2': (-26, 20), 'G4': (-13, 1), 'G3': (-26, 1),
        'L5': (28, 10),  'L1': (1, 20),   'L2': (14, 20),  'L4': (1, 1),   'L3': (14, 1),
        'C1': (-30, -7), 'C2': (1, -7),   'C3': (-15, -13)
    }
    coords = []
    for index, row in df.iterrows():
        bay = str(row['Bay']).strip()
        try:
            r, c = int(row['Row']), int(row['Column'])
            if bay in layout_map:
                x_off, y_off = layout_map[bay]
                final_x = x_off + c
                # Adjust Y based on bay type: C bays go down, others go up
                max_rows = 18 if bay not in ['G5', 'L5', 'C1', 'C2', 'C3'] else (12 if bay in ['G5', 'L5'] else 5)
                final_y = (y_off - r) if 'C' in bay else (y_off + (max_rows - r))
                coords.append({'index': index, 'X': final_x, 'Y': final_y})
        except (ValueError, TypeError) as e:
            logging.debug(f"Skipping row {index}: {e}")
            continue
        
    coord_df = pd.DataFrame(coords)
    if not coord_df.empty:
        return df.join(coord_df.set_index('index'), how='inner')
    return df

# --- 3. APP CONFIG ---
st.set_page_config(layout="wide", page_title="Seat Master Pro")

# Initialize Session State
if 'seat_data' not in st.session_state:
    st.session_state.seat_data = get_synthetic_seats()
    st.session_state.participant_db = pd.DataFrame()
    st.session_state.selected_seat = None
    st.session_state.zoom_lock = "LOCKED_VIEW"
    st.session_state.loaded_file_name = None
    st.session_state.loaded_participant_name = None
    st.session_state.use_gsheets = False
    st.session_state.gsheet_url = ""
    st.session_state.gsheet_connected = False
    st.session_state.last_refresh = 0

# --- SIDEBAR ---
with st.sidebar:
    st.header("📂 1. Data Source")
    
    # Toggle between Excel and Google Sheets
    data_source = st.radio("Choose data source:", ["📁 Excel Upload", "📊 Google Sheets"], 
                           index=1 if st.session_state.use_gsheets else 0)
    st.session_state.use_gsheets = (data_source == "📊 Google Sheets")
    
    if st.session_state.use_gsheets:
        # Google Sheets mode
        st.text_input("Google Sheet URL:", key="gsheet_url_input", 
                      value=st.session_state.gsheet_url,
                      placeholder="Paste your Google Sheet URL")
        
        col1, col2 = st.columns(2)
        with col1:
            if st.button("🔗 Connect", type="primary"):
                url = st.session_state.gsheet_url_input
                if url:
                    st.session_state.gsheet_url = url
                    with st.spinner("Connecting..."):
                        seats_df = load_seats_from_gsheets(url)
                        if seats_df is not None and not seats_df.empty:
                            st.session_state.seat_data = generate_coordinates(seats_df)
                            st.session_state.gsheet_connected = True
                            st.success(f"✅ Connected! Loaded {len(seats_df)} seats")
                            
                            # Try to load participants too
                            parts_df = load_participants_from_gsheets(url)
                            if not parts_df.empty:
                                st.session_state.participant_db = parts_df
                                st.success(f"✅ Loaded {len(parts_df)} participants")
                            st.rerun()
                        else:
                            st.error("Could not load seat data")
                else:
                    st.warning("Please enter a Sheet URL")
        
        with col2:
            if st.button("🔄 Refresh"):
                if st.session_state.gsheet_url:
                    with st.spinner("Refreshing..."):
                        seats_df = load_seats_from_gsheets(st.session_state.gsheet_url)
                        if seats_df is not None:
                            st.session_state.seat_data = generate_coordinates(seats_df)
                            st.session_state.last_refresh = time.time()
                            st.rerun()
        
        if st.session_state.gsheet_connected:
            st.success("🟢 Connected to Google Sheets")
            
            # Auto-refresh option
            auto_refresh = st.selectbox("Auto-refresh:", 
                                        ["Off", "5 seconds", "10 seconds", "30 seconds"],
                                        index=0)
            if auto_refresh != "Off":
                interval = int(auto_refresh.split()[0])
                st.info(f"Auto-refreshing every {interval}s")
                time.sleep(interval)
                st.rerun()
    else:
        # Excel upload mode
        f_seats = st.file_uploader("Upload Seat Layout (Excel)", type=['xlsx'], key='u_seats')
        
        if f_seats:
            if st.session_state.loaded_file_name != f_seats.name:
                raw = load_seat_data(f_seats)
                st.session_state.seat_data = generate_coordinates(raw)
                st.session_state.loaded_file_name = f_seats.name
                st.success("File Loaded Successfully!")
                st.rerun()

        f_parts = st.file_uploader("Upload Participants (Excel)", type=['xlsx'], key='u_parts')
        if f_parts:
            if st.session_state.loaded_participant_name != f_parts.name:
                st.session_state.participant_db = load_participants(f_parts)
                st.session_state.loaded_participant_name = f_parts.name
                st.success(f"Loaded {len(st.session_state.participant_db)} people")

    st.divider()
    
    st.header("💾 2. Save Changes")
    buffer = io.BytesIO()
    export_df = st.session_state.seat_data.copy()
    valid_cols = [c for c in export_df.columns if c not in ['X', 'Y', 'Color', 'Label', 'CleanName', 'index']]
    
    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
        export_df[valid_cols].to_excel(writer, index=False)
        
    st.download_button(
        label="Download Updated Excel",
        data=buffer.getvalue(),
        file_name="Final_Seating_Plan.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    
    st.divider()
    view_mode = st.radio("Display Labels:", ["All", "Occupied Only", "None"], index=1)

# --- 4. DATA PREP (Visual Calculation) ---
df = st.session_state.seat_data

# Regenerate coords if missing
if 'X' not in df.columns:
    df = generate_coordinates(df)
    st.session_state.seat_data = df
    if 'X' not in df.columns: st.stop()

# RECALCULATE COLORS & LABELS ON EVERY RUN
# This ensures the map updates immediately when data changes
def get_color(row):
    if row['SeatNo'] == st.session_state.selected_seat: return '#F1C40F' # Yellow
    val = str(row['Participant Details']).strip().upper()
    if val == "BLOCKED": return '#E74C3C' # Red
    if len(val) > 1: return '#2ECC71' # Green
    return '#ECF0F1' # Grey

def get_label(row):
    val = str(row['Participant Details']).strip()
    if view_mode == "None": return ""
    if len(val) > 1:
        # Extract just the name from "P-1001 | Bob Brown (Organizer)" -> "Bob Brown"
        import re
        match = re.search(r'\|\s*([^(]+)', val)
        if match:
            return match.group(1).strip()
        return val  # Fallback to full value if pattern doesn't match
    if view_mode == "All":
        return str(row['SeatNo'])
    return ""

# Apply visuals
df['Color'] = df.apply(get_color, axis=1)
df['Label'] = df.apply(get_label, axis=1)

# Create clean name for hover (extract name from "P-1001 | Bob Brown (Organizer)" -> "Bob Brown")
import re
def extract_name(val):
    val = str(val).strip()
    match = re.search(r'\|\s*([^(]+)', val)
    return match.group(1).strip() if match else (val if len(val) > 1 else "Empty")
df['CleanName'] = df['Participant Details'].apply(extract_name)

# --- 5. MAIN INTERFACE ---
c1, c2 = st.columns([3, 1])

with c1:
    fig = go.Figure()
    
    fig.add_trace(go.Scatter(
        x=df['X'], y=df['Y'],
        mode='markers+text',
        marker=dict(symbol='square', size=17, color=df['Color'], line=dict(width=0.5, color='gray')),
        text=df['Label'], textfont=dict(size=8), textposition="middle center",
        customdata=df[['SeatNo', 'Bay', 'CleanName']],
        hovertemplate="Seat: %{customdata[0]}<br>Name: %{customdata[2]}<extra></extra>",
        unselected=dict(marker=dict(opacity=1)),  # Prevent fading on selection
        selected=dict(marker=dict(opacity=1))
    ))
    
    fig.add_shape(type="rect", x0=-20, y0=42, x1=20, y1=47, fillcolor="#5B2C6F", line=dict(color="black"))
    fig.add_annotation(x=0, y=44.5, text="STAGE", font=dict(color="white"), showarrow=False)

    fig.update_layout(
        height=750,
        xaxis=dict(visible=False, fixedrange=False),
        yaxis=dict(visible=False, scaleanchor="x", scaleratio=1),
        plot_bgcolor="white", dragmode="pan", margin=dict(l=0, r=0, t=0, b=0),
        uirevision=st.session_state.zoom_lock # Static ID locks camera
    )
    event = st.plotly_chart(
        fig, 
        on_select="rerun", 
        selection_mode="points", 
        use_container_width=True,
        key="seat_map_chart"  # Stable key preserves zoom across reruns
    )
    
    if event and event['selection']['points']:
        idx = event['selection']['points'][0]['point_index']
        clicked_id = df.iloc[idx]['SeatNo']
        if st.session_state.selected_seat != clicked_id:
            st.session_state.selected_seat = clicked_id
            st.rerun()  # Rerun to update details pane - key parameter preserves zoom

# --- 6. DETAILS PANE ---
with c2:
    if st.session_state.selected_seat:
        mask = df['SeatNo'] == st.session_state.selected_seat
        curr_row = df[mask].iloc[0]
        # Crucial: Get the exact index to update the MAIN dataframe
        idx_to_update = df[mask].index[0]
        
        st.subheader("Seat Details")
        st.info(f"📍 **{curr_row['SeatNo']}**")
        
        current_val = str(curr_row['Participant Details']).strip()
        
        # --- BLOCKED STATE ---
        if current_val == "BLOCKED":
            st.error("⛔ BLOCKED")
            if st.button("🔓 Unblock"):
                st.session_state.seat_data.at[idx_to_update, 'Participant Details'] = ""
                # Sync to Google Sheets if connected
                if st.session_state.use_gsheets and st.session_state.gsheet_connected:
                    sync_seat_to_gsheets(st.session_state.gsheet_url, curr_row['SeatNo'], "")
                st.rerun()

        # --- OCCUPIED STATE ---
        elif len(current_val) > 1:
            st.success("✅ OCCUPIED")
            st.write(f"**Assigned:** {current_val}")
            
            # Show Full Details
            pdb = st.session_state.participant_db
            if not pdb.empty:
                match = pdb[pdb['Search_Label'] == current_val]
                if not match.empty:
                    st.divider()
                    person = match.iloc[0]
                    for col in pdb.columns:
                        if col != 'Search_Label':
                            st.write(f"**{col}:** {person[col]}")
            
            st.divider()
            if st.button("❌ Vacate"):
                st.session_state.seat_data.at[idx_to_update, 'Participant Details'] = ""
                # Sync to Google Sheets if connected
                if st.session_state.use_gsheets and st.session_state.gsheet_connected:
                    sync_seat_to_gsheets(st.session_state.gsheet_url, curr_row['SeatNo'], "")
                st.rerun()

        # --- AVAILABLE STATE ---
        else:
            st.write("Status: **Available**")
            
            tab_alloc, tab_block = st.tabs(["Alloc", "Block"])
            
            with tab_block:
                if st.button("⛔ Block Seat"):
                    st.session_state.seat_data.at[idx_to_update, 'Participant Details'] = "BLOCKED"
                    # Sync to Google Sheets if connected
                    if st.session_state.use_gsheets and st.session_state.gsheet_connected:
                        sync_seat_to_gsheets(st.session_state.gsheet_url, curr_row['SeatNo'], "BLOCKED")
                    st.rerun()
            
            with tab_alloc:
                # Filter Logic
                allocated_list = st.session_state.seat_data['Participant Details'].unique()
                
                if not st.session_state.participant_db.empty:
                    pdb = st.session_state.participant_db
                    available = pdb[~pdb['Search_Label'].isin(allocated_list)]
                    
                    options = ["Select..."] + list(available['Search_Label'].unique())
                    selection = st.selectbox("Assign:", options)
                    
                    if selection != "Select..." and st.button("Confirm"):
                        st.session_state.seat_data.at[idx_to_update, 'Participant Details'] = selection
                        # Sync to Google Sheets if connected
                        if st.session_state.use_gsheets and st.session_state.gsheet_connected:
                            sync_seat_to_gsheets(st.session_state.gsheet_url, curr_row['SeatNo'], selection)
                        st.rerun()
                else:
                    manual = st.text_input("Name:")
                    if st.button("Manual Assign"):
                        st.session_state.seat_data.at[idx_to_update, 'Participant Details'] = manual
                        # Sync to Google Sheets if connected
                        if st.session_state.use_gsheets and st.session_state.gsheet_connected:
                            sync_seat_to_gsheets(st.session_state.gsheet_url, curr_row['SeatNo'], manual)
                        st.rerun()
    else:
        st.info("👈 Select a seat.")