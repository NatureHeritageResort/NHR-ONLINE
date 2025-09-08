import streamlit as st
import pandas as pd
import calendar
from datetime import datetime, timedelta
import os
import shutil
import time

# ==============================================
# CONSTANTS AND CONFIGURATION
# ==============================================
BASE_DIR = r"C:\Users\vipul\OneDrive\Desktop\NHR"  # Fixed trailing backslash
DATE_FORMAT = "%d-%b-%y"  # dd-mmm-yy format

Room_typeS = {
    "Deluxe Room": 13,
    "Family Suits": 8,
    "Superior Room": 4
}

FILE_PATHS = {
    'booking': os.path.join(BASE_DIR, "Booking_data.csv"),
    'rooms': os.path.join(BASE_DIR, "Booking_Rooms.csv"),
    'advances': os.path.join(BASE_DIR, "Booking_Advances.csv"),
    'dropdown': os.path.join(BASE_DIR, "dropdown_data.xlsx")
}

PASSWORD = "123456"

# ==============================================
# UTILITY FUNCTIONS
# ==============================================
def format_date(date_obj):
    """Format date to dd-mmm-yy string"""
    if pd.isna(date_obj) or not date_obj:
        return ""
    if isinstance(date_obj, str):
        try:
            date_obj = pd.to_datetime(date_obj)
        except:
            return date_obj
    return date_obj.strftime(DATE_FORMAT).upper()

def parse_date(date_str):
    """Parse dd-mmm-yy string to date object"""
    if pd.isna(date_str) or not date_str:
        return None
    try:
        return datetime.strptime(date_str, DATE_FORMAT).date()
    except:
        try:
            return pd.to_datetime(date_str).date()
        except:
            return None

def create_empty_dataframe(columns):
    """Create empty DataFrame with specified columns"""
    return pd.DataFrame(columns=columns)

def write_all(booking_df, rooms_df, advances_df):
    """Write all DataFrames to their respective CSV files"""
    try:
        booking_df.to_csv(FILE_PATHS['booking'], index=False)
        rooms_df.to_csv(FILE_PATHS['rooms'], index=False)
        advances_df.to_csv(FILE_PATHS['advances'], index=False)
        return True
    except Exception as e:
        st.error(f"Failed to write data files: {e}")
        return False

# ==============================================
# DATA LOADING FUNCTIONS
# ==============================================
def load_dropdown_data():
    """Load agent and company dropdown data"""
    try:
        if not os.path.exists(FILE_PATHS['dropdown']):
            st.error(f"Dropdown file not found at: {FILE_PATHS['dropdown']}")
            return ["NHR"], []

        xl = pd.ExcelFile(FILE_PATHS['dropdown'])
        agents = xl.parse("Agents")["Agent_Name"].dropna().unique().tolist()
        companies = xl.parse("Companies")["Company_Name"].dropna().unique().tolist()

        # Ensure NHR is first in agent list
        agents = ["NHR"] + [a for a in agents if a != "NHR"]
        return agents, companies

    except Exception as e:
        st.error(f"Error loading dropdown data: {e}")
        return ["NHR"], []

def load_booking_data():
    """Load and format all booking-related data"""
    try:
        # Initialize empty DataFrames
        booking_df = create_empty_dataframe([
            'Booking_ID', 'check_in', 'check_out', 'Guest_Name', 'Night', 
            'Room_Type', 'Qty', 'Pax', 'Contact', 'Rate', 'Plan', 'Agent', 
            'Company', 'Advance_Date', 'Advance_amount', 'Advance_Mode',
            'Pickup_Detail', 'Safari_Detail', 'Confirm_By', 'Remark', 'Status', 
            'Entry_Date', 'Entry_Time', 'Entry_By'
        ])
        
        rooms_df = create_empty_dataframe([
            'Booking_ID', 'check_in', 'check_out', 'Guest_Name', 
            'Room_Type', 'Qty', 'Rate', 'Check_in', 'Check_out'
        ])
        
        advances_df = create_empty_dataframe([
            'Booking_ID', 'check_in', 'check_out', 'Guest_Name',
            'Advance_Date', 'Advance_Amount', 'Advance_Mode'
        ])

        # Load booking data if file exists
        if os.path.exists(FILE_PATHS['booking']):
            booking_df = pd.read_csv(FILE_PATHS['booking'])
            if 'Id' in booking_df.columns:
                booking_df.rename(columns={'Id': 'Booking_ID'}, inplace=True)
            if 'Room_type' in booking_df.columns:
                booking_df.rename(columns={'Room_type': 'Room_Type'}, inplace=True)
            
            # Format dates
            for col in ['check_in', 'check_out', 'Advance_Date', 'Entry_Date']:
                if col in booking_df.columns:
                    booking_df[col] = booking_df[col].apply(format_date)

        # Load rooms data if file exists
        if os.path.exists(FILE_PATHS['rooms']):
            rooms_df = pd.read_csv(FILE_PATHS['rooms'])
            if 'Id' in rooms_df.columns:
                rooms_df.rename(columns={'Id': 'Booking_ID'}, inplace=True)
            if 'Room_type' in rooms_df.columns:
                rooms_df.rename(columns={'Room_type': 'Room_Type'}, inplace=True)
            for col in ['check_in', 'check_out', 'Check_in', 'Check_out']:
                if col in rooms_df.columns:
                    rooms_df[col] = rooms_df[col].apply(format_date)

        # Load advances data if file exists
        if os.path.exists(FILE_PATHS['advances']):
            advances_df = pd.read_csv(FILE_PATHS['advances'])
            if 'Id' in advances_df.columns:
                advances_df.rename(columns={'Id': 'Booking_ID'}, inplace=True)
            for col in ['check_in', 'check_out', 'Advance_Date']:
                if col in advances_df.columns:
                    advances_df[col] = advances_df[col].apply(format_date)

        return booking_df, rooms_df, advances_df

    except Exception as e:
        st.error(f"Error loading booking data: {e}")
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

# ==============================================
# STREAMLIT APP SETUP
# ==============================================
st.set_page_config(layout="wide")
st.title("Nature Heritage Resort - Bandhavgarh Booking System")

# Custom CSS
st.markdown("""
    <style>
    div[data-baseweb="tab"] button {
        font-size: 24px !important;
        padding: 1.5rem !important;
    }
    div[data-baseweb="tab-list"] {
        justify-content: space-around;
    }
    .stTextInput > div > input, .stTextArea textarea, 
    .stSelectbox div, .stNumberInput input, .stDateInput input {
        font-size: 18px !important;
        text-transform: uppercase !important;
    }
    table.booking-table {
        border-collapse: collapse;
        width: 100%;
        font-size: 15px;
        font-family: Arial, sans-serif;
    }
    table.booking-table th, table.booking-table td {
        border: 1px solid #999;
        padding: 6px;
        text-align: center;
        min-width: 38px;
    }
    table.booking-table th {
        background-color: #003366;
        color: white;
    }
    table.booking-table td.room {
        background-color: #f2f2f2;
        font-weight: bold;
    }
    </style>
""", unsafe_allow_html=True)

# Initialize session state
if "room_entries" not in st.session_state:
    st.session_state.room_entries = [{"Room_Type": "", "qty": 1, "rate": 0.0}]
if "advance_entries" not in st.session_state:
    st.session_state.advance_entries = [{"advance_date": datetime.today().date(), "advance_amount": 0.0, "advance_mode": "CASH"}]

# Load data
agent_list, company_list = load_dropdown_data()
booking_df, rooms_df, advances_df = load_booking_data()

# Create tabs
tabs = st.tabs([
    "📅 Booking Calendar",
    "📝 New Booking",
    "📂 Manage All Booking"
])

# ==============================================
# TAB 1: BOOKING CALENDAR
# ==============================================
with tabs[0]:
    # Initialize session state for calendar
    if "calendar_month" not in st.session_state:
        st.session_state.calendar_month = datetime.today().month
        st.session_state.calendar_year = datetime.today().year
    
    # Navigation controls
    nav_col1, nav_col2, nav_col3 = st.columns([1, 2, 1])
    with nav_col1:
        if st.button("⬅️Previous"):
            if st.session_state.calendar_month == 1:
                st.session_state.calendar_month = 12
                st.session_state.calendar_year -= 1
            else:
                st.session_state.calendar_month -= 1
            st.rerun()
    
    with nav_col2:
        month_name = calendar.month_name[st.session_state.calendar_month]
        st.markdown(
            f"<h3 style='text-align:center'>{month_name} {st.session_state.calendar_year}</h3>", 
            unsafe_allow_html=True
        )
    
    with nav_col3:
        if st.button("➡️ Next"):
            if st.session_state.calendar_month == 12:
                st.session_state.calendar_month = 1
                st.session_state.calendar_year += 1
            else:
                st.session_state.calendar_month += 1
            st.rerun()
    
    # Month/Year selection
    with st.expander("🔍 Go To Specific Month & Year"):
        col1, col2, col3 = st.columns([2, 2, 1])
        with col1:
            selected_month = st.selectbox("Month", list(calendar.month_name)[1:], 
                                     index=st.session_state.calendar_month - 1, 
                                     key="goto_month")
        with col2:
            selected_year = st.number_input("Year", min_value=2000, max_value=2100, 
                                         value=st.session_state.calendar_year, 
                                         step=1, key="goto_year")
        with col3:
            if st.button("Go"):
                st.session_state.calendar_month = list(calendar.month_name).index(selected_month)
                st.session_state.calendar_year = selected_year
                st.rerun()

    # Calendar display
    month = st.session_state.calendar_month
    year = st.session_state.calendar_year
    days_in_month = calendar.monthrange(year, month)[1]
    start_day = calendar.monthrange(year, month)[0]
    weekday_names = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]

    try:
        # Prepare room availability data
        active_bookings = booking_df[booking_df["Status"].str.upper() != "CANCELED"]
        active_rooms = rooms_df.merge(active_bookings[['Booking_ID']], on='Booking_ID')
        
        # Convert dates for calculation
        active_rooms['check_in'] = active_rooms['check_in'].apply(parse_date)
        active_rooms['check_out'] = active_rooms['check_out'].apply(parse_date)
        
        availability = {room: [Room_typeS[room]] * days_in_month for room in Room_typeS}
        
        for _, row in active_rooms.iterrows():
            try:
                room = str(row["Room_Type"]).strip()
                if room not in Room_typeS:
                    continue
                    
                in_date = row["check_in"]
                out_date = row["check_out"]
                qty = int(row["Qty"])
                
                if pd.isna(in_date) or pd.isna(out_date):
                    continue
                    
                for d in pd.date_range(in_date, out_date - pd.Timedelta(days=1)):
                    if d.month == month and d.year == year:
                        availability[room][d.day - 1] -= qty
            except:
                continue

        # Generate calendar HTML
        html = "<div style='overflow-x:auto;'><table class='booking-table'>"
        html += "<tr><th>Room Type</th>" + "".join(f"<th>{day}</th>" for day in weekday_names) + "</tr>"
        
        day_pointer = 1
        while day_pointer <= days_in_month:
            html += "<tr><td></td>"
            week_days = []
            for i in range(7):
                if day_pointer == 1 and i < start_day:
                    html += "<td></td>"
                    week_days.append(None)
                elif day_pointer > days_in_month:
                    html += "<td></td>"
                    week_days.append(None)
                else:
                    html += f"<td><strong>{day_pointer}</strong></td>"
                    week_days.append(day_pointer)
                    day_pointer += 1
            html += "</tr>"
            
            for room in Room_typeS:
                html += f"<tr><td class='room'>{room}</td>"
                for d in week_days:
                    if d is None:
                        html += "<td></td>"
                    else:
                        val = availability[room][d - 1]
                        color = "#4caf50" if val > 0 else ("#f44336" if val == 0 else "#ff9800")
                        html += f"<td style='background-color:{color};color:white;'><b>{val}</b></td>"
                html += "</tr>"
        
        html += "</table></div>"
        st.markdown(html, unsafe_allow_html=True)
        
    except Exception as e:
        st.error(f"Error generating calendar: {e}")

# ==============================================
# TAB 2: NEW BOOKING
# ==============================================
with tabs[1]:
    st.subheader("Enter New Booking")
    
    def add_room_entry():
        st.session_state.room_entries.append({"Room_Type": "", "qty": 1, "rate": 0.0})
    
    def remove_room_entry(index):
        st.session_state.room_entries.pop(index)
    
    # Room selection section
    st.markdown("### Room Selection")
    for i, entry in enumerate(st.session_state.room_entries):
        r1, r2, r3, r4 = st.columns([3, 2, 2, 1])
        with r1:
            entry["Room_Type"] = st.selectbox(f"Room Type {i+1}", list(Room_typeS.keys()), 
                                           key=f"Room_Type_{i}")
        with r2:
            entry["qty"] = st.number_input(f"Qty {i+1}", min_value=1, key=f"qty_{i}")
        with r3:
            entry["rate"] = st.number_input(f"Rate {i+1}", min_value=0.0, step=100.0, 
                                          key=f"rate_{i}")
        with r4:
            if st.button("❌", key=f"remove_room_{i}"):
                remove_room_entry(i)
                st.rerun()
    
    if st.button("➕ Add Another Room"):
        add_room_entry()
        st.rerun()
    
    # Advance payment selection section
    st.markdown("### Advance Payment Selection")
    for i, entry in enumerate(st.session_state.advance_entries):
        a1, a2, a3, a4 = st.columns([2, 2, 2, 1])
        with a1:
            entry["advance_date"] = st.date_input(f"Advance Date {i+1}", 
                                                value=entry["advance_date"],
                                                key=f"adv_date_{i}")
        with a2:
            entry["advance_amount"] = st.number_input(f"Advance Amount {i+1}", 
                                                    min_value=0.0, 
                                                    value=entry["advance_amount"],
                                                    key=f"adv_amount_{i}")
        with a3:
            entry["advance_mode"] = st.selectbox(f"Advance Mode {i+1}", 
                                                ["CASH", "CARD", "SBI BANK", "HDFC BANK", "SHALINI"],
                                                key=f"adv_mode_{i}")
        with a4:
            if st.button("❌", key=f"remove_adv_{i}"):
                st.session_state.advance_entries.pop(i)
                st.rerun()
    
    if st.button("➕ Add Another Advance"):
        st.session_state.advance_entries.append({"advance_date": datetime.today().date(), "advance_amount": 0.0, "advance_mode": "CASH"})
        st.rerun()
    
    # Booking details form
    with st.form("new_booking_form"):
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            check_in = st.date_input("Check In", value=datetime.today().date())
            guest_name = st.text_input("Guest Name").upper()
            pax = st.number_input("Pax", min_value=1, value=1)
            status = st.selectbox("Status", ["CONFIRMED", "HOLD", "WAITLIST", "CANCELED"], index=0)
        with col2:
            check_out = st.date_input("Check Out", value=datetime.today().date() + timedelta(days=1))
            nights = (check_out - check_in).days if check_out and check_in else 0
            st.number_input("Nights", value=nights, disabled=True)
            plan = st.selectbox("Meal Plan", ["AP", "CP", "MAP", "EP"])
            agent = st.selectbox("Agent", agent_list)
        with col3:
            contact = st.text_input("Guest Contact").upper()
            company = st.selectbox("Company", company_list)
            pickup_detail = st.text_input("Pickup Details").upper()
            safari_detail = st.text_input("Safari Details").upper()
        with col4:
            confirm_by = st.text_input("Confirmed By").upper()
            remark = st.text_area("Remark").upper()
        
        submit = st.form_submit_button("📥 Submit Booking", type="primary")
        
        if submit:
            if check_out <= check_in:
                st.error("Check Out must be after Check In.")
            elif not guest_name.strip():
                st.error("Guest Name is required.")
            elif not st.session_state.room_entries or not any(entry["Room_Type"] for entry in st.session_state.room_entries):
                st.error("At least one room must be specified.")
            else:
                try:
                    new_id = int(booking_df["Booking_ID"].max()) + 1 if not booking_df.empty else 1
                    
                    total_qty = sum(entry["qty"] for entry in st.session_state.room_entries if entry["Room_Type"])
                    avg_rate = sum(entry["rate"] * entry["qty"] for entry in st.session_state.room_entries if entry["Room_Type"]) / total_qty if total_qty > 0 else 0.0
                    total_advance = sum(entry["advance_amount"] for entry in st.session_state.advance_entries)
                    
                    new_booking = pd.DataFrame({
                        "Booking_ID": [new_id],
                        "check_in": [format_date(check_in)],
                        "check_out": [format_date(check_out)],
                        "Guest_Name": [guest_name],
                        "Night": [nights],
                        "Room_Type": [", ".join(entry["Room_Type"] for entry in st.session_state.room_entries if entry["Room_Type"])],
                        "Qty": [total_qty],
                        "Pax": [pax],
                        "Contact": [contact],
                        "Rate": [avg_rate],
                        "Plan": [plan],
                        "Agent": [agent],
                        "Company": [company],
                        "Advance_Date": [format_date(st.session_state.advance_entries[0]["advance_date"]) if st.session_state.advance_entries else ""],
                        "Advance_amount": [total_advance],
                        "Advance_Mode": [st.session_state.advance_entries[0]["advance_mode"] if st.session_state.advance_entries else ""],
                        "Pickup_Detail": [pickup_detail],
                        "Safari_Detail": [safari_detail],
                        "Confirm_By": [confirm_by],
                        "Remark": [remark],
                        "Status": [status],
                        "Entry_Date": [format_date(datetime.today())],
                        "Entry_Time": [datetime.now().strftime("%H:%M:%S")],
                        "Entry_By": ["ADMIN"]  # Replace with actual user if available
                    })
                    
                    booking_df = pd.concat([booking_df, new_booking], ignore_index=True)
                    
                    new_rooms = pd.DataFrame([
                        {
                            "Booking_ID": new_id,
                            "check_in": format_date(check_in),
                            "check_out": format_date(check_out),
                            "Guest_Name": guest_name,
                            "Room_Type": entry["Room_Type"],
                            "Qty": entry["qty"],
                            "Rate": entry["rate"],
                            "Check_in": format_date(check_in),
                            "Check_out": format_date(check_out)
                        }
                        for entry in st.session_state.room_entries if entry["Room_Type"]
                    ])
                    rooms_df = pd.concat([rooms_df, new_rooms], ignore_index=True)
                    
                    new_advances = pd.DataFrame([
                        {
                            "Booking_ID": new_id,
                            "check_in": format_date(check_in),
                            "check_out": format_date(check_out),
                            "Guest_Name": guest_name,
                            "Advance_Date": format_date(entry["advance_date"]),
                            "Advance_Amount": entry["advance_amount"],
                            "Advance_Mode": entry["advance_mode"]
                        }
                        for entry in st.session_state.advance_entries
                    ])
                    advances_df = pd.concat([advances_df, new_advances], ignore_index=True)
                    
                    if write_all(booking_df, rooms_df, advances_df):
                        st.success(f"Booking created successfully! ID: {new_id}")
                        st.session_state.room_entries = [{"Room_Type": "", "qty": 1, "rate": 0.0}]
                        st.session_state.advance_entries = [{"advance_date": datetime.today().date(), "advance_amount": 0.0, "advance_mode": "CASH"}]
                        st.rerun()
                except Exception as e:
                    st.error(f"Error creating booking: {e}")

# ==============================================
# TAB 3: MANAGE ALL BOOKING (Corrected)
# ==============================================

with tabs[2]:
    st.subheader("Manage All Bookings")
    
    if "selected_booking_id" not in st.session_state:
        st.session_state.selected_booking_id = None
    if "edit_auth" not in st.session_state:
        st.session_state.edit_auth = False
    if "edit_room_entries" not in st.session_state:
        st.session_state.edit_room_entries = None
    if "edit_advance_entries" not in st.session_state:
        st.session_state.edit_advance_entries = None
    
    # Search and filter controls
    search_col1, search_col2 = st.columns(2)
    with search_col1:
        search_term = st.text_input("Search by Guest Name or Booking ID").upper()
    with search_col2:
        search_status = st.selectbox("Filter by Status", ["ALL"] + ["CONFIRMED", "HOLD", "WAITLIST", "CANCELED"], index=0)
    
    # Filter bookings from current date onwards
    current_date = datetime.today().date()
    filtered_bookings = booking_df.copy()
    filtered_bookings['check_in_date'] = filtered_bookings['check_in'].apply(parse_date)
    filtered_bookings = filtered_bookings[filtered_bookings['check_in_date'] >= current_date]
    
    # Apply search and status filters
    if search_term:
        filtered_bookings = filtered_bookings[
            (filtered_bookings["Guest_Name"].str.upper().str.contains(search_term, na=False)) |
            (filtered_bookings["Booking_ID"].astype(str).str.contains(search_term, na=False))
        ]
    if search_status != "ALL":
        filtered_bookings = filtered_bookings[filtered_bookings["Status"] == search_status]
    
    # Prepare display DataFrame
    display_df = filtered_bookings[["Booking_ID", "check_in", "check_out", "Guest_Name", "Status", "Agent", "Company"]].copy()
    
    # Add Room_Type, Qty, and Advance_amount
    display_df["Room_Type"] = ""
    display_df["Qty"] = 0
    display_df["Advance_amount"] = 0.0
    
    for idx, row in display_df.iterrows():
        booking_id = row["Booking_ID"]
        # Aggregate Room_Type and Qty from rooms_df
        booking_rooms = rooms_df[rooms_df["Booking_ID"] == booking_id]
        if not booking_rooms.empty:
            display_df.at[idx, "Room_Type"] = ", ".join(booking_rooms["Room_Type"].astype(str))
            display_df.at[idx, "Qty"] = booking_rooms["Qty"].sum()
        # Aggregate Advance_amount from advances_df
        booking_advances = advances_df[advances_df["Booking_ID"] == booking_id]
        if not booking_advances.empty:
            display_df.at[idx, "Advance_amount"] = booking_advances["Advance_Amount"].sum()
    
    # Display the table
    if not filtered_bookings.empty:
        st.markdown("### All Bookings")
        st.dataframe(
            display_df[["Booking_ID", "check_in", "check_out", "Guest_Name", "Room_Type", "Qty", "Advance_amount", "Status", "Agent", "Company"]],
            hide_index=True,
            use_container_width=True
        )
        
        # Select booking for viewing/editing
        selected_id = st.selectbox(
            "Select Booking to View/Edit",
            options=filtered_bookings["Booking_ID"],
            format_func=lambda x: f"ID {x}: {filtered_bookings[filtered_bookings['Booking_ID'] == x]['Guest_Name'].iloc[0]} - {filtered_bookings[filtered_bookings['Booking_ID'] == x]['check_in'].iloc[0]} to {filtered_bookings[filtered_bookings['Booking_ID'] == x]['check_out'].iloc[0]}",
            key="select_booking"
        )
        if selected_id != st.session_state.selected_booking_id:
            st.session_state.selected_booking_id = selected_id
            st.session_state.edit_auth = False
            st.session_state.edit_room_entries = None
            st.session_state.edit_advance_entries = None
            st.rerun()
    else:
        st.info("No bookings found. Please create a new booking or adjust the search criteria.")
        st.session_state.selected_booking_id = None
    
    # Display and edit selected booking
    if st.session_state.selected_booking_id is not None:
        selected_booking_id = st.session_state.selected_booking_id
        selected_booking = booking_df[booking_df["Booking_ID"] == selected_booking_id].iloc[0]
        selected_rooms = rooms_df[rooms_df["Booking_ID"] == selected_booking_id]
        selected_advances = advances_df[advances_df["Booking_ID"] == selected_booking_id]
        
        if not st.session_state.edit_auth:
            auth_col1, auth_col2 = st.columns([3, 1])
            with auth_col1:
                st.markdown(f"### Selected Booking ID: {selected_booking_id}")
            with auth_col2:
                password = st.text_input("Password to Edit", type="password", key="edit_pass")
                if st.button("✏️ Edit Booking"):
                    if password == PASSWORD:
                        st.session_state.edit_auth = True
                        st.session_state.edit_room_entries = [
                            {"Room_Type": row["Room_Type"], "qty": row["Qty"], "rate": row["Rate"]}
                            for _, row in selected_rooms.iterrows()
                        ] or [{"Room_Type": "", "qty": 1, "rate": 0.0}]
                        st.session_state.edit_advance_entries = [
                            {"advance_date": row["Advance_Date"], "advance_amount": row["Advance_Amount"], "advance_mode": row["Advance_Mode"]}
                            for _, row in selected_advances.iterrows()
                        ] or [{"advance_date": datetime.today().date(), "advance_amount": 0.0, "advance_mode": "CASH"}]
                        st.rerun()
                    else:
                        st.error("Incorrect password")

            # Display read-only view
            st.markdown("### Booking Details (View Mode)")
            col1, col2, col3, col4 = st.columns(4)
            with col1:
                st.text_input("Check In", selected_booking["check_in"], disabled=True)
                st.text_input("Guest Name", selected_booking["Guest_Name"], disabled=True)
                st.text_input("Pax", str(selected_booking.get("Pax", "")), disabled=True)
                st.text_input("Status", selected_booking["Status"], disabled=True)
            with col2:
                st.text_input("Check Out", selected_booking["check_out"], disabled=True)
                st.text_input("Nights", str(selected_booking.get("Night", "")), disabled=True)
                st.text_input("Meal Plan", selected_booking["Plan"], disabled=True)
                st.text_input("Agent", selected_booking["Agent"], disabled=True)
            with col3:
                st.text_input("Guest Contact", selected_booking["Contact"], disabled=True)
                st.text_input("Company", selected_booking["Company"], disabled=True)
                st.text_input("Pickup Details", selected_booking.get("Pickup_Detail", ""), disabled=True)
                st.text_input("Safari Details", selected_booking.get("Safari_Detail", ""), disabled=True)
            with col4:
                st.text_input("Confirmed By", selected_booking.get("Confirm_By", ""), disabled=True)
                st.text_area("Remark", selected_booking.get("Remark", ""), disabled=True)

            st.markdown("### Room Details")
            if not selected_rooms.empty:
                st.dataframe(selected_rooms[["Room_Type", "Qty", "Rate"]], hide_index=True)
            else:
                st.info("No rooms assigned.")

            st.markdown("### Advance Payments")
            if not selected_advances.empty:
                st.dataframe(selected_advances[["Advance_Date", "Advance_Amount", "Advance_Mode"]], hide_index=True)
            else:
                st.info("No advance payments recorded.")

        # Edit mode
        else:
            st.markdown("### ✏️ Edit Booking")
            if st.button("🔒 Lock Editing", key="lock_mb_edit"):
                st.session_state.edit_auth = False
                st.session_state.edit_room_entries = None
                st.session_state.edit_advance_entries = None
                st.rerun()

            # Room selection section
            st.markdown("### Room Selection")
            for i, entry in enumerate(st.session_state.edit_room_entries):
                r1, r2, r3, r4 = st.columns([3, 2, 2, 1])
                with r1:
                    entry["Room_Type"] = st.selectbox(f"Room Type {i+1}", list(Room_typeS.keys()), 
                                                      index=list(Room_typeS.keys()).index(entry["Room_Type"]) if entry["Room_Type"] in Room_typeS else 0,
                                                      key=f"edit_room_type_{i}")
                with r2:
                    entry["qty"] = st.number_input(f"Qty {i+1}", min_value=1, value=entry["qty"], key=f"edit_qty_{i}")
                with r3:
                    entry["rate"] = st.number_input(f"Rate {i+1}", min_value=0.0, step=100.0, value=entry["rate"], key=f"edit_rate_{i}")
                with r4:
                    if st.button("❌", key=f"edit_remove_room_{i}"):
                        st.session_state.edit_room_entries.pop(i)
                        st.rerun()
            
            if st.button("➕ Add Another Room", key="edit_add_room"):
                st.session_state.edit_room_entries.append({"Room_Type": "", "qty": 1, "rate": 0.0})
                st.rerun()

            # Advance payment selection section
            st.markdown("### Advance Payment Selection")
            for i, entry in enumerate(st.session_state.edit_advance_entries):
                a1, a2, a3, a4 = st.columns([2, 2, 2, 1])
                with a1:
                    entry["advance_date"] = st.date_input(f"Advance Date {i+1}", 
                                                          value=parse_date(entry["advance_date"]) or datetime.today().date(),
                                                          key=f"edit_adv_date_{i}")
                with a2:
                    entry["advance_amount"] = st.number_input(f"Advance Amount {i+1}", 
                                                              min_value=0.0, 
                                                              value=entry["advance_amount"],
                                                              key=f"edit_adv_amount_{i}")
                with a3:
                    entry["advance_mode"] = st.selectbox(f"Advance Mode {i+1}", 
                                                         ["CASH", "CARD", "SBI BANK", "HDFC BANK", "SHALINI"],
                                                         index=["CASH", "CARD", "SBI BANK", "HDFC BANK", "SHALINI"].index(entry["advance_mode"]) if entry["advance_mode"] in ["CASH", "CARD", "SBI BANK", "HDFC BANK", "SHALINI"] else 0,
                                                         key=f"edit_adv_mode_{i}")
                with a4:
                    if st.button("❌", key=f"edit_remove_adv_{i}"):
                        st.session_state.edit_advance_entries.pop(i)
                        st.rerun()
            
            if st.button("➕ Add Another Advance", key="edit_add_advance"):
                st.session_state.edit_advance_entries.append({"advance_date": datetime.today().date(), "advance_amount": 0.0, "advance_mode": "CASH"})
                st.rerun()

            # Booking details form
            with st.form("mb_edit_form"):
                col1, col2, col3, col4 = st.columns(4)
                with col1:
                    check_in = st.date_input(
                        "Check In",
                        value=parse_date(selected_booking["check_in"]) or datetime.today().date()
                    )
                    guest_name = st.text_input("Guest Name", selected_booking["Guest_Name"]).upper()
                    pax = st.number_input(
                        "Pax",
                        min_value=1,
                        value=int(selected_booking.get("Pax", 1)) if pd.notna(selected_booking.get("Pax")) else 1
                    )
                    status = st.selectbox(
                        "Status",
                        ["CONFIRMED", "HOLD", "WAITLIST", "CANCELED"],
                        index=["CONFIRMED", "HOLD", "WAITLIST", "CANCELED"].index(selected_booking["Status"]) if selected_booking["Status"] in ["CONFIRMED", "HOLD", "WAITLIST", "CANCELED"] else 0
                    )
                with col2:
                    check_out = st.date_input(
                        "Check Out",
                        value=parse_date(selected_booking["check_out"]) or datetime.today().date()
                    )
                    nights = (check_out - check_in).days if check_out and check_in else 0
                    st.number_input("Nights", value=nights, disabled=True)
                    plan = st.selectbox(
                        "Meal Plan",
                        ["AP", "CP", "MAP", "EP"],
                        index=["AP", "CP", "MAP", "EP"].index(selected_booking["Plan"]) if selected_booking["Plan"] in ["AP", "CP", "MAP", "EP"] else 0
                    )
                    agent = st.selectbox(
                        "Agent",
                        agent_list,
                        index=agent_list.index(selected_booking["Agent"]) if selected_booking["Agent"] in agent_list else 0
                    )
                with col3:
                    contact = st.text_input("Guest Contact", selected_booking["Contact"]).upper()
                    company = st.selectbox(
                        "Company",
                        company_list,
                        index=company_list.index(selected_booking["Company"]) if selected_booking["Company"] in company_list else 0
                    )
                    pickup_detail = st.text_input("Pickup Details", selected_booking.get("Pickup_Detail", "")).upper()
                    safari_detail = st.text_input("Safari Details", selected_booking.get("Safari_Detail", "")).upper()
                with col4:
                    confirm_by = st.text_input("Confirmed By", selected_booking.get("Confirm_By", "")).upper()
                    remark = st.text_area("Remark", selected_booking.get("Remark", "")).upper()

                save_btn = st.form_submit_button("💾 Save Changes", type="primary")
                if save_btn:
                    if check_out <= check_in:
                        st.error("Check Out must be after Check In.")
                    elif not guest_name.strip():
                        st.error("Guest Name is required.")
                    elif not st.session_state.edit_room_entries or not any(entry["Room_Type"] for entry in st.session_state.edit_room_entries):
                        st.error("At least one room must be specified.")
                    else:
                        try:
                            # Update booking_df
                            total_qty = sum(entry["qty"] for entry in st.session_state.edit_room_entries if entry["Room_Type"])
                            avg_rate = sum(entry["rate"] * entry["qty"] for entry in st.session_state.edit_room_entries if entry["Room_Type"]) / total_qty if total_qty > 0 else 0.0
                            total_advance = sum(entry["advance_amount"] for entry in st.session_state.edit_advance_entries)
                            
                            booking_df.loc[booking_df["Booking_ID"] == selected_booking_id, [
                                "check_in", "check_out", "Guest_Name", "Night", "Pax", 
                                "Contact", "Rate", "Plan", "Agent", "Company", "Pickup_Detail", 
                                "Safari_Detail", "Confirm_By", "Remark", "Status", "Room_Type", 
                                "Qty", "Advance_Date", "Advance_amount", "Advance_Mode"
                            ]] = [
                                format_date(check_in), format_date(check_out), guest_name, 
                                nights, pax, contact, avg_rate, plan, agent, company, 
                                pickup_detail, safari_detail, confirm_by, remark, status,
                                ", ".join(entry["Room_Type"] for entry in st.session_state.edit_room_entries if entry["Room_Type"]),
                                total_qty,
                                format_date(st.session_state.edit_advance_entries[0]["advance_date"]) if st.session_state.edit_advance_entries else "",
                                total_advance,
                                st.session_state.edit_advance_entries[0]["advance_mode"] if st.session_state.edit_advance_entries else ""
                            ]

                            # Update rooms_df
                            rooms_df = rooms_df[rooms_df["Booking_ID"] != selected_booking_id]
                            new_rooms = pd.DataFrame([
                                {
                                    "Booking_ID": selected_booking_id,
                                    "check_in": format_date(check_in),
                                    "check_out": format_date(check_out),
                                    "Guest_Name": guest_name,
                                    "Room_Type": entry["Room_Type"],
                                    "Qty": entry["qty"],
                                    "Rate": entry["rate"],
                                    "Check_in": format_date(check_in),
                                    "Check_out": format_date(check_out)
                                }
                                for entry in st.session_state.edit_room_entries if entry["Room_Type"]
                            ])
                            rooms_df = pd.concat([rooms_df, new_rooms], ignore_index=True)

                            # Update advances_df
                            advances_df = advances_df[advances_df["Booking_ID"] != selected_booking_id]
                            new_advances = pd.DataFrame([
                                {
                                    "Booking_ID": selected_booking_id,
                                    "check_in": format_date(check_in),
                                    "check_out": format_date(check_out),
                                    "Guest_Name": guest_name,
                                    "Advance_Date": format_date(entry["advance_date"]),
                                    "Advance_Amount": entry["advance_amount"],
                                    "Advance_Mode": entry["advance_mode"]
                                }
                                for entry in st.session_state.edit_advance_entries
                            ])
                            advances_df = pd.concat([advances_df, new_advances], ignore_index=True)

                            # Save all data
                            if write_all(booking_df, rooms_df, advances_df):
                                st.success("Booking updated successfully!")
                                st.session_state.edit_auth = False
                                st.session_state.selected_booking_id = None
                                st.session_state.edit_room_entries = None
                                st.session_state.edit_advance_entries = None
                                st.rerun()
                        except Exception as e:
                            st.error(f"Error saving updates: {e}")