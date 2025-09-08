import streamlit as st
import pandas as pd
from datetime import datetime, timedelta
import os
import openpyxl
from openpyxl.utils.exceptions import IllegalCharacterError
import uuid

# ==============================================
# CONSTANTS AND CONFIGURATION
# ==============================================
BASE_DIR = r"C:\Users\vipul\OneDrive\Desktop\NHR"
DATE_FORMAT = "%d-%b-%y"  # dd-mmm-yy format

ROOM_TYPES = {
    "Deluxe Room": ["105", "106", "107", "108", "109", "110", "115", "116", "121", "122", "123", "124", "125"],
    "Superior Room": ["113", "114", "119", "120"],
    "Family Suits": ["101", "102", "103", "104", "111", "112", "117", "118"]
}

# Configure Streamlit page layout
st.set_page_config(page_title="Nature Heritage Resort Dashboard", layout="wide")

# Some light styling
st.markdown(
    """
    <style>
    .block-container { padding-top: 1rem; padding-bottom: 1rem; max-width: 95%; }
    .card { background-color: #ffffff; border-radius: 12px; padding: 20px; margin-bottom: 20px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.08); }
    .form-label { color: #1b5e20; font-weight: 600; margin-bottom: 8px; display:block; }
    .invoice-table { width:100%; border-collapse: collapse; margin-top: 12px; }
    .invoice-table th, .invoice-table td { border: 1px solid #4caf50; padding: 8px; text-align: left; }
    .invoice-table th { background-color: #f1f8e9; color: #1b5e20; }
    </style>
    """,
    unsafe_allow_html=True,
)

# Helper function to parse dates safely
def parse_date(date_str):
    try:
        if isinstance(date_str, str) and date_str.strip():
            return datetime.strptime(date_str, DATE_FORMAT).date()
        return None
    except (ValueError, TypeError):
        return None

# Load data from CSV and Excel files
def load_data():
    def safe_read_csv(filename, columns):
        path = os.path.join(BASE_DIR, filename)
        try:
            df = pd.read_csv(path)
            print(f"Debug: Loaded {filename}")
            return df
        except FileNotFoundError:
            st.warning(f"{filename} not found. Creating empty DataFrame.")
            return pd.DataFrame(columns=columns)
        except Exception as e:
            st.error(f"Failed to load {filename}: {str(e)}")
            return pd.DataFrame(columns=columns)

    booking_data = safe_read_csv(
        "Booking_data.csv",
        [
            "Booking_ID", "check_in", "check_out", "Guest_Name", "Night", "Room_Type",
            "Qty", "Pax", "Contact", "Rate", "Plan", "Agent", "Company",
            "Advance_Date", "Advance_amount", "Advance_Mode", "Status",
            "Entry_Date", "Entry_Time", "Entry_By"
        ],
    )

    booking_rooms = safe_read_csv(
        "Booking_Rooms.csv",
        ["Booking_ID", "check_in", "check_out", "Guest_Name", "Room_Type", "Qty", "Rate"],
    )

    booking_advances = safe_read_csv(
        "Booking_Advances.csv",
        ["Booking_ID", "check_in", "check_out", "Guest_Name", "Advance_Date", "Advance_Amount", "Advance_Mode"],
    )

    manage_payment = safe_read_csv(
        "Manage_Payment.csv",
        ["Id", "check_in", "check_out", "Guest_name", "Amount", "Amount_date", "Amount_mode", "Agent", "Company"],
    )

    manage_safari = safe_read_csv(
        "Manage_Safari.csv",
        ["Id", "check_in", "check_out", "Guest_name", "Safari_detail", "Safari_date", "Safari_shift", "Rate", "Qty"],
    )

    manage_guest = safe_read_csv(
        "Manage_Guest.csv",
        [
            "Id", "check_in", "check_out", "Guest_name", "ID_Type", "ID_Number",
            "Agent", "Company", "Pax", "Address", "City", "Country", "Contact",
            "GSTIN", "Checkout_Status", "Booking_ID"
        ],
    )

    manage_room = safe_read_csv(
        "Manage_Room.csv",
        ["id", "check_in", "check_out", "Guest_name", "Room_Type", "Room_no", "Rate", "Qty"],
    )

    manage_other = safe_read_csv(
        "Manage_Other.csv",
        ["Id", "check_in", "check_out", "Guest_name", "Service_type", "Rate", "Qty"],
    )

    manage_fb = safe_read_csv(
        "Manage_FB.csv",
        ["Id", "Date", "Room_Number", "Guest_Name", "Menu_Item", "Quantity", "Rate", "Total"],
    )

    try:
        menu_path = os.path.join(BASE_DIR, "Menu Item.xlsx")
        menu_data = pd.read_excel(menu_path, sheet_name="Sheet1")
        print("Debug: Loaded Menu Item.xlsx")
    except FileNotFoundError:
        st.warning("Menu Item.xlsx not found. Creating empty menu DataFrame.")
        menu_data = pd.DataFrame(columns=["Item Name", "Sell Rate"])
    except Exception as e:
        st.error(f"Failed to load Menu Item.xlsx: {e}")
        menu_data = pd.DataFrame(columns=["Item Name", "Sell Rate"])

    try:
        dd_path = os.path.join(BASE_DIR, "dropdown_data.xlsx")
        agents_data = pd.read_excel(dd_path, sheet_name="Agents")
        companies_data = pd.read_excel(dd_path, sheet_name="Companies")
        print("Debug: Loaded dropdown_data.xlsx")
    except FileNotFoundError:
        st.warning("dropdown_data.xlsx not found. Creating empty dropdown DataFrames.")
        agents_data = pd.DataFrame(columns=["Agent_Name"])
        companies_data = pd.DataFrame(columns=["Company_Name"])
    except Exception as e:
        st.error(f"Failed to load dropdown_data.xlsx: {e}")
        agents_data = pd.DataFrame(columns=["Agent_Name"])
        companies_data = pd.DataFrame(columns=["Company_Name"])

    # Standardize common column names if necessary
    if "Room_type" in booking_data.columns:
        booking_data.rename(columns={"Room_type": "Room_Type"}, inplace=True)
    if "Room_type" in booking_rooms.columns:
        booking_rooms.rename(columns={"Room_type": "Room_Type"}, inplace=True)
    if "Room_type" in manage_room.columns:
        manage_room.rename(columns={"Room_type": "Room_Type"}, inplace=True)
    if "booking_id" in booking_data.columns:
        booking_data.rename(columns={"booking_id": "Booking_ID"}, inplace=True)
    if "booking_id" in manage_guest.columns:
        manage_guest.rename(columns={"booking_id": "Booking_ID"}, inplace=True)

    return (
        booking_data, booking_rooms, booking_advances, manage_payment, manage_safari,
        manage_guest, manage_room, manage_other, manage_fb, menu_data, agents_data, companies_data
    )


# Save data to CSV and Excel files
def save_data(
    manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
    booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
):
    def safe_save_csv(df, filename):
        try:
            df.to_csv(os.path.join(BASE_DIR, filename), index=False)
            print(f"Debug: Saved {filename}")
        except PermissionError:
            st.error(f"Cannot write to {filename}. Ensure the file is not open and OneDrive sync is paused.")
        except Exception as e:
            st.error(f"Failed to save {filename}: {e}")

    safe_save_csv(manage_guest, "Manage_Guest.csv")
    safe_save_csv(manage_room, "Manage_Room.csv")
    safe_save_csv(manage_other, "Manage_Other.csv")
    safe_save_csv(manage_safari, "Manage_Safari.csv")
    safe_save_csv(manage_payment, "Manage_Payment.csv")
    safe_save_csv(manage_fb, "Manage_FB.csv")
    safe_save_csv(booking_data, "Booking_data.csv")
    safe_save_csv(booking_rooms, "Booking_Rooms.csv")
    safe_save_csv(booking_advances, "Booking_Advances.csv")

    try:
        with pd.ExcelWriter(os.path.join(BASE_DIR, "Menu Item.xlsx"), engine="openpyxl", mode="w") as writer:
            menu_data.to_excel(writer, sheet_name="Sheet1", index=False)
        print("Debug: Saved Menu Item.xlsx")
    except Exception as e:
        st.error(f"Cannot write to Menu Item.xlsx: {e}")

    try:
        with pd.ExcelWriter(os.path.join(BASE_DIR, "dropdown_data.xlsx"), engine="openpyxl", mode="w") as writer:
            agents_data.to_excel(writer, sheet_name="Agents", index=False)
            companies_data.to_excel(writer, sheet_name="Companies", index=False)
        print("Debug: Saved dropdown_data.xlsx")
    except Exception as e:
        st.error(f"Cannot write to dropdown_data.xlsx: {e}")


# Initialize session state
if "fb_orders" not in st.session_state:
    st.session_state.fb_orders = []
if "other_services" not in st.session_state:
    st.session_state.other_services = []
if "safari_bookings" not in st.session_state:
    st.session_state.safari_bookings = []


def main():
    st.title("🌿 Nature Heritage Resort - Bandhavgarh Management Dashboard")

    try:
        (
            booking_data, booking_rooms, booking_advances, manage_payment, manage_safari,
            manage_guest, manage_room, manage_other, manage_fb, menu_data, agents_data, companies_data
        ) = load_data()
    except Exception as e:
        st.error(f"Failed to load data: {str(e)}. Ensure all CSV/Excel files are accessible and OneDrive sync is paused.")
        return

    st.success("✅ Data loaded successfully!")

    # Tabs
    tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8, tab9, tab10, tab11 = st.tabs(
        [
            "Check-in", "Check-out", "Today's Expected Check-in",
            "Room Status", "F&B Ordering", "Other Services", "Safari Management",
            "Payment", "Invoice", "Report", "Manage Agents & Companies"
        ]
    )

    # ---------------------------
    # TAB 1: CHECK-IN
    # ---------------------------
    with tab1:
        st.header("Check-in")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            checkin_type = st.radio("Select Check-in Type", ["Already Booked", "Walk-in Guest"], horizontal=True)

            # Ensure agents & companies lists exist
            agent_list = agents_data["Agent_Name"].tolist() if "Agent_Name" in agents_data.columns else []
            company_list = companies_data["Company_Name"].tolist() if "Company_Name" in companies_data.columns else []

            if checkin_type == "Already Booked":
                st.subheader("Check-in Already Booked Guest")
                # handle missing columns gracefully
                if "Booking_ID" not in manage_guest.columns:
                    pending_bookings = booking_data[booking_data.get("Status", "") == "CONFIRMED"]
                else:
                    checked_in_booking_ids = manage_guest[manage_guest.get("Checkout_Status", "") == "Checked In"]["Booking_ID"].dropna().unique().tolist()
                    pending_bookings = booking_data[
                        (booking_data.get("Status", "") == "CONFIRMED") &
                        (~booking_data["Booking_ID"].isin(checked_in_booking_ids))
                    ]

                if pending_bookings.empty:
                    st.info("No pending bookings available.")
                else:
                    booking_options = pending_bookings.apply(
                        lambda x: f"ID: {x['Booking_ID']} | Guest: {x.get('Guest_Name','')} | Check-in: {x.get('check_in','')}",
                        axis=1
                    ).tolist()
                    selected_booking = st.selectbox("Select Booking", booking_options)
                    if selected_booking:
                        try:
                            booking_id = int(selected_booking.split(" | ")[0].replace("ID: ", ""))
                        except Exception:
                            st.error("Failed to parse selected booking. Please check booking data.")
                            booking_id = None

                        if booking_id is not None:
                            booking = pending_bookings[pending_bookings["Booking_ID"] == booking_id].iloc[0]
                            guest_info = (
                                manage_guest[manage_guest["Booking_ID"] == booking_id].iloc[0]
                                if (("Booking_ID" in manage_guest.columns) and (booking_id in manage_guest["Booking_ID"].values))
                                else {}
                            )

                            with st.form("checkin_booked_form"):
                                col1, col2 = st.columns(2)
                                with col1:
                                    st.markdown('<div class="form-label">Main Guest Name</div>', unsafe_allow_html=True)
                                    guest_name = st.text_input("Main Guest Name", value=booking.get("Guest_Name", ""), disabled=True)
                                    st.markdown('<div class="form-label">Contact</div>', unsafe_allow_html=True)
                                    contact = st.text_input("Contact", value=booking.get("Contact", ""))
                                    st.markdown('<div class="form-label">Room Type</div>', unsafe_allow_html=True)
                                    room_type_default = booking.get("Room_Type", list(ROOM_TYPES.keys())[0] if ROOM_TYPES else "")
                                    room_type = st.selectbox("Room Type", list(ROOM_TYPES.keys()), index=list(ROOM_TYPES.keys()).index(room_type_default) if room_type_default in list(ROOM_TYPES.keys()) else 0)
                                    occupied_rooms = manage_room[manage_room["check_out"].apply(parse_date) > datetime.now().date()]["Room_no"].unique().tolist() if not manage_room.empty else []
                                    available_rooms = [room for room in ROOM_TYPES[room_type] if room not in occupied_rooms]
                                    st.markdown('<div class="form-label">Room Numbers</div>', unsafe_allow_html=True)
                                    room_numbers = st.multiselect("Select Room Numbers", available_rooms if available_rooms else ["No available rooms"], default=[])
                                    st.markdown('<div class="form-label">Check-in Date</div>', unsafe_allow_html=True)
                                    try:
                                        check_in_date = st.date_input("Check-in Date", value=parse_date(booking.get("check_in", "")) or datetime.now().date())
                                    except Exception:
                                        check_in_date = st.date_input("Check-in Date", value=datetime.now().date())
                                    st.markdown('<div class="form-label">Check-out Date</div>', unsafe_allow_html=True)
                                    try:
                                        check_out_date = st.date_input("Check-out Date", value=parse_date(booking.get("check_out", "")) or (datetime.now().date() + timedelta(days=1)))
                                    except Exception:
                                        check_out_date = st.date_input("Check-out Date", value=(datetime.now().date() + timedelta(days=1)))
                                    st.markdown('<div class="form-label">ID Type</div>', unsafe_allow_html=True)
                                    id_type = st.text_input("ID Type", value=guest_info.get("ID_Type", "") if isinstance(guest_info, dict) else guest_info.get("ID_Type", "") if not isinstance(guest_info, dict) else "")
                                    st.markdown('<div class="form-label">ID Number</div>', unsafe_allow_html=True)
                                    id_number = st.text_input("ID Number", value=guest_info.get("ID_Number", "") if isinstance(guest_info, dict) else guest_info.get("ID_Number", "") if not isinstance(guest_info, dict) else "")
                                with col2:
                                    st.markdown('<div class="form-label">Number of Guests (Pax)</div>', unsafe_allow_html=True)
                                    pax = st.number_input("Number of Guests (Pax)", min_value=1, value=int(booking.get("Pax", 1)))
                                    st.markdown('<div class="form-label">Rate</div>', unsafe_allow_html=True)
                                    rate = st.number_input("Rate", min_value=0.0, value=float(booking.get("Rate", 0.0)))
                                    st.markdown('<div class="form-label">Plan</div>', unsafe_allow_html=True)
                                    plan_list = ["AP", "CP", "EP", "MAP"]
                                    plan_default = booking.get("Plan", plan_list[0] if plan_list else "AP")
                                    plan = st.selectbox("Plan", plan_list, index=plan_list.index(plan_default) if plan_default in plan_list else 0)
                                    st.markdown('<div class="form-label">Agent</div>', unsafe_allow_html=True)
                                    agent = st.selectbox("Agent", agent_list if agent_list else ["None"], index=agent_list.index(booking.get("Agent")) if booking.get("Agent") in agent_list else 0)
                                    st.markdown('<div class="form-label">Company</div>', unsafe_allow_html=True)
                                    company = st.selectbox("Company", company_list if company_list else ["None"], index=company_list.index(booking.get("Company")) if booking.get("Company") in company_list else 0)
                                    st.markdown('<div class="form-label">Advance Amount</div>', unsafe_allow_html=True)
                                    try:
                                        advance_amount = st.number_input("Advance Amount", min_value=0.0, value=float(booking.get("Advance_amount", 0.0)))
                                    except Exception:
                                        advance_amount = st.number_input("Advance Amount", min_value=0.0, value=0.0)
                                    st.markdown('<div class="form-label">Advance Mode</div>', unsafe_allow_html=True)
                                    advance_modes = ["CASH", "CARD", "UPI", "BANK TRANSFER"]
                                    admode_default = booking.get("Advance_Mode", advance_modes[0])
                                    advance_mode = st.selectbox("Advance Mode", advance_modes, index=advance_modes.index(admode_default) if admode_default in advance_modes else 0)
                                    st.markdown('<div class="form-label">Address</div>', unsafe_allow_html=True)
                                    address = st.text_input("Address", value=guest_info.get("Address", "") if isinstance(guest_info, dict) else "")
                                    st.markdown('<div class="form-label">City</div>', unsafe_allow_html=True)
                                    city = st.text_input("City", value=guest_info.get("City", "") if isinstance(guest_info, dict) else "")
                                    st.markdown('<div class="form-label">Country</div>', unsafe_allow_html=True)
                                    country = st.text_input("Country", value=guest_info.get("Country", "") if isinstance(guest_info, dict) else "")
                                    st.markdown('<div class="form-label">GSTIN</div>', unsafe_allow_html=True)
                                    gstin = st.text_input("GSTIN", value=guest_info.get("GSTIN", "") if isinstance(guest_info, dict) else "")

                                additional_guests = []
                                with st.expander("Add Additional Guests (Group Check-in)"):
                                    for i in range(max(0, pax - 1)):
                                        st.subheader(f"Additional Guest {i+1}")
                                        add_guest_name = st.text_input(f"Guest Name {i+1}")
                                        add_id_type = st.text_input(f"ID Type {i+1}")
                                        add_id_number = st.text_input(f"ID Number {i+1}")
                                        add_address = st.text_input(f"Address {i+1}")
                                        add_city = st.text_input(f"City {i+1}")
                                        add_country = st.text_input(f"Country {i+1}")
                                        add_contact = st.text_input(f"Contact {i+1}")
                                        add_gstin = st.text_input(f"GSTIN {i+1}")
                                        additional_guests.append({
                                            "Guest_name": add_guest_name,
                                            "ID_Type": add_id_type,
                                            "ID_Number": add_id_number,
                                            "Address": add_address,
                                            "City": add_city,
                                            "Country": add_country,
                                            "Contact": add_contact,
                                            "GSTIN": add_gstin
                                        })

                                submit_checkin = st.form_submit_button("Check-in Guest")
                                if submit_checkin:
                                    if not room_numbers or "No available rooms" in room_numbers:
                                        st.error("Please select at least one available room.")
                                    elif check_out_date <= check_in_date:
                                        st.error("Check-out Date must be after Check-in Date.")
                                    else:
                                        # Update booking_data with new values
                                        try:
                                            booking_data.loc[booking_data["Booking_ID"] == booking_id, [
                                                "check_in", "check_out", "Night", "Pax", "Contact", "Rate",
                                                "Plan", "Agent", "Company", "Advance_Date", "Advance_amount", "Advance_Mode"
                                            ]] = [
                                                check_in_date.strftime(DATE_FORMAT).upper(),
                                                check_out_date.strftime(DATE_FORMAT).upper(),
                                                (check_out_date - check_in_date).days,
                                                pax, contact, rate, plan, agent, company,
                                                check_in_date.strftime(DATE_FORMAT).upper() if advance_amount > 0 else "",
                                                advance_amount,
                                                advance_mode if advance_amount > 0 else ""
                                            ]
                                        except Exception as e:
                                            st.warning(f"Failed to update booking_data: {e}")

                                        # Add booking_rooms entries and manage_room entries
                                        for room_no in room_numbers:
                                            new_room = {
                                                "Booking_ID": booking_id,
                                                "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                                "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                                "Guest_Name": guest_name,
                                                "Room_Type": room_type,
                                                "Qty": 1,
                                                "Rate": rate
                                            }
                                            booking_rooms = pd.concat([booking_rooms, pd.DataFrame([new_room])], ignore_index=True)

                                            new_manage_room = {
                                                "id": int(manage_room["id"].max()) + 1 if (not manage_room.empty and "id" in manage_room.columns) else 1,
                                                "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                                "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                                "Guest_name": guest_name,
                                                "Room_Type": room_type,
                                                "Room_no": room_no,
                                                "Rate": rate,
                                                "Qty": 1
                                            }
                                            manage_room = pd.concat([manage_room, pd.DataFrame([new_manage_room])], ignore_index=True)

                                        # Add or update manage_guest
                                        new_guest = {
                                            "Id": booking_id,
                                            "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                            "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                            "Guest_name": guest_name,
                                            "ID_Type": id_type,
                                            "ID_Number": id_number,
                                            "Agent": agent,
                                            "Company": company,
                                            "Pax": pax,
                                            "Address": address,
                                            "City": city,
                                            "Country": country,
                                            "Contact": contact,
                                            "GSTIN": gstin,
                                            "Checkout_Status": "Checked In",
                                            "Booking_ID": booking_id
                                        }
                                        if "Booking_ID" in manage_guest.columns and booking_id in manage_guest["Booking_ID"].values:
                                            manage_guest.loc[manage_guest["Booking_ID"] == booking_id, list(new_guest.keys())] = list(new_guest.values())
                                        else:
                                            manage_guest = pd.concat([manage_guest, pd.DataFrame([new_guest])], ignore_index=True)

                                        # Add any additional guests
                                        guest_id_counter = booking_id + 0.1
                                        for add_guest in additional_guests:
                                            if add_guest.get("Guest_name", "").strip():
                                                add_new_guest = {
                                                    "Id": guest_id_counter,
                                                    "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                                    "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                                    "Guest_name": add_guest["Guest_name"],
                                                    "ID_Type": add_guest["ID_Type"],
                                                    "ID_Number": add_guest["ID_Number"],
                                                    "Agent": agent,
                                                    "Company": company,
                                                    "Pax": 1,
                                                    "Address": add_guest["Address"],
                                                    "City": add_guest["City"],
                                                    "Country": add_guest["Country"],
                                                    "Contact": add_guest["Contact"] if add_guest["Contact"] else contact,
                                                    "GSTIN": add_guest["GSTIN"],
                                                    "Checkout_Status": "Checked In",
                                                    "Booking_ID": booking_id
                                                }
                                                manage_guest = pd.concat([manage_guest, pd.DataFrame([add_new_guest])], ignore_index=True)
                                                guest_id_counter += 0.1

                                        # Advance & payment records if any
                                        if advance_amount > 0:
                                            new_advance = {
                                                "Booking_ID": booking_id,
                                                "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                                "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                                "Guest_Name": guest_name,
                                                "Advance_Date": check_in_date.strftime(DATE_FORMAT).upper(),
                                                "Advance_Amount": advance_amount,
                                                "Advance_Mode": advance_mode
                                            }
                                            booking_advances = pd.concat([booking_advances, pd.DataFrame([new_advance])], ignore_index=True)

                                            new_payment = {
                                                "Id": int(manage_payment["Id"].max()) + 1 if (not manage_payment.empty and "Id" in manage_payment.columns) else 1,
                                                "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                                "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                                "Guest_name": guest_name,
                                                "Amount": advance_amount,
                                                "Amount_date": check_in_date.strftime(DATE_FORMAT).upper(),
                                                "Amount_mode": advance_mode,
                                                "Agent": agent,
                                                "Company": company
                                            }
                                            manage_payment = pd.concat([manage_payment, pd.DataFrame([new_payment])], ignore_index=True)

                                        # Save everything
                                        save_data(
                                            manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                            booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                                        )
                                        st.success(f"Checked in {guest_name} (Booking ID: {booking_id}) successfully!")

            else:
                # Walk-in
                st.subheader("Check-in Walk-in Guest")
                with st.form("checkin_walkin_form"):
                    col1, col2 = st.columns(2)
                    with col1:
                        st.markdown('<div class="form-label">Main Guest Name</div>', unsafe_allow_html=True)
                        guest_name = st.text_input("Main Guest Name", value="")
                        st.markdown('<div class="form-label">Contact</div>', unsafe_allow_html=True)
                        contact = st.text_input("Contact", value="")
                        st.markdown('<div class="form-label">Room Type</div>', unsafe_allow_html=True)
                        room_type = st.selectbox("Room Type", list(ROOM_TYPES.keys()))
                        occupied_rooms = manage_room[manage_room["check_out"].apply(parse_date) > datetime.now().date()]["Room_no"].unique().tolist() if not manage_room.empty else []
                        available_rooms = [room for room in ROOM_TYPES[room_type] if room not in occupied_rooms]
                        st.markdown('<div class="form-label">Room Numbers</div>', unsafe_allow_html=True)
                        room_numbers = st.multiselect("Select Room Numbers", available_rooms if available_rooms else ["No available rooms"], default=[])
                        st.markdown('<div class="form-label">Check-in Date</div>', unsafe_allow_html=True)
                        check_in_date = st.date_input("Check-in Date", value=datetime.now().date())
                        st.markdown('<div class="form-label">Check-out Date</div>', unsafe_allow_html=True)
                        check_out_date = st.date_input("Check-out Date", value=(datetime.now().date() + timedelta(days=1)))
                        st.markdown('<div class="form-label">ID Type</div>', unsafe_allow_html=True)
                        id_type = st.text_input("ID Type")
                        st.markdown('<div class="form-label">ID Number</div>', unsafe_allow_html=True)
                        id_number = st.text_input("ID Number")
                    with col2:
                        st.markdown('<div class="form-label">Number of Guests (Pax)</div>', unsafe_allow_html=True)
                        pax = st.number_input("Number of Guests (Pax)", min_value=1, value=1)
                        st.markdown('<div class="form-label">Rate</div>', unsafe_allow_html=True)
                        rate = st.number_input("Rate", min_value=0.0, value=0.0)
                        st.markdown('<div class="form-label">Plan</div>', unsafe_allow_html=True)
                        plan = st.selectbox("Plan", ["AP", "CP", "EP", "MAP"])
                        st.markdown('<div class="form-label">Agent</div>', unsafe_allow_html=True)
                        agent = st.selectbox("Agent", agent_list if agent_list else ["None"])
                        st.markdown('<div class="form-label">Company</div>', unsafe_allow_html=True)
                        company = st.selectbox("Company", company_list if company_list else ["None"])
                        st.markdown('<div class="form-label">Advance Amount</div>', unsafe_allow_html=True)
                        advance_amount = st.number_input("Advance Amount", min_value=0.0, value=0.0)
                        st.markdown('<div class="form-label">Advance Mode</div>', unsafe_allow_html=True)
                        advance_mode = st.selectbox("Advance Mode", ["CASH", "CARD", "UPI", "BANK TRANSFER"])
                        st.markdown('<div class="form-label">Address</div>', unsafe_allow_html=True)
                        address = st.text_input("Address")
                        st.markdown('<div class="form-label">City</div>', unsafe_allow_html=True)
                        city = st.text_input("City")
                        st.markdown('<div class="form-label">Country</div>', unsafe_allow_html=True)
                        country = st.text_input("Country")
                        st.markdown('<div class="form-label">GSTIN</div>', unsafe_allow_html=True)
                        gstin = st.text_input("GSTIN")

                    additional_guests = []
                    with st.expander("Add Additional Guests (Group Check-in)"):
                        for i in range(max(0, pax - 1)):
                            st.subheader(f"Additional Guest {i+1}")
                            add_guest_name = st.text_input(f"Guest Name {i+1}")
                            add_id_type = st.text_input(f"ID Type {i+1}")
                            add_id_number = st.text_input(f"ID Number {i+1}")
                            add_address = st.text_input(f"Address {i+1}")
                            add_city = st.text_input(f"City {i+1}")
                            add_country = st.text_input(f"Country {i+1}")
                            add_contact = st.text_input(f"Contact {i+1}")
                            add_gstin = st.text_input(f"GSTIN {i+1}")
                            additional_guests.append({
                                "Guest_name": add_guest_name,
                                "ID_Type": add_id_type,
                                "ID_Number": add_id_number,
                                "Address": add_address,
                                "City": add_city,
                                "Country": add_country,
                                "Contact": add_contact,
                                "GSTIN": add_gstin
                            })

                    submit_checkin = st.form_submit_button("Check-in Walk-in Guest")
                    if submit_checkin:
                        if not guest_name.strip():
                            st.error("Main Guest Name is required.")
                        elif not room_numbers or "No available rooms" in room_numbers:
                            st.error("Please select at least one available room.")
                        elif check_out_date <= check_in_date:
                            st.error("Check-out Date must be after Check-in Date.")
                        elif ("Guest_name" in manage_guest.columns) and (manage_guest["Guest_name"].str.upper().eq(guest_name.upper()).any()):
                            st.error(f"Guest {guest_name} is already checked in.")
                        else:
                            # New booking id
                            new_booking_id = int(max(
                                booking_data["Booking_ID"].max() if (not booking_data.empty and "Booking_ID" in booking_data.columns) else 0,
                                manage_guest["Id"].max() if (not manage_guest.empty and "Id" in manage_guest.columns) else 0
                            )) + 1

                            new_booking = {
                                "Booking_ID": new_booking_id,
                                "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                "Guest_Name": guest_name,
                                "Night": (check_out_date - check_in_date).days,
                                "Room_Type": room_type,
                                "Qty": len(room_numbers),
                                "Pax": pax,
                                "Contact": contact,
                                "Rate": rate,
                                "Plan": plan,
                                "Agent": agent,
                                "Company": company,
                                "Advance_Date": check_in_date.strftime(DATE_FORMAT).upper() if advance_amount > 0 else "",
                                "Advance_amount": advance_amount,
                                "Advance_Mode": advance_mode if advance_amount > 0 else "",
                                "Status": "CONFIRMED",
                                "Entry_Date": datetime.now().strftime(DATE_FORMAT).upper(),
                                "Entry_Time": datetime.now().strftime("%H:%M:%S"),
                                "Entry_By": "USER"
                            }
                            booking_data = pd.concat([booking_data, pd.DataFrame([new_booking])], ignore_index=True)

                            for room_no in room_numbers:
                                new_room = {
                                    "Booking_ID": new_booking_id,
                                    "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                    "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                    "Guest_Name": guest_name,
                                    "Room_Type": room_type,
                                    "Qty": 1,
                                    "Rate": rate
                                }
                                booking_rooms = pd.concat([booking_rooms, pd.DataFrame([new_room])], ignore_index=True)

                                new_manage_room = {
                                    "id": int(manage_room["id"].max()) + 1 if (not manage_room.empty and "id" in manage_room.columns) else 1,
                                    "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                    "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                    "Guest_name": guest_name,
                                    "Room_Type": room_type,
                                    "Room_no": room_no,
                                    "Rate": rate,
                                    "Qty": 1
                                }
                                manage_room = pd.concat([manage_room, pd.DataFrame([new_manage_room])], ignore_index=True)

                            new_guest = {
                                "Id": new_booking_id,
                                "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                "Guest_name": guest_name,
                                "ID_Type": id_type,
                                "ID_Number": id_number,
                                "Agent": agent,
                                "Company": company,
                                "Pax": pax,
                                "Address": address,
                                "City": city,
                                "Country": country,
                                "Contact": contact,
                                "GSTIN": gstin,
                                "Checkout_Status": "Checked In",
                                "Booking_ID": new_booking_id
                            }
                            manage_guest = pd.concat([manage_guest, pd.DataFrame([new_guest])], ignore_index=True)

                            guest_id_counter = new_booking_id + 0.1
                            for add_guest in additional_guests:
                                if add_guest.get("Guest_name", "").strip():
                                    add_new_guest = {
                                        "Id": guest_id_counter,
                                        "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                        "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                        "Guest_name": add_guest["Guest_name"],
                                        "ID_Type": add_guest["ID_Type"],
                                        "ID_Number": add_guest["ID_Number"],
                                        "Agent": agent,
                                        "Company": company,
                                        "Pax": 1,
                                        "Address": add_guest["Address"],
                                        "City": add_guest["City"],
                                        "Country": add_guest["Country"],
                                        "Contact": add_guest["Contact"] if add_guest["Contact"] else contact,
                                        "GSTIN": add_guest["GSTIN"],
                                        "Checkout_Status": "Checked In",
                                        "Booking_ID": new_booking_id
                                    }
                                    manage_guest = pd.concat([manage_guest, pd.DataFrame([add_new_guest])], ignore_index=True)
                                    guest_id_counter += 0.1

                            if advance_amount > 0:
                                new_advance = {
                                    "Booking_ID": new_booking_id,
                                    "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                    "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                    "Guest_Name": guest_name,
                                    "Advance_Date": check_in_date.strftime(DATE_FORMAT).upper(),
                                    "Advance_Amount": advance_amount,
                                    "Advance_Mode": advance_mode
                                }
                                booking_advances = pd.concat([booking_advances, pd.DataFrame([new_advance])], ignore_index=True)

                                new_payment = {
                                    "Id": int(manage_payment["Id"].max()) + 1 if (not manage_payment.empty and "Id" in manage_payment.columns) else 1,
                                    "check_in": check_in_date.strftime(DATE_FORMAT).upper(),
                                    "check_out": check_out_date.strftime(DATE_FORMAT).upper(),
                                    "Guest_name": guest_name,
                                    "Amount": advance_amount,
                                    "Amount_date": check_in_date.strftime(DATE_FORMAT).upper(),
                                    "Amount_mode": advance_mode,
                                    "Agent": agent,
                                    "Company": company
                                }
                                manage_payment = pd.concat([manage_payment, pd.DataFrame([new_payment])], ignore_index=True)

                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Checked in walk-in guest {guest_name} (Booking ID: {new_booking_id}) successfully!")

            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 2: CHECK-OUT
    # ---------------------------
    with tab2:
        st.header("Check-out")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            if ("Checkout_Status" in manage_guest.columns) and not manage_guest.empty:
                checked_in_guests = manage_guest[manage_guest["Checkout_Status"] == "Checked In"]["Guest_name"].unique().tolist()
            else:
                checked_in_guests = []

            if checked_in_guests:
                selected_guest = st.selectbox("Select Guest to Check-out", checked_in_guests)
                if selected_guest:
                    guest_info = manage_guest[manage_guest["Guest_name"] == selected_guest].iloc[0]
                    booking_id = guest_info.get("Booking_ID", None)
                    advance_total = 0
                    if booking_id is not None and "Booking_ID" in booking_advances.columns:
                        guest_advances = booking_advances[booking_advances["Booking_ID"] == booking_id]
                        advance_total = guest_advances["Advance_Amount"].sum() if not guest_advances.empty else 0
                    st.info(f"Advance Paid: ₹{advance_total:.2f}")
                    with st.form("checkout_form"):
                        payment_amount = st.number_input("Additional Payment Amount", min_value=0.0, value=0.0)
                        payment_mode = st.selectbox("Payment Mode", ["CASH", "CARD", "UPI", "BANK TRANSFER"])
                        submit_checkout = st.form_submit_button("Check-out Guest")
                        if submit_checkout:
                            manage_guest.loc[manage_guest["Guest_name"] == selected_guest, "Checkout_Status"] = "Checked Out"
                            if payment_amount > 0:
                                new_payment = {
                                    "Id": int(manage_payment["Id"].max()) + 1 if (not manage_payment.empty and "Id" in manage_payment.columns) else 1,
                                    "check_in": guest_info.get("check_in", ""),
                                    "check_out": datetime.now().strftime(DATE_FORMAT).upper(),
                                    "Guest_name": selected_guest,
                                    "Amount": payment_amount,
                                    "Amount_date": datetime.now().strftime(DATE_FORMAT).upper(),
                                    "Amount_mode": payment_mode,
                                    "Agent": guest_info.get("Agent", ""),
                                    "Company": guest_info.get("Company", "")
                                }
                                manage_payment = pd.concat([manage_payment, pd.DataFrame([new_payment])], ignore_index=True)
                            if booking_id is not None and "Booking_ID" in booking_data.columns:
                                booking_data.loc[booking_data["Booking_ID"] == booking_id, "Status"] = "CHECKED_OUT"
                            # remove from manage_room
                            manage_room = manage_room[manage_room["Guest_name"] != selected_guest]
                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Checked out {selected_guest} successfully!")
            else:
                st.info("No checked-in guests.")
            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 3: TODAY'S EXPECTED CHECK-IN
    # ---------------------------
    with tab3:
        st.header("Today's Expected Check-in")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            today_str = datetime.now().strftime(DATE_FORMAT).upper()
            expected = booking_data[booking_data.get("check_in", "") == today_str] if not booking_data.empty else pd.DataFrame()
            if not expected.empty:
                st.dataframe(expected[["Booking_ID", "Guest_Name", "check_in", "check_out", "Room_Type", "Pax", "Agent", "Company"]], hide_index=True, use_container_width=True)
            else:
                st.info("No expected check-ins today.")
            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 4: ROOM STATUS
    # ---------------------------
    with tab4:
        st.header("Room Status")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            occupied_rooms = manage_room.copy() if not manage_room.empty else pd.DataFrame(columns=manage_room.columns if hasattr(manage_room, "columns") else [])
            if not occupied_rooms.empty and "check_out" in occupied_rooms.columns:
                occupied_rooms["check_out_date"] = occupied_rooms["check_out"].apply(parse_date)
                occupied_rooms = occupied_rooms[occupied_rooms["check_out_date"].notnull() & (occupied_rooms["check_out_date"] > datetime.now().date())]
                occupied_room_nos = occupied_rooms["Room_no"].unique().tolist()
            else:
                occupied_room_nos = []

            all_rooms = [room for rooms in ROOM_TYPES.values() for room in rooms]
            room_status = [{"Room_Number": room, "Status": ("Occupied" if room in occupied_room_nos else "Free")} for room in all_rooms]
            if room_status:
                st.dataframe(pd.DataFrame(room_status), hide_index=True, use_container_width=True)
            else:
                st.info("No room status data available.")
            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 5: F&B ORDERING
    # ---------------------------
    with tab5:
        st.header("F&B Ordering")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            occupied_rooms_list = manage_room[manage_room["check_out"].apply(parse_date) > datetime.now().date()]["Room_no"].unique().tolist() if (not manage_room.empty and "check_out" in manage_room.columns) else []
            st.subheader("Room-wise F&B Order")
            with st.form("fb_room_form"):
                room_no = st.selectbox("Select Room Number", occupied_rooms_list if occupied_rooms_list else ["No occupied rooms"])
                if room_no and room_no != "No occupied rooms":
                    guest_name = manage_room[manage_room["Room_no"] == room_no]["Guest_name"].iloc[0] if not manage_room[manage_room["Room_no"] == room_no].empty else ""
                    previous_fb = manage_fb[manage_fb["Room_Number"] == room_no] if not manage_fb.empty else pd.DataFrame()
                    if not previous_fb.empty:
                        st.subheader("Previous F&B Orders for this Room")
                        st.dataframe(previous_fb[["Date", "Menu_Item", "Quantity", "Rate", "Total"]], hide_index=True, use_container_width=True)
                menu_items = menu_data["Item Name"].tolist() if not menu_data.empty and "Item Name" in menu_data.columns else []
                menu_item = st.selectbox("Menu Item", menu_items if menu_items else ["No menu items"])
                rate = float(menu_data[menu_data["Item Name"] == menu_item]["Sell Rate"].iloc[0]) if (menu_items and menu_item in menu_items) else 0.0
                st.markdown(f'<div class="form-label">Rate: ₹{rate:.2f}</div>', unsafe_allow_html=True)
                quantity = st.number_input("Quantity", min_value=1, value=1)
                submit_fb_room = st.form_submit_button("Add Room F&B Order")
                if submit_fb_room and room_no and room_no != "No occupied rooms":
                    new_fb = {
                        "Id": int(manage_fb["Id"].max()) + 1 if (not manage_fb.empty and "Id" in manage_fb.columns) else 1,
                        "Date": datetime.now().strftime(DATE_FORMAT).upper(),
                        "Room_Number": room_no,
                        "Guest_Name": guest_name,
                        "Menu_Item": menu_item,
                        "Quantity": quantity,
                        "Rate": rate,
                        "Total": quantity * rate
                    }
                    manage_fb = pd.concat([manage_fb, pd.DataFrame([new_fb])], ignore_index=True)
                    st.session_state.fb_orders.append(new_fb)
                    save_data(
                        manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                        booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                    )
                    st.success(f"Added F&B order for Room {room_no}")

            st.subheader("Restaurant-wise F&B Order")
            with st.form("fb_restaurant_form"):
                menu_item_rest = st.selectbox("Menu Item (Restaurant)", menu_items if menu_items else ["No menu items"])
                rate_rest = float(menu_data[menu_data["Item Name"] == menu_item_rest]["Sell Rate"].iloc[0]) if (menu_items and menu_item_rest in menu_items) else 0.0
                st.markdown(f'<div class="form-label">Rate: ₹{rate_rest:.2f}</div>', unsafe_allow_html=True)
                quantity_rest = st.number_input("Quantity (Restaurant)", min_value=1, value=1)
                submit_fb_rest = st.form_submit_button("Add Restaurant F&B Order")
                if submit_fb_rest:
                    new_fb_rest = {
                        "Id": int(manage_fb["Id"].max()) + 1 if (not manage_fb.empty and "Id" in manage_fb.columns) else 1,
                        "Date": datetime.now().strftime(DATE_FORMAT).upper(),
                        "Room_Number": "Restaurant",
                        "Guest_Name": "Restaurant",
                        "Menu_Item": menu_item_rest,
                        "Quantity": quantity_rest,
                        "Rate": rate_rest,
                        "Total": quantity_rest * rate_rest
                    }
                    manage_fb = pd.concat([manage_fb, pd.DataFrame([new_fb_rest])], ignore_index=True)
                    st.session_state.fb_orders.append(new_fb_rest)
                    save_data(
                        manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                        booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                    )
                    st.success("Added Restaurant F&B order")

            st.subheader("Manage Menu Items")
            with st.form("menu_item_form"):
                action = st.radio("Action", ["Add New Item", "Edit Existing Item"], horizontal=True)
                if action == "Add New Item":
                    new_item_name = st.text_input("New Menu Item Name")
                    new_item_rate = st.number_input("New Item Rate", min_value=0.0, value=0.0)
                    submit_menu = st.form_submit_button("Add Menu Item")
                    if submit_menu:
                        if not new_item_name.strip():
                            st.error("Menu Item Name is required.")
                        elif (not menu_data.empty) and (new_item_name in menu_data["Item Name"].values):
                            st.error(f"Menu Item '{new_item_name}' already exists.")
                        else:
                            new_menu_item = pd.DataFrame([{"Item Name": new_item_name, "Sell Rate": new_item_rate}])
                            menu_data = pd.concat([menu_data, new_menu_item], ignore_index=True)
                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Added menu item '{new_item_name}' with rate ₹{new_item_rate:.2f}")
                else:
                    existing_items = menu_items if menu_items else ["No menu items"]
                    existing_item = st.selectbox("Select Menu Item to Edit", existing_items)
                    edit_item_name = st.text_input("Menu Item Name", value=existing_item)
                    edit_item_rate = st.number_input(
                        "Item Rate",
                        min_value=0.0,
                        value=float(menu_data[menu_data["Item Name"] == existing_item]["Sell Rate"].iloc[0]) if (menu_items and existing_item in menu_items) else 0.0
                    )
                    submit_menu = st.form_submit_button("Update Menu Item")
                    if submit_menu:
                        if not edit_item_name.strip():
                            st.error("Menu Item Name is required.")
                        else:
                            if (not menu_data.empty) and (existing_item in menu_data["Item Name"].values):
                                menu_data.loc[menu_data["Item Name"] == existing_item, ["Item Name", "Sell Rate"]] = [edit_item_name, edit_item_rate]
                            else:
                                menu_data = pd.concat([menu_data, pd.DataFrame([{"Item Name": edit_item_name, "Sell Rate": edit_item_rate}])], ignore_index=True)
                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Updated menu item to '{edit_item_name}' with rate ₹{edit_item_rate:.2f}")

            st.subheader("Current F&B Orders")
            if not manage_fb.empty:
                st.dataframe(manage_fb[["Date", "Room_Number", "Guest_Name", "Menu_Item", "Quantity", "Rate", "Total"]], hide_index=True, use_container_width=True)
            else:
                st.info("No F&B orders yet.")
            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 6: OTHER SERVICES
    # ---------------------------
    with tab6:
        st.header("Other Services")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            checked_in_guests = manage_guest[manage_guest["Checkout_Status"] == "Checked In"]["Guest_name"].unique().tolist() if (not manage_guest.empty and "Checkout_Status" in manage_guest.columns) else []
            if checked_in_guests:
                selected_guest = st.selectbox("Select Checked-in Guest", checked_in_guests)
                if selected_guest:
                    previous_other = manage_other[manage_other["Guest_name"] == selected_guest] if not manage_other.empty else pd.DataFrame()
                    if not previous_other.empty:
                        st.subheader(f"Previous Other Services for {selected_guest}")
                        st.dataframe(previous_other[["Service_type", "Rate", "Qty"]], hide_index=True, use_container_width=True)
                    with st.form("other_services_form"):
                        service_type = st.text_input("Service Type")
                        rate = st.number_input("Rate", min_value=0.0, value=0.0)
                        quantity = st.number_input("Quantity", min_value=1, value=1)
                        submit_service = st.form_submit_button("Add Service")
                        if submit_service:
                            new_service = {
                                "Id": int(manage_other["Id"].max()) + 1 if (not manage_other.empty and "Id" in manage_other.columns) else 1,
                                "check_in": datetime.now().strftime(DATE_FORMAT).upper(),
                                "check_out": datetime.now().strftime(DATE_FORMAT).upper(),
                                "Guest_name": selected_guest,
                                "Service_type": service_type,
                                "Rate": rate,
                                "Qty": quantity
                            }
                            manage_other = pd.concat([manage_other, pd.DataFrame([new_service])], ignore_index=True)
                            st.session_state.other_services.append(new_service)
                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Added service {service_type} for {selected_guest}")
            else:
                st.info("No checked-in guests available for other services.")
            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 7: SAFARI MANAGEMENT
    # ---------------------------
    with tab7:
        st.header("Safari Management")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            checked_in_guests = manage_guest[manage_guest["Checkout_Status"] == "Checked In"]["Guest_name"].unique().tolist() if (not manage_guest.empty and "Checkout_Status" in manage_guest.columns) else []
            if checked_in_guests:
                selected_guest = st.selectbox("Select Checked-in Guest", checked_in_guests)
                if selected_guest:
                    previous_safari = manage_safari[manage_safari["Guest_name"] == selected_guest] if not manage_safari.empty else pd.DataFrame()
                    if not previous_safari.empty:
                        st.subheader(f"Previous Safari Bookings for {selected_guest}")
                        st.dataframe(previous_safari[["Safari_detail", "Safari_date", "Safari_shift", "Rate", "Qty"]], hide_index=True, use_container_width=True)
                    with st.form("safari_form"):
                        safari_date = st.date_input("Safari Date", value=datetime.now().date())
                        safari_shift = st.selectbox("Safari Shift", ["Morning", "Afternoon", "Evening"])
                        safari_detail = st.text_input("Safari Detail")
                        rate = st.number_input("Rate", min_value=0.0, value=0.0)
                        quantity = st.number_input("Quantity", min_value=1, value=1)
                        submit_safari = st.form_submit_button("Add Safari Booking")
                        if submit_safari:
                            new_safari = {
                                "Id": int(manage_safari["Id"].max()) + 1 if (not manage_safari.empty and "Id" in manage_safari.columns) else 1,
                                "check_in": datetime.now().strftime(DATE_FORMAT).upper(),
                                "check_out": datetime.now().strftime(DATE_FORMAT).upper(),
                                "Guest_name": selected_guest,
                                "Safari_detail": safari_detail,
                                "Safari_date": safari_date.strftime(DATE_FORMAT).upper(),
                                "Safari_shift": safari_shift,
                                "Rate": rate,
                                "Qty": quantity
                            }
                            manage_safari = pd.concat([manage_safari, pd.DataFrame([new_safari])], ignore_index=True)
                            st.session_state.safari_bookings.append(new_safari)
                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Added safari booking for {selected_guest}")
            else:
                st.info("No checked-in guests available for safari bookings.")
            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 8: PAYMENT
    # ---------------------------
    with tab8:
        st.header("Payment")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            checked_in_guests = manage_guest[manage_guest["Checkout_Status"] == "Checked In"]["Guest_name"].unique().tolist() if (not manage_guest.empty and "Checkout_Status" in manage_guest.columns) else []
            if checked_in_guests:
                selected_guest = st.selectbox("Select Guest for Payment", checked_in_guests)
                if selected_guest:
                    guest_info = manage_guest[manage_guest["Guest_name"] == selected_guest].iloc[0]
                    booking_id = guest_info.get("Booking_ID", None)
                    advance_total = 0
                    if booking_id is not None and (not booking_advances.empty):
                        guest_advances = booking_advances[booking_advances["Booking_ID"] == booking_id]
                        advance_total = guest_advances["Advance_Amount"].sum() if not guest_advances.empty else 0
                    st.info(f"Advance Paid: ₹{advance_total:.2f}")
                    with st.form("payment_form"):
                        amount = st.number_input("Payment Amount", min_value=0.0, value=0.0)
                        amount_date = st.date_input("Payment Date", value=datetime.now().date())
                        amount_mode = st.selectbox("Payment Mode", ["CASH", "CARD", "UPI", "BANK TRANSFER"])
                        submit_payment = st.form_submit_button("Add Payment")
                        if submit_payment:
                            new_payment = {
                                "Id": int(manage_payment["Id"].max()) + 1 if (not manage_payment.empty and "Id" in manage_payment.columns) else 1,
                                "check_in": guest_info.get("check_in", ""),
                                "check_out": guest_info.get("check_out", ""),
                                "Guest_name": selected_guest,
                                "Amount": amount,
                                "Amount_date": amount_date.strftime(DATE_FORMAT).upper(),
                                "Amount_mode": amount_mode,
                                "Agent": guest_info.get("Agent", ""),
                                "Company": guest_info.get("Company", "")
                            }
                            manage_payment = pd.concat([manage_payment, pd.DataFrame([new_payment])], ignore_index=True)
                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Added payment of ₹{amount:.2f} for {selected_guest}")
            else:
                st.info("No checked-in guests for payment.")
            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 9: INVOICE
    # ---------------------------
    with tab9:
        st.header("Invoice")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            if manage_guest.empty:
                st.warning("manage_guest DataFrame is empty. Check if Manage_Guest.csv is accessible and contains data.")
            else:
                checked_in_guests = manage_guest[manage_guest.get("Checkout_Status", "") == "Checked In"]["Guest_name"].unique().tolist() if "Checkout_Status" in manage_guest.columns else []
                if not checked_in_guests:
                    st.info("No checked-in guests to invoice.")
                else:
                    selected_guest = st.selectbox("Select Guest for Invoice", checked_in_guests)
                    if selected_guest:
                        guest_info = manage_guest[manage_guest["Guest_name"] == selected_guest].iloc[0]
                        booking_id = guest_info.get("Booking_ID", None)

                        rooms = manage_room[manage_room["Guest_name"] == selected_guest] if not manage_room.empty else pd.DataFrame()
                        room_charges = []
                        total_room = 0
                        for _, row in rooms.iterrows():
                            nights = 0
                            try:
                                nights = (parse_date(row["check_out"]) - parse_date(row["check_in"])).days
                            except Exception:
                                nights = 0
                            charge = (row.get("Rate", 0) or 0) * (row.get("Qty", 1) or 1) * max(0, nights)
                            room_charges.append({
                                "Description": f"Room {row.get('Room_no','')} ({row.get('Room_Type','')})",
                                "Qty": row.get("Qty", 1),
                                "Rate": row.get("Rate", 0),
                                "Nights": nights,
                                "Total": charge
                            })
                            total_room += charge
                        room_df = pd.DataFrame(room_charges)

                        fb_orders = manage_fb[manage_fb["Guest_Name"] == selected_guest] if not manage_fb.empty else pd.DataFrame()
                        total_fb = fb_orders["Total"].sum() if (not fb_orders.empty and "Total" in fb_orders.columns) else 0
                        fb_df = fb_orders[["Menu_Item", "Quantity", "Rate", "Total"]].rename(columns={"Menu_Item": "Description", "Quantity": "Qty"}) if not fb_orders.empty else pd.DataFrame()

                        other_services = manage_other[manage_other["Guest_name"] == selected_guest] if not manage_other.empty else pd.DataFrame()
                        other_charges = []
                        total_other = 0
                        for _, row in other_services.iterrows():
                            charge = (row.get("Rate", 0) or 0) * (row.get("Qty", 1) or 1)
                            other_charges.append({
                                "Description": row.get("Service_type", ""),
                                "Qty": row.get("Qty", 1),
                                "Rate": row.get("Rate", 0),
                                "Total": charge
                            })
                            total_other += charge
                        other_df = pd.DataFrame(other_charges)

                        safaris = manage_safari[manage_safari["Guest_name"] == selected_guest] if not manage_safari.empty else pd.DataFrame()
                        safari_charges = []
                        total_safari = 0
                        for _, row in safaris.iterrows():
                            charge = (row.get("Rate", 0) or 0) * (row.get("Qty", 1) or 1)
                            safari_charges.append({
                                "Description": f"{row.get('Safari_detail','')} ({row.get('Safari_shift','')})",
                                "Qty": row.get("Qty", 1),
                                "Rate": row.get("Rate", 0),
                                "Total": charge
                            })
                            total_safari += charge
                        safari_df = pd.DataFrame(safari_charges)

                        payments = manage_payment[manage_payment["Guest_name"] == selected_guest] if not manage_payment.empty else pd.DataFrame()
                        total_payments = payments["Amount"].sum() if (not payments.empty and "Amount" in payments.columns) else 0
                        payment_df = payments[["Amount_date", "Amount", "Amount_mode"]].rename(columns={"Amount_date": "Date", "Amount": "Total", "Amount_mode": "Mode"}) if not payments.empty else pd.DataFrame()

                        total_charges = total_room + total_fb + total_other + total_safari
                        balance = total_charges - total_payments

                        st.subheader(f"Invoice for {selected_guest} (Booking ID: {booking_id})")
                        st.markdown("**Guest Details:**")
                        st.markdown(f"- Name: {guest_info.get('Guest_name','')}")
                        st.markdown(f"- Contact: {guest_info.get('Contact','')}")
                        st.markdown(f"- Address: {guest_info.get('Address','')}, {guest_info.get('City','')}, {guest_info.get('Country','')}")
                        st.markdown(f"- GSTIN: {guest_info.get('GSTIN','')}")
                        st.markdown(f"- Check-in: {guest_info.get('check_in','')}")
                        st.markdown(f"- Check-out: {guest_info.get('check_out','')}")

                        if not room_df.empty:
                            st.subheader("Room Charges")
                            st.markdown(
                                '<table class="invoice-table"><tr><th>Description</th><th>Qty</th><th>Rate</th><th>Nights</th><th>Total</th></tr>'
                                + ''.join(f"<tr><td>{row['Description']}</td><td>{row['Qty']}</td><td>₹{row['Rate']:.2f}</td><td>{row['Nights']}</td><td>₹{row['Total']:.2f}</td></tr>" for _, row in room_df.iterrows())
                                + f"<tr><td><b>Total</b></td><td></td><td></td><td></td><td><b>₹{total_room:.2f}</b></td></tr></table>",
                                unsafe_allow_html=True
                            )
                        else:
                            st.write("No room charges found")

                        if not fb_df.empty:
                            st.subheader("F&B Charges")
                            st.markdown(
                                '<table class="invoice-table"><tr><th>Description</th><th>Qty</th><th>Rate</th><th>Total</th></tr>'
                                + ''.join(f"<tr><td>{row['Description']}</td><td>{row['Qty']}</td><td>₹{row['Rate']:.2f}</td><td>₹{row['Total']:.2f}</td></tr>" for _, row in fb_df.iterrows())
                                + f"<tr><td><b>Total</b></td><td></td><td></td><td><b>₹{total_fb:.2f}</b></td></tr></table>",
                                unsafe_allow_html=True
                            )
                        else:
                            st.write("No F&B charges found")

                        if not other_df.empty:
                            st.subheader("Other Services")
                            st.markdown(
                                '<table class="invoice-table"><tr><th>Description</th><th>Qty</th><th>Rate</th><th>Total</th></tr>'
                                + ''.join(f"<tr><td>{row['Description']}</td><td>{row['Qty']}</td><td>₹{row['Rate']:.2f}</td><td>₹{row['Total']:.2f}</td></tr>" for _, row in other_df.iterrows())
                                + f"<tr><td><b>Total</b></td><td></td><td></td><td><b>₹{total_other:.2f}</b></td></tr></table>",
                                unsafe_allow_html=True
                            )
                        else:
                            st.write("No other services found")

                        if not safari_df.empty:
                            st.subheader("Safari Bookings")
                            st.markdown(
                                '<table class="invoice-table"><tr><th>Description</th><th>Qty</th><th>Rate</th><th>Total</th></tr>'
                                + ''.join(f"<tr><td>{row['Description']}</td><td>{row['Qty']}</td><td>₹{row['Rate']:.2f}</td><td>₹{row['Total']:.2f}</td></tr>" for _, row in safari_df.iterrows())
                                + f"<tr><td><b>Total</b></td><td></td><td></td><td><b>₹{total_safari:.2f}</b></td></tr></table>",
                                unsafe_allow_html=True
                            )
                        else:
                            st.write("No safari bookings found")

                        if not payment_df.empty:
                            st.subheader("Payments")
                            st.markdown(
                                '<table class="invoice-table"><tr><th>Date</th><th>Total</th><th>Mode</th></tr>'
                                + ''.join(f"<tr><td>{row['Date']}</td><td>₹{row['Total']:.2f}</td><td>{row['Mode']}</td></tr>" for _, row in payment_df.iterrows())
                                + f"<tr><td><b>Total</b></td><td><b>₹{total_payments:.2f}</b></td><td></td></tr></table>",
                                unsafe_allow_html=True
                            )
                        else:
                            st.write("No payments found")

                        st.markdown(f"**Total Charges: ₹{total_charges:.2f}**")
                        st.markdown(f"**Total Payments: ₹{total_payments:.2f}**")
                        st.markdown(f"**Balance Due: ₹{balance:.2f}**")

            st.markdown("</div>", unsafe_allow_html=True)

    # ---------------------------
    # TAB 10: REPORT (placeholder)
    # ---------------------------
    with tab10:
        st.header("Report")
        st.info("Report generation coming soon. You can export CSVs directly from the NHR folder for now.")

    # ---------------------------
    # TAB 11: MANAGE AGENTS & COMPANIES
    # ---------------------------
    with tab11:
        st.header("Manage Agents & Companies")
        with st.container():
            st.markdown('<div class="card">', unsafe_allow_html=True)
            st.subheader("Agents")
            agents_list = agents_data["Agent_Name"].tolist() if (not agents_data.empty and "Agent_Name" in agents_data.columns) else []
            with st.form("agents_form"):
                new_agent = st.text_input("Add New Agent")
                submit_agent = st.form_submit_button("Add Agent")
                if submit_agent:
                    if not new_agent.strip():
                        st.error("Agent name required.")
                    else:
                        if agents_list and new_agent in agents_list:
                            st.error("Agent already exists.")
                        else:
                            agents_data = pd.concat([agents_data, pd.DataFrame([{"Agent_Name": new_agent}])], ignore_index=True)
                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Added agent {new_agent}")

            st.subheader("Companies")
            companies_list = companies_data["Company_Name"].tolist() if (not companies_data.empty and "Company_Name" in companies_data.columns) else []
            with st.form("companies_form"):
                new_company = st.text_input("Add New Company")
                submit_company = st.form_submit_button("Add Company")
                if submit_company:
                    if not new_company.strip():
                        st.error("Company name required.")
                    else:
                        if companies_list and new_company in companies_list:
                            st.error("Company already exists.")
                        else:
                            companies_data = pd.concat([companies_data, pd.DataFrame([{"Company_Name": new_company}])], ignore_index=True)
                            save_data(
                                manage_guest, manage_room, manage_other, manage_safari, manage_payment, manage_fb,
                                booking_data, booking_rooms, booking_advances, menu_data, agents_data, companies_data
                            )
                            st.success(f"Added company {new_company}")

            st.markdown("</div>", unsafe_allow_html=True)


if __name__ == "__main__":
    main()
