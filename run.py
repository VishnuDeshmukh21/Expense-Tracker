import streamlit as st
import pandas as pd
import plotly.express as px
import os
import io
import json
import random
from datetime import datetime, timedelta

# --------------------------------------------------
# CONFIG & GOTHAM THEME
# --------------------------------------------------

st.set_page_config(
    page_title="Wayne Enterprise Finance",
    page_icon="🦇",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for Batman Theme - FORCED HIGH CONTRAST
st.markdown("""
<style>
    /* Main App Background - Gotham Night */
    [data-testid="stAppViewContainer"] {
        background-color: #000000 !important;
        background-image: linear-gradient(180deg, #111111 0%, #000000 100%);
        color: #ffffff !important;
    }
    
    /* Sidebar - Batcave Gray */
    [data-testid="stSidebar"] {
        background-color: #121212 !important;
        border-right: 2px solid #FFD700 !important;
    }
    
    /* Force ALL Text Colors to White or Yellow */
    h1, h2, h3, p, span, .stMarkdown, label, [data-testid="stMarkdownContainer"] {
        color: #e0e0e0 !important;
    }
    h1, h2 { color: #FFD700 !important; font-weight: 900 !important; text-transform: uppercase; }
    
    /* Fix Input Fields (Black backgrounds, Yellow borders, White text) */
    .stTextInput input, .stNumberInput input, div[data-baseweb="select"] > div {
        background-color: #1a1a1a !important;
        color: #FFD700 !important;
        border: 1px solid #333333 !important;
        border-radius: 4px !important;
    }
    .stTextInput input:focus, .stNumberInput input:focus, div[data-baseweb="select"] > div:focus-within {
        border-color: #FFD700 !important;
        box-shadow: 0 0 5px #FFD700 !important;
    }
    
    /* Dropdown menu items */
    ul[data-baseweb="menu"] { background-color: #1a1a1a !important; border: 1px solid #FFD700 !important; }
    li[data-baseweb="menu"] { color: #ffffff !important; }
    li[data-baseweb="menu"]:hover { background-color: #333333 !important; color: #FFD700 !important; }
    
    /* Primary Buttons - The Bat Signal */
    .stButton>button {
        background-color: #111111 !important;
        color: #FFD700 !important;
        border: 2px solid #FFD700 !important;
        border-radius: 4px !important;
        text-transform: uppercase;
        font-weight: 900 !important;
        transition: all 0.2s ease-in-out;
    }
    .stButton>button:hover, .stButton>button:focus {
        background-color: #FFD700 !important;
        color: #000000 !important;
        border-color: #ffffff !important;
        box-shadow: 0 0 15px rgba(255, 215, 0, 0.5);
    }
    
    /* Metrics Boxes */
    [data-testid="stMetricValue"] { color: #FFD700 !important; }
    [data-testid="stMetricLabel"] { color: #aaaaaa !important; }
    
    /* Removed custom DataFrame background CSS so Streamlit Canvas draws white text correctly */
</style>
""", unsafe_allow_html=True)

DATA_DIR = "user_data"
os.makedirs(DATA_DIR, exist_ok=True)

USER_FILE = os.path.join(DATA_DIR, "users.json")
BALANCE_FILE = os.path.join(DATA_DIR, "balances.json")

# --------------------------------------------------
# ANIMATION TRIGGERS (THE BUCKET)
# --------------------------------------------------
if "play_animation" not in st.session_state:
    st.session_state.play_animation = None

def render_animations():
    # Render the permanent bucket in the top right
    st.markdown('<div style="position: fixed; top: 40px; right: 60px; font-size: 45px; z-index: 99999;">🪣</div>', unsafe_allow_html=True)

    if st.session_state.play_animation == "credit":
        # Money falling INTO the bucket
        css = ""
        divs = ""
        for i in range(35):
            start_x = random.randint(5, 95)
            delay = random.uniform(0, 0.4)
            dur = random.uniform(1.0, 1.8)
            emoji = random.choice(["💵", "💰", "🪙"])
            
            anim_name = f"fallIn_{i}"
            css += f"<style>@keyframes {anim_name} {{ 0% {{ top: -50px; left: {start_x}vw; opacity: 1; }} 100% {{ top: 25px; left: calc(100vw - 65px); opacity: 0; transform: scale(0.2); }} }}</style>"
            divs += f'<div style="position:fixed; font-size:30px; z-index:9998; pointer-events:none; animation: {anim_name} {dur}s ease-in {delay}s forwards;">{emoji}</div>'
            
        st.markdown(css + divs, unsafe_allow_html=True)
        st.session_state.play_animation = None

    elif st.session_state.play_animation == "debit":
        # Money falling OUT OF the bucket
        css = ""
        divs = ""
        for i in range(35):
            end_x = random.randint(5, 95)
            delay = random.uniform(0, 0.4)
            dur = random.uniform(1.0, 1.8)
            emoji = random.choice(["💸", "🦇"])
            
            anim_name = f"fallOut_{i}"
            css += f"<style>@keyframes {anim_name} {{ 0% {{ top: 25px; left: calc(100vw - 65px); opacity: 1; transform: scale(0.2); }} 100% {{ top: 110vh; left: {end_x}vw; opacity: 0; transform: scale(1.5); }} }}</style>"
            divs += f'<div style="position:fixed; font-size:30px; z-index:9998; pointer-events:none; animation: {anim_name} {dur}s ease-out {delay}s forwards;">{emoji}</div>'
            
        st.markdown(css + divs, unsafe_allow_html=True)
        st.session_state.play_animation = None

# --------------------------------------------------
# DATA HELPERS
# --------------------------------------------------

def get_user_file(username):
    return os.path.join(DATA_DIR, f"{username}_transactions.xlsx")

def empty_df():
    return pd.DataFrame(columns=["ID", "Date", "Type", "Category", "Amount", "Comments"])

def load_data(username):
    file_path = get_user_file(username)
    try:
        if os.path.exists(file_path):
            df = pd.read_excel(file_path)
            if "Type" not in df.columns: df["Type"] = "Debit"
            required_cols = ["ID", "Date", "Type", "Category", "Amount", "Comments"]
            for col in required_cols:
                if col not in df.columns:
                    df[col] = range(len(df)) if col == "ID" else None
            df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.date
            return df
    except Exception as e:
        st.error(f"Failed to load data: {e}")
    return empty_df()

def save_df(username, df):
    df.to_excel(get_user_file(username), index=False)

def save_transaction(username, date, t_type, category, amount, comments):
    df = load_data(username)
    new_row = pd.DataFrame({
        "ID": [int(datetime.now().timestamp() * 1000)],
        "Date": [date],
        "Type": [t_type],
        "Category": [category.strip().title()],
        "Amount": [amount],
        "Comments": [comments]
    })
    df = pd.concat([df, new_row], ignore_index=True)
    save_df(username, df)
    
    # Trigger new bucket animations
    if t_type == "Debit":
        st.session_state.play_animation = "debit"
    else:
        st.session_state.play_animation = "credit"

def delete_transaction(username, trans_id):
    df = load_data(username)
    df = df[df["ID"].astype(str) != str(trans_id)]
    save_df(username, df)

def get_user_categories(username, t_type):
    df = load_data(username)
    if not df.empty:
        type_df = df[df["Type"] == t_type]
        categories = type_df["Category"].dropna().astype(str).str.strip().unique().tolist()
        if categories: return sorted(categories)
    return ["Gadgets", "Suit Repair"] if t_type == "Debit" else ["Wayne Ent Dividend"]

def to_excel_bytes(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Transactions")
    return output.getvalue()

def load_json(filepath):
    if os.path.exists(filepath):
        with open(filepath, "r") as f: return json.load(f)
    return {}

def save_json(filepath, data):
    with open(filepath, "w") as f: json.dump(data, f, indent=4)

# --------------------------------------------------
# AUTHENTICATION UI
# --------------------------------------------------

if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.username = ""
    st.session_state.auth_mode = "login"

def set_auth_mode(mode):
    st.session_state.auth_mode = mode

def auth_screen():
    st.title("🦇 Wayne Enterprise Finance")
    st.markdown("*Secured by the Batcomputer*")
    users = load_json(USER_FILE)

    if st.session_state.auth_mode == "login":
        with st.form("login_form"):
            username = st.text_input("Alias (Username)").lower().strip()
            password = st.text_input("Passcode", type="password")
            submit = st.form_submit_button("Access Mainframe", use_container_width=True)
            if submit:
                if username in users and users[username]["password"] == password:
                    st.session_state.logged_in = True
                    st.session_state.username = username
                    st.rerun()
                else:
                    st.error("Access Denied.")
        
        col1, col2 = st.columns(2)
        col1.button("Create Alias", on_click=set_auth_mode, args=("signup",), use_container_width=True)
        col2.button("Forgot Passcode?", on_click=set_auth_mode, args=("forgot",), use_container_width=True)

    elif st.session_state.auth_mode == "signup":
        with st.form("signup_form"):
            new_username = st.text_input("Choose Alias").lower().strip()
            new_password = st.text_input("Choose Passcode", type="password")
            confirm_password = st.text_input("Confirm Passcode", type="password")
            phone = st.text_input("Secure Comm Line (Phone)")
            security_hint = st.text_input("Cracker Key / Hint")
            submit = st.form_submit_button("Register Alias", use_container_width=True)
            if submit:
                if not new_username or not new_password or not phone or not security_hint:
                    st.error("Incomplete dossier. Fill all fields.")
                elif new_password != confirm_password:
                    st.error("Passcodes mismatch.")
                elif new_username in users:
                    st.error("Alias compromised. Choose another.")
                else:
                    users[new_username] = {"password": new_password, "phone": phone.strip(), "hint": security_hint.strip()}
                    save_json(USER_FILE, users)
                    st.success("Alias registered. Proceed to login.")
        st.button("Back to Login", on_click=set_auth_mode, args=("login",), use_container_width=True)

    elif st.session_state.auth_mode == "forgot":
        with st.form("forgot_form"):
            rec_username = st.text_input("Alias").lower().strip()
            rec_phone = st.text_input("Registered Comm Line")
            rec_hint = st.text_input("Cracker Key")
            new_password = st.text_input("New Passcode", type="password")
            submit = st.form_submit_button("Override Access", use_container_width=True)
            if submit:
                if rec_username in users:
                    u = users[rec_username]
                    if (rec_phone and rec_phone == u["phone"]) or (rec_hint and rec_hint == u["hint"]):
                        users[rec_username]["password"] = new_password
                        save_json(USER_FILE, users)
                        st.success("Override successful.")
                    else:
                        st.error("Verification failed.")
                else:
                    st.error("Alias not found in database.")
        st.button("Back to Login", on_click=set_auth_mode, args=("login",), use_container_width=True)

def logout():
    for key in list(st.session_state.keys()):
        del st.session_state[key]
    st.rerun()

# --------------------------------------------------
# RECONCILIATION DIALOG
# --------------------------------------------------
@st.dialog("🦇 Resolve Discrepancy")
def reconcile_dialog(total_discrepancy, fix_type):
    if "draft_fixes" not in st.session_state:
        st.session_state.draft_fixes = []

    current_draft_total = sum(d["amount"] for d in st.session_state.draft_fixes)
    remaining_balance = total_discrepancy - current_draft_total

    st.markdown(f"**Total Missing:** ₹{total_discrepancy:,.2f}")
    if remaining_balance > 0.01:
        st.warning(f"**Amount left to locate:** ₹{remaining_balance:,.2f}")
    else:
        st.success("Target located. Ready to synchronize.")

    if st.session_state.draft_fixes:
        st.write("### 📝 Buffered Entries:")
        for idx, d in enumerate(st.session_state.draft_fixes):
            st.write(f"- {d['date']} | **{d['category']}** | ₹{d['amount']:,.2f}")
    
    st.markdown("---")

    if remaining_balance > 0.01:
        with st.form("add_draft_form"):
            f_cat = st.selectbox("Category", [f"Unknown {fix_type}", "Hidden Fees", "Refund", "➕ Custom"])
            if f_cat == "➕ Custom": f_cat = st.text_input("Define Category")
            
            # FIXED: Removed the forced value here so it doesn't snap back when typing
            f_amt = st.number_input(f"Amount (Max: ₹{remaining_balance:.2f})", min_value=0.01, max_value=float(remaining_balance))
            
            f_date = st.date_input("Date", datetime.today())
            f_comment = st.text_input("Notes")

            if st.form_submit_button("➕ Buffer Entry"):
                st.session_state.draft_fixes.append({
                    "category": f_cat, "amount": f_amt, "date": f_date, 
                    "comment": f_comment, "type": fix_type
                })
                st.rerun()

    c1, c2 = st.columns(2)
    if c1.button("💾 Synchronize Logs", type="primary", disabled=(remaining_balance > 0.01), use_container_width=True):
        for d in st.session_state.draft_fixes:
            df = load_data(st.session_state.username)
            new_row = pd.DataFrame({
                "ID": [int(datetime.now().timestamp() * 1000) + random.randint(1,99)],
                "Date": [d["date"]], "Type": [d["type"]], "Category": [d["category"]],
                "Amount": [d["amount"]], "Comments": [d["comment"]]
            })
            df = pd.concat([df, new_row], ignore_index=True)
            save_df(st.session_state.username, df)
            
        del st.session_state.draft_fixes
        st.rerun() 

    if c2.button("🚫 Abort Mission", use_container_width=True):
        del st.session_state.draft_fixes
        st.rerun()

# --------------------------------------------------
# ROUTING & SIDEBAR
# --------------------------------------------------

if not st.session_state.logged_in:
    auth_screen()
    st.stop()

# Fire animations if queued
render_animations()

username = st.session_state.username

st.sidebar.title("🦇 Wayne Finance")
st.sidebar.success(f"Alias: {username.upper()}")
page = st.sidebar.radio("Mainframe Navigation", ["Log Activity", "Reconcile Accounts", "Tactical Analysis"])
st.sidebar.markdown("---")
st.sidebar.button("Sever Connection", on_click=logout, use_container_width=True)

# --------------------------------------------------
# PAGE 1: ADD TRANSACTION
# --------------------------------------------------
if page == "Log Activity":
    st.title("📡 Log Financial Activity")
    
    trans_type = st.radio("Classification", ["Debit (Expense)", "Credit (Income)"], horizontal=True)
    t_type_val = "Debit" if "Debit" in trans_type else "Credit"

    user_categories = get_user_categories(username, t_type_val)
    category_mode = st.radio("Category Intel", ["Known", "New Intel"], horizontal=True)

    with st.form("trans_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        with col1:
            date = st.date_input("Timestamp", datetime.today(), max_value=datetime.today())
            if category_mode == "Known":
                final_category = st.selectbox("Designation", user_categories)
            else:
                final_category = st.text_input("New Designation")
        with col2:
            amount = st.number_input("Value (₹)", min_value=0.01, step=1.0, format="%.2f")
            comments = st.text_input("Encrypted Notes")
            
        submitted = st.form_submit_button("💾 Encrypt & Save")
        if submitted:
            if not final_category:
                st.error("Designation required.")
            else:
                save_transaction(username, date, t_type_val, final_category, amount, comments)
                st.rerun() 

    st.markdown("---")
    df = load_data(username)
    if not df.empty:
        st.subheader("Recent Logs")
        st.dataframe(df.sort_values(by="Date", ascending=False), use_container_width=True, hide_index=True)

# --------------------------------------------------
# PAGE 2: RECONCILE BALANCE
# --------------------------------------------------
elif page == "Reconcile Accounts":
    st.title("⚖️ Account Synchronization")
    st.write("Ensure encrypted ledgers match external banking nodes.")

    today = datetime.today()
    month_options = []
    for i in range(12):
        d = today - timedelta(days=30*i)
        month_options.append((d.strftime("%Y-%m"), d.strftime("%B %Y")))
    
    seen = set()
    month_options = [x for x in month_options if not (x[0] in seen or seen.add(x[0]))]
    
    selected_month_tup = st.selectbox("Select Synchronization Cycle", month_options, format_func=lambda x: x[1])
    sel_month_key = selected_month_tup[0]
    
    balances = load_json(BALANCE_FILE)
    if username not in balances: balances[username] = {}
        
    current_initial = balances[username].get(sel_month_key, 0.0)
    
    st.markdown("### Initial Vector")
    colA, colB = st.columns([3, 1])
    with colA:
        new_initial = st.number_input(f"Starting value for {selected_month_tup[1]}", value=float(current_initial), step=100.0)
    with colB:
        st.write("") ; st.write("")
        if st.button("Update Vector"):
            balances[username][sel_month_key] = new_initial
            save_json(BALANCE_FILE, balances)
            st.success("Vector updated.")
            st.rerun()

    st.markdown("### Delta Analysis")
    df = load_data(username)
    df['MonthKey'] = pd.to_datetime(df['Date']).dt.strftime('%Y-%m')
    month_df = df[df['MonthKey'] == sel_month_key]
    
    total_credits = month_df[month_df['Type'] == 'Credit']['Amount'].sum()
    total_debits = month_df[month_df['Type'] == 'Debit']['Amount'].sum()
    expected_balance = current_initial + total_credits - total_debits
    
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Base", f"₹{current_initial:,.2f}")
    c2.metric("Injected (+)", f"₹{total_credits:,.2f}")
    c3.metric("Extracted (-)", f"₹{total_debits:,.2f}")
    c4.metric("Calculated Total", f"₹{expected_balance:,.2f}")
    
    st.markdown("---")
    actual_balance = st.number_input("Input Confirmed Bank Status", value=float(expected_balance), step=100.0)
    discrepancy = actual_balance - expected_balance
    
    if discrepancy != 0:
        if discrepancy > 0:
            st.error(f"⚠️ Delta detected. ₹{discrepancy:,.2f} untracked surplus. Log missing Credit.")
            fix_type = "Credit"
        else:
            st.error(f"⚠️ Delta detected. ₹{abs(discrepancy):,.2f} untracked deficit. Log missing Debit.")
            fix_type = "Debit"
            
        if st.button("🦇 Initialize Trace (Fix Delta)", type="primary"):
            reconcile_dialog(abs(discrepancy), fix_type)
    else:
        st.success("✅ Systems synchronized. No anomalies detected.")

# --------------------------------------------------
# PAGE 3: ANALYSIS PAGE
# --------------------------------------------------
elif page == "Tactical Analysis":
    st.title("📊 Tactical Financial Grid")
    df = load_data(username)
    if df.empty:
        st.info("No telemetry data found. Initiate logs.")
        st.stop()

    c1, c2, c3 = st.columns(3)
    with c1: preset = st.selectbox("Timeframe", ["Current Cycle", "Past 30 Days", "Past 7 Days", "All Telemetry"])
    
    today = datetime.today().date()
    if preset == "Past 7 Days": start_date, end_date = today - timedelta(days=7), today
    elif preset == "Past 30 Days": start_date, end_date = today - timedelta(days=30), today
    elif preset == "Current Cycle": start_date, end_date = today.replace(day=1), today
    else: start_date, end_date = df["Date"].min(), today

    with c2: selected_start = st.date_input("From", start_date)
    with c3: selected_end = st.date_input("Until", end_date)

    filtered_df = df[(df["Date"] >= selected_start) & (df["Date"] <= selected_end)]
    if filtered_df.empty:
        st.warning("No data in selected timeframe.")
        st.stop()

    credits = filtered_df[filtered_df["Type"] == "Credit"]["Amount"].sum()
    debits = filtered_df[filtered_df["Type"] == "Debit"]["Amount"].sum()
    net = credits - debits

    st.markdown("---")
    m1, m2, m3 = st.columns(3)
    m1.metric("Total Acquired", f"₹{credits:,.2f}")
    m2.metric("Total Burned", f"₹{debits:,.2f}")
    m3.metric("Net Delta", f"₹{net:,.2f}")

    st.markdown("---")
    left, right = st.columns(2)
    with left:
        st.subheader("Burn Distribution")
        exp_df = filtered_df[filtered_df["Type"] == "Debit"]
        if not exp_df.empty:
            cat_sums = exp_df.groupby("Category")["Amount"].sum().reset_index()
            fig1 = px.bar(cat_sums, x="Category", y="Amount", color_discrete_sequence=['#FFD700'])
            fig1.update_layout(plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)', font_color="#FFD700")
            st.plotly_chart(fig1, use_container_width=True)

    with right:
        st.subheader("Acquisition vs Burn")
        type_sums = filtered_df.groupby("Type")["Amount"].sum().reset_index()
        fig2 = px.pie(type_sums, values="Amount", names="Type", hole=0.5, 
                      color="Type", color_discrete_map={"Credit":"#00FF00", "Debit":"#FFD700"})
        fig2.update_layout(plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)', font_color="#FFD700")
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown("---")
    st.subheader("Raw Telemetry Log")
    display_df = filtered_df.sort_values(by="Date", ascending=False)
    st.dataframe(display_df, use_container_width=True, hide_index=True)
    
    st.download_button("📥 Export Telemetry (Excel)", data=to_excel_bytes(display_df), 
                       file_name=f"wayne_finance_{selected_start}_to_{selected_end}.xlsx")

    st.markdown("---")
    st.subheader("🗑 Expunge Record")
    del_options = {f"{r['Date']} | {r['Type']} | {r['Category']} | ₹{r['Amount']:,.2f}": r["ID"] for _, r in display_df.iterrows()}
    sel_del = st.selectbox("Target record for expungement", list(del_options.keys()))
    if st.button("Expunge Protocol", type="primary"):
        delete_transaction(username, del_options[sel_del])
        st.success("Record destroyed.")
        st.rerun()