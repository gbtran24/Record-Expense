from datetime import date, datetime
import io
import sqlite3
import altair as alt
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Expense Tracker", page_icon="💰", layout="wide")

DB_FILE = "expenses.db"
CATEGORIES = [
    "Groceries",
    "Dining Out",
    "Utilities",
    "Rent/Mortgage",
    "Transportation",
    "Entertainment",
    "Shopping",
    "Healthcare",
    "Other",
]
ESCROW_ITEMS = ["Property Tax", "Home Insurance"]


# --- DATABASE SETUP ---
def init_db():
  conn = sqlite3.connect(DB_FILE)
  c = conn.cursor()
  c.execute("""
        CREATE TABLE IF NOT EXISTS expenses (
            transaction_number INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT,
            category TEXT,
            merchant TEXT,
            amount REAL
        )
    """)
  c.execute("""
        CREATE TABLE IF NOT EXISTS annual_estimates (
            year INTEGER,
            item TEXT,
            estimate REAL,
            PRIMARY KEY (year, item)
        )
    """)
  c.execute("""
        CREATE TABLE IF NOT EXISTS escrow_contributions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            year INTEGER,
            month INTEGER,
            item TEXT,
            amount REAL,
            note TEXT
        )
    """)
  conn.commit()
  conn.close()


def get_next_tx_number():
  conn = sqlite3.connect(DB_FILE)
  c = conn.cursor()
  c.execute("SELECT COALESCE(MAX(transaction_number), 0) + 1 FROM expenses")
  next_num = c.fetchone()[0]
  conn.close()
  return next_num


def add_expense(tx_date, category, merchant, amount):
  conn = sqlite3.connect(DB_FILE)
  c = conn.cursor()
  c.execute(
      "INSERT INTO expenses (date, category, merchant, amount) VALUES (?, ?,"
      " ?, ?)",
      (tx_date.strftime("%Y-%m-%d"), category, merchant, float(amount)),
  )
  new_id = c.lastrowid
  conn.commit()
  conn.close()
  return new_id


def sync_filtered_changes(original_filtered_df, edited_df):
  """Update, insert, or delete only the rows visible in the current filter view."""
  conn = sqlite3.connect(DB_FILE)
  c = conn.cursor()

  orig_ids = set(original_filtered_df["Transaction #"].astype(int).tolist())
  edited_ids = set()

  for _, row in edited_df.iterrows():
    if pd.isna(row["Merchant Name"]) or pd.isna(row["Amount ($)"]):
      continue
    merch = str(row["Merchant Name"]).strip()
    if not merch:
      continue

    parsed = pd.to_datetime(row["Date"], errors="coerce")
    db_date = (
        parsed.strftime("%Y-%m-%d")
        if pd.notna(parsed)
        else date.today().strftime("%Y-%m-%d")
    )
    cat = str(row["Category"]).strip()
    amt = float(row["Amount ($)"])

    tx_val = row["Transaction #"]
    if pd.notna(tx_val) and int(tx_val) in orig_ids:
      tx_id = int(tx_val)
      edited_ids.add(tx_id)
      c.execute(
          "UPDATE expenses SET date=?, category=?, merchant=?, amount=? WHERE"
          " transaction_number=?",
          (db_date, cat, merch, amt, tx_id),
      )
    else:
      c.execute(
          "INSERT INTO expenses (date, category, merchant, amount) VALUES (?,"
          " ?, ?, ?)",
          (db_date, cat, merch, amt),
      )

  deleted_ids = orig_ids - edited_ids
  for d_id in deleted_ids:
    c.execute("DELETE FROM expenses WHERE transaction_number=?", (d_id,))

  conn.commit()
  conn.close()


def load_data():
  conn = sqlite3.connect(DB_FILE)
  df = pd.read_sql_query(
      "SELECT * FROM expenses ORDER BY transaction_number ASC", conn
  )
  conn.close()
  if not df.empty:
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
  return df


def save_annual_estimate(year, item, estimate):
  conn = sqlite3.connect(DB_FILE)
  c = conn.cursor()
  c.execute(
      "INSERT INTO annual_estimates (year, item, estimate) VALUES (?, ?, ?) "
      "ON CONFLICT(year, item) DO UPDATE SET estimate=excluded.estimate",
      (int(year), str(item), float(estimate)),
  )
  conn.commit()
  conn.close()


def get_annual_estimates(year):
  conn = sqlite3.connect(DB_FILE)
  c = conn.cursor()
  c.execute(
      "SELECT item, estimate FROM annual_estimates WHERE year=?", (int(year),)
  )
  rows = dict(c.fetchall())
  conn.close()
  return rows


def add_escrow_contribution(year, month, item, amount, note=""):
  conn = sqlite3.connect(DB_FILE)
  c = conn.cursor()
  c.execute(
      "INSERT INTO escrow_contributions (year, month, item, amount, note) "
      "VALUES (?, ?, ?, ?, ?)",
      (int(year), int(month), str(item), float(amount), str(note)),
  )
  conn.commit()
  conn.close()


def load_escrow_contributions(year):
  conn = sqlite3.connect(DB_FILE)
  df_esc = pd.read_sql_query(
      "SELECT * FROM escrow_contributions WHERE year=? ORDER BY month ASC,"
      " id ASC",
      conn,
      params=(int(year),),
  )
  conn.close()
  return df_esc


def to_excel_bytes(df):
  output = io.BytesIO()
  with pd.ExcelWriter(output, engine="openpyxl") as writer:
    export_df = df.copy()
    if not export_df.empty:
      export_df["date"] = export_df["date"].dt.strftime("%m/%d/%Y")
      export_df.columns = [
          "Transaction #",
          "Date",
          "Category",
          "Merchant Name",
          "Amount ($)",
      ]
    export_df.to_excel(writer, index=False, sheet_name="Expenses")
  return output.getvalue()


init_db()

# --- APP HEADER ---
st.title("💰 Personal & Group Expense Tracker")
st.caption(
    "Expenses only — each calendar month is calculated independently with no"
    " multi-month carry-over."
)

# --- 1. DATA ENTRY (Expenses Only, Auto-increment Transaction #) ---
next_tx = get_next_tx_number()
st.subheader("1. Record a New Expense")

with st.form("expense_form", clear_on_submit=True, enter_to_submit=True):
  col1, col2, col3, col4, col5 = st.columns(5)
  with col1:
    st.text_input(
        "Transaction # (Auto)",
        value=str(next_tx),
        disabled=True,
        help="Automatically increments like Excel row numbers.",
    )
  with col2:
    tx_date_str = st.text_input(
        "Date (MM/DD/YYYY)", value=date.today().strftime("%m/%d/%Y")
    )
  with col3:
    category = st.selectbox("Category", CATEGORIES)
  with col4:
    merchant = st.text_input("Merchant Name", placeholder="e.g., Walmart")
  with col5:
    amount = st.number_input("Amount ($)", min_value=0.0, step=1.0, format="%.2f")

  submitted = st.form_submit_button("➕ Save to Database")
  if submitted:
    if not merchant.strip() or amount <= 0:
      st.warning("Please fill in Merchant Name and an Amount greater than 0.")
    else:
      try:
        tx_date = datetime.strptime(tx_date_str.strip(), "%m/%d/%Y").date()
        new_id = add_expense(tx_date, category, merchant.strip(), amount)
        st.success(f"Saved transaction #{new_id}: {merchant} (${amount:,.2f})")
        st.rerun()
      except ValueError:
        st.error("Date must be in MM/DD/YYYY format (e.g., 12/30/2026).")

# --- 1B. UPLOAD EXCEL / CSV TO IMPORT (Manual Column Mapping) ---
with st.expander("📤 Import Excel (.xlsx) or CSV File into Database"):
  uploaded_file = st.file_uploader(
      "Choose an Excel or CSV file", type=["xlsx", "xls", "csv"]
  )
  if uploaded_file is not None:
    try:
      skip_rows = st.number_input(
          "Skip top rows (if table header is not on Row 1)",
          min_value=0,
          value=0,
          step=1,
      )
      if uploaded_file.name.endswith(".csv"):
        up_df = pd.read_csv(uploaded_file, skiprows=skip_rows)
      else:
        up_df = pd.read_excel(uploaded_file, skiprows=skip_rows)

      st.write(f"Preview of uploaded file ({len(up_df)} total rows):")
      st.dataframe(up_df.head(10), use_container_width=True)

      cols = list(up_df.columns)
      st.write("**Map your Excel columns to the database:**")
      m1, m2, m3, m4 = st.columns(4)
      with m1:
        c_date = st.selectbox("Date Column", cols)
      with m2:
        c_cat = st.selectbox("Category Column", ["(Default: Other)"] + cols)
      with m3:
        c_merch = st.selectbox("Merchant Name Column", cols)
      with m4:
        c_amt = st.selectbox("Amount ($) Column", cols)

      if st.button("📥 Add Mapped Rows to Database"):
        added = 0
        skipped = 0
        for _, r in up_df.iterrows():
          raw_amt_str = (
              str(r[c_amt]).replace("$", "").replace(",", "").strip()
          )
          raw_amt = pd.to_numeric(raw_amt_str, errors="coerce")
          raw_merch = str(r[c_merch]).strip()

          if (
              pd.isna(raw_amt)
              or raw_amt <= 0
              or not raw_merch
              or raw_merch.lower() == "nan"
          ):
            skipped += 1
            continue

          parsed_date = pd.to_datetime(r[c_date], errors="coerce")
          if pd.isna(parsed_date):
            skipped += 1
            continue

          raw_cat = (
              str(r[c_cat]).strip()
              if c_cat != "(Default: Other)" and pd.notna(r[c_cat])
              else "Other"
          )
          add_expense(parsed_date.date(), raw_cat, raw_merch, float(raw_amt))
          added += 1

        st.success(
            f"Successfully imported {added} row(s). Skipped {skipped} invalid"
            " or empty row(s)."
        )
        st.rerun()
    except Exception as e:
      st.error(f"Error reading file: {e}")

st.divider()

# --- LOAD DATA ---
df = load_data()

if df.empty:
  st.info(
      "No expenses recorded yet. Use the form above or upload an Excel/CSV file"
      " to get started!"
  )
else:
  # --- 2. MONTHLY SUMMARY & SPLIT CALCULATOR ---
  st.subheader("2. Monthly Summary & Split Calculator")
  ctrl1, ctrl2, ctrl3 = st.columns(3)
  today = date.today()
  with ctrl1:
    ref_date = st.date_input(
        "Select Month (any date in the month)",
        value=today,
        format="MM/DD/YYYY",
    )
  with ctrl2:
    num_people = st.number_input(
        "How many people to divide this month's expenses?",
        min_value=1,
        value=2,
        step=1,
    )
  with ctrl3:
    names_input = st.text_input(
        "Names (comma-separated)",
        value="Harry, Hang",
        help="Enter each person's name separated by a comma.",
    )

  ref_ts = pd.Timestamp(ref_date)
  curr_year, curr_month = ref_ts.year, ref_ts.month
  last_month_ts = ref_ts - pd.DateOffset(months=1)
  lm_year, lm_month = last_month_ts.year, last_month_ts.month
  ly_year = curr_year - 1

  # Strictly filter by full calendar month only
  curr_df = df[
      (df["date"].dt.year == curr_year) & (df["date"].dt.month == curr_month)
  ]
  last_month_df = df[
      (df["date"].dt.year == lm_year) & (df["date"].dt.month == lm_month)
  ]
  last_year_df = df[
      (df["date"].dt.year == ly_year) & (df["date"].dt.month == curr_month)
  ]

  curr_total = curr_df["amount"].sum()
  lm_total = last_month_df["amount"].sum()
  ly_total = last_year_df["amount"].sum()
  cost_per_person = curr_total / num_people

  # Parse custom names matching num_people
  raw_names = [n.strip() for n in names_input.split(",") if n.strip()]
  people_names = [
      raw_names[i] if i < len(raw_names) else f"Person {i + 1}"
      for i in range(int(num_people))
  ]

  # Pre-calculate Escrow (Property Tax + Home Insurance) for combined statement
  esc_year = int(curr_year)
  esc_month = int(curr_month)
  saved_est_top = get_annual_estimates(esc_year)
  escrow_annual_target = float(saved_est_top.get("Property Tax", 0.0)) + float(
      saved_est_top.get("Home Insurance", 0.0)
  )
  escrow_monthly_total = escrow_annual_target / 12.0
  escrow_per_person = escrow_monthly_total / num_people

  # Load total escrow contributed so far this year
  esc_df_top = load_escrow_contributions(esc_year)
  total_escrow_saved_ytd = (
      float(esc_df_top["amount"].sum()) if not esc_df_top.empty else 0.0
  )

  grand_total_month = curr_total + escrow_monthly_total
  grand_total_per_person = cost_per_person + escrow_per_person

  # Format line 1: each person's name & total owed (expenses + escrow)
  people_summary = " | ".join(
      [f"**{name}:** ${grand_total_per_person:,.2f}" for name in people_names]
  )

  st.info(
      f"**{ref_ts.strftime('%B %Y')} Summary (incl. Escrow):**"
      f" {people_summary}\n\n**Total Distribution / Escrow Saved So Far"
      f" ({esc_year}):** ${total_escrow_saved_ytd:,.2f}  |  **Year-End Target:**"
      f" ${escrow_annual_target:,.2f}"
  )

  curr_cat = curr_df.groupby("category")["amount"].sum()
  lm_cat = last_month_df.groupby("category")["amount"].sum()
  ly_cat = last_year_df.groupby("category")["amount"].sum()

  all_cats = sorted(
      set(CATEGORIES)
      | set(curr_cat.index)
      | set(lm_cat.index)
      | set(ly_cat.index)
  )
  inc_vs_lm = [
      f"{c} (+${curr_cat.get(c, 0.0) - lm_cat.get(c, 0.0):,.2f})"
      for c in all_cats
      if curr_cat.get(c, 0.0) > lm_cat.get(c, 0.0)
  ]
  inc_vs_ly = [
      f"{c} (+${curr_cat.get(c, 0.0) - ly_cat.get(c, 0.0):,.2f})"
      for c in all_cats
      if curr_cat.get(c, 0.0) > ly_cat.get(c, 0.0)
  ]

  s1, s2 = st.columns(2)
  with s1:
    if inc_vs_lm:
      st.warning(
          f"**Increased vs. Last Month ({last_month_ts.strftime('%b %Y')}):** "
          + ", ".join(inc_vs_lm)
      )
    else:
      st.success("**No categories increased** compared to last month.")
  with s2:
    if inc_vs_ly:
      st.warning(
          f"**Increased vs. Last Year ({ref_ts.strftime('%b')} {ly_year}):** "
          + ", ".join(inc_vs_ly)
      )
    else:
      st.success(
          "**No categories increased** compared to the same month last year."
      )

  # --- DETAILED CATEGORY COMPARISON TABLE ($ AND %) ---
  st.subheader("📊 Category Comparison (Full Month vs Full Month)")

  def calc_pct_str(curr, prev):
    if prev == 0:
      return "New" if curr > 0 else "0.0%"
    pct = ((curr - prev) / prev) * 100
    return f"{pct:+.1f}%"

  def calc_diff_str(curr, prev):
    diff = curr - prev
    return f"{diff:+,.2f}"

  comp_rows = []
  for c in all_cats:
    c_val = float(curr_cat.get(c, 0.0))
    lm_val = float(lm_cat.get(c, 0.0))
    ly_val = float(ly_cat.get(c, 0.0))
    comp_rows.append({
        "Category": c,
        f"{ref_ts.strftime('%b %Y')} ($)": round(c_val, 2),
        f"{last_month_ts.strftime('%b %Y')} ($)": round(lm_val, 2),
        "vs Last Month ($)": calc_diff_str(c_val, lm_val),
        "vs Last Month (%)": calc_pct_str(c_val, lm_val),
        f"{ref_ts.strftime('%b')} {ly_year} ($)": round(ly_val, 2),
        "vs Last Year ($)": calc_diff_str(c_val, ly_val),
        "vs Last Year (%)": calc_pct_str(c_val, ly_val),
    })

  comp_table_df = pd.DataFrame(comp_rows)
  st.dataframe(
      comp_table_df,
      use_container_width=True,
      hide_index=True,
      column_config={
          f"{ref_ts.strftime('%b %Y')} ($)": st.column_config.NumberColumn(
              format="$%.2f"
          ),
          f"{last_month_ts.strftime('%b %Y')} ($)": (
              st.column_config.NumberColumn(format="$%.2f")
          ),
          f"{ref_ts.strftime('%b')} {ly_year} ($)": (
              st.column_config.NumberColumn(format="$%.2f")
          ),
      },
  )

  st.divider()

  # --- 3 & 4. CHARTS ---
  chart_col1, chart_col2 = st.columns(2)
  with chart_col1:
    st.subheader(f"3. Category Allocation (%) - {ref_ts.strftime('%B %Y')}")
    if curr_total > 0:
      pie_df = curr_cat.reset_index()
      pie_df.columns = ["Category", "Amount"]
      pie_df["Percentage"] = (pie_df["Amount"] / curr_total * 100).round(1)
      pie_chart = (
          alt.Chart(pie_df)
          .mark_arc(innerRadius=50)
          .encode(
              theta=alt.Theta(field="Amount", type="quantitative"),
              color=alt.Color(field="Category", type="nominal"),
              tooltip=[
                  "Category",
                  alt.Tooltip("Amount:Q", format="$,.2f"),
                  alt.Tooltip("Percentage:Q", format=".1f"),
              ],
          )
          .properties(height=350)
      )
      st.altair_chart(pie_chart, use_container_width=True)
    else:
      st.write(f"No expenses recorded in {ref_ts.strftime('%B %Y')} yet.")

  with chart_col2:
    st.subheader("4. Monthly Spending Comparison")
    comp_df = pd.DataFrame({
        "Period": [
            f"Last Year ({ref_ts.strftime('%b')} {ly_year})",
            f"Last Month ({last_month_ts.strftime('%b %Y')})",
            f"Selected ({ref_ts.strftime('%b %Y')})",
        ],
        "Total Expense": [ly_total, lm_total, curr_total],
    })
    bar_chart = (
        alt.Chart(comp_df)
        .mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
        .encode(
            x=alt.X("Period:N", sort=None, title=""),
            y=alt.Y("Total Expense:Q", title="Total ($)"),
            color=alt.Color("Period:N", legend=None),
            tooltip=["Period", alt.Tooltip("Total Expense:Q", format="$,.2f")],
        )
        .properties(height=350)
    )
    st.altair_chart(bar_chart, use_container_width=True)

  st.divider()

  # --- ANNUAL ESCROW TRACKER (PROPERTY TAX & HOME INSURANCE) ---
  st.subheader("🏠 Annual Escrow Tracker (Property Tax & Home Insurance)")
  saved_est = get_annual_estimates(esc_year)

  with st.expander(f"⚙️ Set Annual Estimates for {esc_year}"):
    e_col1, e_col2, e_col3 = st.columns([2, 2, 1])
    with e_col1:
      tax_est = st.number_input(
          "Property Tax Estimate ($/year)",
          min_value=0.0,
          value=float(saved_est.get("Property Tax", 0.0)),
          step=100.0,
          format="%.2f",
      )
    with e_col2:
      ins_est = st.number_input(
          "Home Insurance Estimate ($/year)",
          min_value=0.0,
          value=float(saved_est.get("Home Insurance", 0.0)),
          step=50.0,
          format="%.2f",
      )
    with e_col3:
      st.write("")
      st.write("")
      if st.button("Save Estimates"):
        save_annual_estimate(esc_year, "Property Tax", tax_est)
        save_annual_estimate(esc_year, "Home Insurance", ins_est)
        st.success(f"Saved {esc_year} estimates!")
        st.rerun()

  esc_df = load_escrow_contributions(esc_year)
  saved_est = get_annual_estimates(esc_year)

  summary_rows = []
  total_est = 0.0
  total_monthly = 0.0
  total_per_person = 0.0
  total_saved_now = 0.0

  for item in ESCROW_ITEMS:
    est_val = float(saved_est.get(item, 0.0))
    monthly_target = est_val / 12.0
    per_person_monthly = monthly_target / num_people
    saved_so_far = (
        float(esc_df[esc_df["item"] == item]["amount"].sum())
        if not esc_df.empty
        else 0.0
    )
    remaining = max(est_val - saved_so_far, 0.0)
    pct_done = (saved_so_far / est_val * 100.0) if est_val > 0 else 0.0

    total_est += est_val
    total_monthly += monthly_target
    total_per_person += per_person_monthly
    total_saved_now += saved_so_far

    summary_rows.append({
        "Item": item,
        f"{esc_year} Estimate ($)": est_val,
        "Monthly Target ($)": monthly_target,
        f"Per Person / Month ({num_people} ppl)": per_person_monthly,
        "Saved So Far ($)": saved_so_far,
        "Remaining ($)": remaining,
        "Progress": f"{pct_done:.1f}%",
    })

  summary_rows.append({
      "Item": "TOTAL",
      f"{esc_year} Estimate ($)": total_est,
      "Monthly Target ($)": total_monthly,
      f"Per Person / Month ({num_people} ppl)": total_per_person,
      "Saved So Far ($)": total_saved_now,
      "Remaining ($)": max(total_est - total_saved_now, 0.0),
      "Progress": (
          f"{(total_saved_now / total_est * 100.0):.1f}%"
          if total_est > 0
          else "0.0%"
      ),
  })

  st.dataframe(
      pd.DataFrame(summary_rows),
      use_container_width=True,
      hide_index=True,
      column_config={
          f"{esc_year} Estimate ($)": st.column_config.NumberColumn(
              format="$%.2f"
          ),
          "Monthly Target ($)": st.column_config.NumberColumn(format="$%.2f"),
          f"Per Person / Month ({num_people} ppl)": (
              st.column_config.NumberColumn(format="$%.2f")
          ),
          "Saved So Far ($)": st.column_config.NumberColumn(format="$%.2f"),
          "Remaining ($)": st.column_config.NumberColumn(format="$%.2f"),
      },
  )

  st.info(
      f"**Escrow for {ref_ts.strftime('%B %Y')}:** Everyone needs to set aside"
      f" **${total_per_person:,.2f}** this month (Total monthly target:"
      f" ${total_monthly:,.2f}). **Currently saved in {esc_year}:"
      f" ${total_saved_now:,.2f}** / ${total_est:,.2f}."
  )

  with st.expander("➕ Record Monthly Contribution to Escrow Fund"):
    with st.form("escrow_contrib_form", clear_on_submit=True):
      ec1, ec2, ec3, ec4 = st.columns([1.2, 1.5, 1.2, 2])
      with ec1:
        c_month = st.number_input(
            "Month (1-12)", min_value=1, max_value=12, value=esc_month, step=1
        )
      with ec2:
        c_item = st.selectbox("Item", ESCROW_ITEMS)
      with ec3:
        c_amt = st.number_input(
            "Amount Collected ($)",
            min_value=0.0,
            value=round(total_monthly / 2, 2),
            step=10.0,
            format="%.2f",
        )
      with ec4:
        c_note = st.text_input("Note (optional)", placeholder="e.g., Dec share")
      if st.form_submit_button("💾 Save Contribution"):
        if c_amt > 0:
          add_escrow_contribution(esc_year, c_month, c_item, c_amt, c_note)
          st.success(f"Saved ${c_amt:,.2f} to {c_item} (Month {c_month})!")
          st.rerun()
        else:
          st.warning("Amount must be greater than 0.")

  # --- EDIT / DELETE ESCROW CONTRIBUTIONS ---
  if not esc_df.empty:
    with st.expander(f"📋 View, Edit & Delete {esc_year} Escrow Contributions"):
      esc_edit_view = esc_df[["id", "month", "item", "amount", "note"]].copy()
      esc_edit_view.columns = ["ID", "Month", "Item", "Amount ($)", "Note"]

      edited_esc = st.data_editor(
          esc_edit_view,
          num_rows="dynamic",
          use_container_width=True,
          hide_index=True,
          column_config={
              "ID": st.column_config.NumberColumn("ID", disabled=True),
              "Month": st.column_config.NumberColumn(
                  "Month", min_value=1, max_value=12, step=1, required=True
              ),
              "Item": st.column_config.SelectboxColumn(
                  "Item", options=ESCROW_ITEMS, required=True
              ),
              "Amount ($)": st.column_config.NumberColumn(
                  "Amount ($)", min_value=0.0, format="%.2f", required=True
              ),
          },
          key="escrow_editor",
      )

      if st.button("💾 Save Escrow Changes"):
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("DELETE FROM escrow_contributions WHERE year=?", (esc_year,))
        for _, r in edited_esc.iterrows():
          if pd.isna(r["Amount ($)"]) or float(r["Amount ($)"]) <= 0:
            continue
          c.execute(
              "INSERT INTO escrow_contributions (year, month, item, amount,"
              " note) VALUES (?, ?, ?, ?, ?)",
              (
                  esc_year,
                  int(r["Month"]),
                  str(r["Item"]),
                  float(r["Amount ($)"]),
                  "" if pd.isna(r["Note"]) else str(r["Note"]),
              ),
          )
        conn.commit()
        conn.close()
        st.success("Escrow contributions updated!")
        st.rerun()

  st.divider()

  # --- BOTTOM: ALL RECORDED EXPENSES (FILTER, SORT, EDIT & DELETE) ---
  st.subheader("📋 All Recorded Expenses (Filter, Sort, Edit & Delete)")

  f1, f2, f3, f4, f5 = st.columns([1.2, 1.4, 1.4, 1.2, 1])
  with f1:
    available_months = sorted(
        df["date"].dropna().dt.strftime("%Y-%m").unique().tolist(), reverse=True
    )
    sel_month = st.selectbox("Filter Month", ["All"] + available_months)
  with f2:
    all_db_cats = sorted(set(CATEGORIES) | set(df["category"].dropna().unique()))
    sel_cats = st.multiselect("Filter Category", all_db_cats, default=[])
  with f3:
    search_text = st.text_input(
        "Search Merchant", placeholder="e.g., Walmart"
    ).strip()
  with f4:
    sort_col = st.selectbox(
        "Sort by",
        ["Transaction #", "Date", "Category", "Merchant Name", "Amount ($)"],
    )
  with f5:
    sort_order = st.selectbox("Order", ["Ascending", "Descending"])

  filtered_df = df.copy()
  if sel_month != "All":
    filtered_df = filtered_df[
        filtered_df["date"].dt.strftime("%Y-%m") == sel_month
    ]
  if sel_cats:
    filtered_df = filtered_df[filtered_df["category"].isin(sel_cats)]
  if search_text:
    filtered_df = filtered_df[
        filtered_df["merchant"]
        .astype(str)
        .str.contains(search_text, case=False, na=False)
    ]

  col_map_sort = {
      "Transaction #": "transaction_number",
      "Date": "date",
      "Category": "category",
      "Merchant Name": "merchant",
      "Amount ($)": "amount",
  }
  filtered_df = filtered_df.sort_values(
      by=col_map_sort[sort_col], ascending=(sort_order == "Ascending")
  )

  st.caption(
      f"Showing **{len(filtered_df)}** of **{len(df)}** record(s) | Filtered"
      f" Total: **${filtered_df['amount'].sum():,.2f}**. Double-click any cell"
      " to **edit**, or select a row and press **Delete** to remove it."
  )

  edit_df = filtered_df.copy()
  edit_df["date"] = edit_df["date"].dt.strftime("%m/%d/%Y")
  edit_df.columns = [
      "Transaction #",
      "Date",
      "Category",
      "Merchant Name",
      "Amount ($)",
  ]

  edited_result = st.data_editor(
      edit_df,
      num_rows="dynamic",
      use_container_width=True,
      hide_index=True,
      column_config={
          "Transaction #": st.column_config.NumberColumn(
              "Transaction #", format="%d", disabled=True
          ),
          "Category": st.column_config.SelectboxColumn(
              "Category", options=all_db_cats, required=True
          ),
          "Amount ($)": st.column_config.NumberColumn(
              "Amount ($)", min_value=0.0, format="%.2f", required=True
          ),
      },
      key="db_editor",
  )

  b1, b2, b3 = st.columns([1.2, 1.5, 1.5])
  with b1:
    if st.button("💾 Save Changes to Database"):
      sync_filtered_changes(edit_df, edited_result)
      st.success("Database updated successfully!")
      st.rerun()
  with b2:
    st.download_button(
        label="📥 Download Filtered View (.xlsx)",
        data=to_excel_bytes(filtered_df),
        file_name="expenses_filtered.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
  with b3:
    st.download_button(
        label="📥 Download All Data (.xlsx)",
        data=to_excel_bytes(df),
        file_name="expenses_all.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
