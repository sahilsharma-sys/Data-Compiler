import streamlit as st
import pandas as pd
import plotly.express as px
import io

st.set_page_config(page_title="📦 Smart Order Compiler", layout="wide")
st.title("📁 Smart Order Compiler")

pd.options.mode.chained_assignment = None  # hide SettingWithCopyWarning

def read_excel_smart(file, sheet):
    df_raw = pd.read_excel(file, sheet_name=sheet, header=None)
    if df_raw.iloc[0].isnull().all() and df_raw.iloc[1].isnull().all():
        return pd.read_excel(file, sheet_name=sheet, skiprows=2)
    elif df_raw.iloc[0].isnull().all():
        return pd.read_excel(file, sheet_name=sheet, skiprows=1)
    else:
        return pd.read_excel(file, sheet_name=sheet)

uploaded_files = st.file_uploader("📤 Upload Excel/CSV files", type=["xlsx", "csv"], accept_multiple_files=True)

if uploaded_files:
    all_data = []
    sheet_selections = {}

    for file in uploaded_files:
        if file.name.endswith(".csv"):
            try:
                df = pd.read_csv(file)
                df["Source File"] = file.name
                all_data.append(df)
                with st.expander(f"🔍 Preview: {file.name}"):
                    st.dataframe(df.head(), use_container_width=True)
            except Exception as e:
                st.warning(f"⚠️ Could not read {file.name}: {e}")
        else:
            try:
                excel = pd.ExcelFile(file)
                default_sheets = [s for s in excel.sheet_names if 'freight' in s.lower()]
                st.markdown(f"### 📑 Select sheets from: `{file.name}`")
                selected_sheets = st.multiselect(
                    f"Choose worksheet(s) from `{file.name}`",
                    options=excel.sheet_names,
                    default=default_sheets or [excel.sheet_names[0]],
                    key=file.name
                )
                sheet_selections[file.name] = selected_sheets

                for sheet in selected_sheets:
                    try:
                        df = read_excel_smart(excel, sheet)
                        df["Source File"] = file.name
                        df["Sheet Name"] = sheet
                        all_data.append(df)
                        with st.expander(f"🔍 Preview: {file.name} → {sheet}"):
                            st.dataframe(df.head(), use_container_width=True)
                    except Exception as e:
                        st.warning(f"⚠️ Could not read `{sheet}` from `{file.name}`: {e}")
            except Exception as e:
                st.warning(f"⚠️ Could not open Excel file {file.name}: {e}")

    if not all_data:
        st.warning("⚠️ No data selected to compile.")
    else:
        df = pd.concat(all_data, ignore_index=True).fillna("")

        # Extract Status from Column G (index 6) if available
        if df.shape[1] >= 7:
            df["Status"] = df.iloc[:, 6]

        # Smart column detection
        date_cols = [col for col in df.columns if any(x in col.lower() for x in ["date", "created", "order"])]
        courier_col = next((col for col in ["Courier Parent", "Courier", "Courier Partner"] if col in df.columns), None)
        client_col = next((col for col in ["Client Name", "Brand", "Client"] if col in df.columns), None)

        # Sidebar filters
        with st.sidebar.expander("📅 Date Filter", expanded=True):
            if date_cols:
                date_col = date_cols[0]
                df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
                min_date, max_date = df[date_col].min(), df[date_col].max()
                start_date, end_date = st.date_input("Select Date Range", [min_date, max_date])
                if start_date and end_date:
                    df = df[(df[date_col] >= pd.to_datetime(start_date)) & (df[date_col] <= pd.to_datetime(end_date))]
            else:
                st.info("ℹ️ No date column found.")

        with st.sidebar.expander("📦 Status Filter", expanded=False):
            if "Status" in df.columns:
                status_options = df["Status"].dropna().unique().tolist()
                selected_statuses = st.multiselect("Select Status(es)", options=status_options, default=status_options)
                df = df[df["Status"].isin(selected_statuses)]

        st.success("✅ Files combined and filtered successfully!")

        # 📥 Download Excel
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='FilteredData')

        with st.container():
            st.markdown("### ⬇️ Download Compiled Data")
            st.download_button(
                label="📥 Download Excel File",
                data=output.getvalue(),
                file_name="Filtered_Orders.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        # 🧠 Smart Summary
        st.subheader("🧠 Smart Summary")
        try:
            total_orders = len(df)
            status_col = "Status"
            df[status_col] = df[status_col].astype(str).str.lower()

            delivered_count = df[df[status_col].str.contains("delivered")].shape[0]
            cancel_count = df[df[status_col].str.contains("cancel")].shape[0]
            rto_delivered_count = df[df[status_col].str.contains("rto")].shape[0]

            delivered_pct = (delivered_count / total_orders * 100) if total_orders else 0
            cancel_pct = (cancel_count / total_orders * 100) if total_orders else 0
            rto_pct = (rto_delivered_count / total_orders * 100) if total_orders else 0

            month_name = df[date_col].dt.strftime('%B %Y').mode()[0] if date_cols else "All Time"
            top_client = df[client_col].mode()[0].title() if client_col else "N/A"
            top_courier = df[courier_col].mode()[0].title() if courier_col else "N/A"

            st.markdown(f"""
            | 📅 **Month**             | {month_name} |
            |--------------------------|--------------|
            | 📦 **Total Orders**      | {total_orders:,} |
            | ✅ **Delivered %**       | {delivered_pct:.2f}% |
            | ❌ **Cancelled %**       | {cancel_pct:.2f}% |
            | 🔁 **RTO Delivered**     | {rto_delivered_count:,} |
            | 📉 **RTO %**             | {rto_pct:.2f}% |
            | 👤 **Top Client**        | {top_client} |
            | 🚚 **Top Courier**       | {top_courier} |
            """, unsafe_allow_html=True)

        except Exception as e:
            st.warning(f"⚠️ Smart summary unavailable: {e}")

        # 🔹 Quick Metrics
        st.subheader("🔍 Quick Summary")
        col1, col2, col3 = st.columns(3)
        col1.metric("📦 Total Orders", len(df))
        if client_col:
            col2.metric("👥 Unique Clients", df[client_col].nunique())
        if "Pincode" in df.columns:
            col3.metric("📍 Unique Pincodes", df["Pincode"].nunique())

        # 📋 Compiled Table
        st.subheader("📋 Compiled Order Data")
        st.dataframe(df, use_container_width=True)

        # 📊 Charts
        if "Status" in df.columns and not df["Status"].dropna().empty:
            st.markdown("### 📦 Status-wise Distribution")
            status_counts = df["Status"].value_counts().reset_index()
            status_counts.columns = ["Status", "Orders"]
            fig_status = px.bar(status_counts, x="Status", y="Orders", color="Status", text="Orders")
            st.plotly_chart(fig_status, use_container_width=True)

        if client_col and not df[client_col].dropna().empty:
            st.markdown("### 👥 Client-wise Order Volume")
            client_counts = df[client_col].value_counts().reset_index()
            client_counts.columns = ["Client Name", "Orders"]
            fig_client = px.bar(client_counts, x="Client Name", y="Orders", color="Client Name", text="Orders")
            st.plotly_chart(fig_client, use_container_width=True)

            st.markdown("### 🏆 Top Clients by Volume")
            top_clients = client_counts.head(10)
            fig_top = px.bar(top_clients, x="Client Name", y="Orders", color="Client Name", text="Orders")
            st.plotly_chart(fig_top, use_container_width=True)

else:
    st.info("📤 Upload Excel/CSV files to begin.")
