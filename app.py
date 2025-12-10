import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from io import BytesIO
import time
from datetime import datetime
from PIL import Image
import re

st.title("Selection sheet processor (Multi-company)")

# آماده‌سازی session_state
if "status" not in st.session_state:
    st.session_state.status = {}
if "start_times" not in st.session_state:
    st.session_state.start_times = {}
if "operator_name" not in st.session_state:
    st.session_state.operator_name = ""
if "pending_reason" not in st.session_state:
    st.session_state.pending_reason = None
if "manager_confirmed" not in st.session_state:
    st.session_state.manager_confirmed = False
if "manager_info" not in st.session_state:
    st.session_state.manager_info = {}
if "files" not in st.session_state:
    st.session_state.files = []  # هر آیتم: {"name": company_name, "data": bytes}

# مرحله اول: مدیر
if not st.session_state.manager_confirmed:
    uploaded_files = st.file_uploader(
        "📂 آپلود فایل‌های اکسل شرکت‌ها",
        type=["xlsx"],
        accept_multiple_files=True
    )

    company_list = []
    prepared_files = []
    if uploaded_files:
        for f in uploaded_files:
            company_name = f.name.split(".")[0]
            company_list.append(company_name)
            file_bytes = f.getvalue()
            prepared_files.append({"name": company_name, "data": file_bytes})
            st.write(f"✅ فایل {f.name} مربوط به شرکت {company_name} بارگذاری شد.")

    company = ", ".join(company_list)
    date_input = st.date_input("📅 تاریخ گزارش", value=datetime.now().date())
    manager_name = st.text_input("👤 نام مدیر", value="Soroush")

    if st.button("✅ تأیید مدیر"):
        st.session_state.manager_info = {
            "company": company,
            "date": str(date_input),
            "manager": manager_name,
            "agreement": f"این فایل‌ها توسط مدیر {manager_name} بررسی و تأیید شدند. شرکت‌ها: {company} | تاریخ: {date_input}"
        }
        st.session_state.manager_confirmed = True
        st.session_state.files = prepared_files
        st.rerun()

# مرحله دوم: اپراتور
else:
    total_items = 0

    for f in st.session_state.files:
        company_name = f["name"]
        data_bytes = f["data"]

        # خواندن دیتا برای pandas
        df = pd.read_excel(BytesIO(data_bytes), dtype=str)
        df.columns = [c.strip() for c in df.columns]
        required_cols = ["Supplier article", "Sticker", "Photo", "Brand", "Name"]
        missing = [c for c in required_cols if c not in df.columns]
        if missing:
            st.error(f"ستون‌های لازم در فایل شرکت {company_name} موجود نیست: {missing}")
            continue

        df_sel = df[required_cols].copy()
        df_sel["Company"] = company_name
        total_items += len(df_sel)

        # خواندن عکس‌ها از اکسل با openpyxl
        try:
            wb = load_workbook(BytesIO(data_bytes))
            ws = wb.active
            images = getattr(ws, "_images", [])
        except Exception:
            images = []

        for idx, row in df_sel.iterrows():
            if (company_name, idx) in st.session_state.status:
                continue

            st.subheader(f"🔹 آیتم {idx+1} | شرکت: {row['Company']}")
            col1, col2 = st.columns([1, 2])

            # نمایش عکس (اگر موجود است)
            if images and idx < len(images):
                try:
                    if hasattr(images[idx], "_data"):
                        img_bytes = images[idx]._data()
                    else:
                        img_bytes = None

                    if img_bytes:
                        image = Image.open(BytesIO(img_bytes)).convert("RGB")
                        col1.image(image, caption="Photo", width=220)
                    else:
                        col1.warning("نمایش عکس امکان‌پذیر نیست.")
                except Exception:
                    col1.warning("نمایش عکس امکان‌پذیر نیست.")
            else:
                col1.warning("عکس موجود نیست.")

            # نمایش Name با عدد ابتدای قبل از * بزرگ‌تر (یک یا دو رقمی)
            name_value = str(row.get('Name', ''))
            # الگو: شروع با 1-2 رقم سپس *
            m = re.match(r"^(\d{1,2})\*(.*)$", name_value)
            if m:
                prefix = m.group(1) + "*"
                rest_name = m.group(2)
                col2.markdown(
                    f"<h3>📦 Name: "
                    f"<span style='font-size:36px; font-weight:bold; color:#1976d2;'>{prefix}</span>"
                    f"{rest_name}</h3>",
                    unsafe_allow_html=True
                )
            else:
                col2.markdown(f"<h3>📦 Name: {name_value}</h3>", unsafe_allow_html=True)

            # نمایش Supplier article
            supplier_article = str(row.get('Supplier article', ''))
            col2.markdown(f"<h4>Supplier article: {supplier_article}</h4>", unsafe_allow_html=True)

            # نمایش Sticker با چهار رقم پایانی بزرگ‌تر و قرمز
            sticker = str(row.get('Sticker', ''))
            if len(sticker) >= 4:
                last4 = sticker[-4:]
                first_part = sticker[:-4]
            else:
                last4 = sticker
                first_part = ""
            col2.markdown(
                f"<h4>Sticker: {first_part}"
                f"<span style='font-size:36px; font-weight:bold; color:#d32f2f;'>{last4}</span>"
                f"</h4>",
                unsafe_allow_html=True
            )

            # سایر اطلاعات
            photo_id = str(row.get('Photo', ''))
            brand_val = str(row.get('Brand', ''))
            col2.markdown(f"<h4>Photo ID: {photo_id}</h4>", unsafe_allow_html=True)
            col2.markdown(f"<h4>Brand: {brand_val}</h4>", unsafe_allow_html=True)

            # زمان شروع بررسی آیتم
            if (company_name, idx) not in st.session_state.start_times:
                st.session_state.start_times[(company_name, idx)] = time.time()

            # دکمه‌ها
            colA, colB = st.columns(2)
            if colA.button("✅ Completed", key=f"comp_{company_name}_{idx}"):
                elapsed = time.time() - st.session_state.start_times[(company_name, idx)]
                st.session_state.status[(company_name, idx)] = {
                    "Item": idx + 1,
                    "Company": row["Company"],
                    "Name": name_value,
                    "Supplier article": supplier_article,
                    "Sticker": sticker,
                    "Photo": photo_id,
                    "Brand": brand_val,
                    "Status": "Completed",
                    "Duration_sec": round(elapsed, 2),
                    "Description": ""
                }
                st.rerun()

            if colB.button("❌ Not Completed", key=f"notcomp_{company_name}_{idx}"):
                st.session_state.pending_reason = (company_name, idx)
                st.rerun()

            if st.session_state.pending_reason == (company_name, idx):
                reason = st.selectbox(
                    "Reason",
                    ["عدم موجودی در انبار", "عدم وجود یا صحت استیکر", "توضیحات اپراتور"],
                    key=f"reason_{company_name}_{idx}"
                )
                extra_note = ""
                if reason == "توضیحات اپراتور":
                    extra_note = st.text_input("✍️ توضیحات اپراتور", key=f"note_{company_name}_{idx}")

                if st.button("ثبت دلیل", key=f"save_{company_name}_{idx}"):
                    elapsed = time.time() - st.session_state.start_times[(company_name, idx)]
                    description = reason if reason != "توضیحات اپراتور" else extra_note
                    st.session_state.status[(company_name, idx)] = {
                        "Item": idx + 1,
                        "Company": row["Company"],
                        "Name": name_value,
                        "Supplier article": supplier_article,
                        "Sticker": sticker,
                        "Photo": photo_id,
                        "Brand": brand_val,
                        "Status": "Not Completed",
                        "Duration_sec": round(elapsed, 2),
                        "Description": description
                    }
                    st.session_state.pending_reason = None
                    st.rerun()

    # وقتی همه آیتم‌ها بررسی شدند
    if st.session_state.status and len(st.session_state.status) == total_items:
        st.success("🎉 همه آیتم‌ها بررسی شدند!")

        status_df = pd.DataFrame.from_dict(st.session_state.status, orient="index")
        status_df = status_df.sort_values(["Company", "Item"])

        st.subheader("📊 گزارش وضعیت آیتم‌ها")
        st.dataframe(status_df)

        st.markdown("---")

        # فرم اپراتور
        operator_name = st.text_input("👤 نام اپراتور", value=st.session_state.operator_name)
        st.session_state.operator_name = operator_name

        if operator_name and st.button("✍️ تأیید اپراتور"):
            finalized_df = status_df.copy()
            finalized_df["Operator"] = operator_name
            finalized_df["Report time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            output = BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                # Agreement مدیر بالای شیت
                manager_df = pd.DataFrame({
                    "Manager Agreement": [st.session_state.manager_info.get("agreement", "")],
                    "Company": [st.session_state.manager_info.get("company", "")],
                    "Date": [st.session_state.manager_info.get("date", "")],
                    "Manager": [st.session_state.manager_info.get("manager", "")]
                })
                manager_df.to_excel(writer, sheet_name="Report", index=False, startrow=0)

                # جدول اصلی
                finalized_df.to_excel(writer, sheet_name="Report", index=False, startrow=5)

                # Agreement اپراتور انتهای شیت
                operator_agreement_text = (
                    f"این گزارش توسط اپراتور {operator_name} بررسی و تأیید شد. "
                    f"اپراتور مسئولیت کامل صحت بسته‌بندی و برچسب‌گذاری را می‌پذیرد."
                )
                operator_df = pd.DataFrame({
                    "Operator Agreement": [operator_agreement_text]
                })
                operator_df.to_excel(writer, sheet_name="Report", index=False, startrow=len(finalized_df) + 8)

            output.seek(0)
            st.download_button(
                label="📥 دانلود گزارش اکسل",
                data=output.getvalue(),
                file_name="packing_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
