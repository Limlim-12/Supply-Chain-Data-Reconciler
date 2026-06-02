from fastapi import FastAPI, UploadFile, File, HTTPException, Form
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
import numpy as np
import io
import json
import os
import sqlite3
import base64
import logging
import re
from openpyxl.styles import PatternFill, Font

app = FastAPI(title="Audit Compiler API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

HISTORY_FILE = "audit_history.json"
DB_FILE = "supply_chain_memory.db"


# --- Phase 1: Smart Store ID Scanner (Strict & Loose) ---
def clean_store_id(text, strict=False):
    text = str(text).strip()
    if text.lower() in ["nan", "none", ""]:
        return np.nan

    if strict:
        st_match = re.search(r"(?i)^st[-_ ]?0*(\d+)$", text)
        if st_match:
            return int(st_match.group(1))
        if text.isdigit():
            return int(text)
        return np.nan
    else:
        st_match = re.search(r"(?i)st[a-z]*[-_ ]?0*(\d+)", text)
        if st_match:
            return int(st_match.group(1))
        start_match = re.search(r"^0*(\d+)[ -]", text)
        if start_match:
            return int(start_match.group(1))
        long_match = re.search(r"(?<!\d)0*(\d{3,5})(?!\d)", text)
        if long_match:
            return int(long_match.group(1))
        if text.isdigit():
            return int(text)
        return np.nan


# --- Phase 1: Aggressive Serial Cleaner ---
def clean_serial(text):
    if pd.isna(text):
        return ""
    cleaned = str(text).strip().replace(" ", "").upper()
    if cleaned.lower() in ["nan", "none", "", "NA"]:
        return ""
    if cleaned.endswith(".0"):
        cleaned = cleaned[:-2]
    return cleaned


@app.post("/api/process-audit")
async def process_audit(
    atis_file: UploadFile = File(...),
    sc_file: UploadFile = File(...),
    target_month: str = Form("ALL"),
    target_year: str = Form("ALL"),
    strict_match: str = Form("true"),
):
    try:
        is_strict = strict_match.lower() == "true"

        atis_content = await atis_file.read()
        sc_content = await sc_file.read()

        atis_df = pd.read_csv(io.BytesIO(atis_content), dtype=str)
        if sc_file.filename.endswith(".csv"):
            new_sc_df = pd.read_csv(io.BytesIO(sc_content), dtype=str)
        else:
            new_sc_df = pd.read_excel(io.BytesIO(sc_content), dtype=str)

        atis_df.columns = [str(c).strip() for c in atis_df.columns]
        atis_df = atis_df[
            [c for c in atis_df.columns if c != "" and "unnamed" not in c.lower()]
        ]

        new_sc_df.columns = [str(c).strip() for c in new_sc_df.columns]
        new_sc_df = new_sc_df[
            [c for c in new_sc_df.columns if c != "" and "unnamed" not in c.lower()]
        ]

        host_col = "HOST" if "HOST" in atis_df.columns else atis_df.columns[0]
        atis_df["Store_Num"] = pd.to_numeric(
            atis_df[host_col].apply(lambda x: clean_store_id(x, strict=is_strict)),
            errors="coerce",
        )

        id_col = (
            "STORE ID / NAME"
            if "STORE ID / NAME" in new_sc_df.columns
            else new_sc_df.columns[0]
        )
        new_sc_df = new_sc_df.dropna(subset=[id_col]).copy()

        new_sc_df["Store_Num"] = pd.to_numeric(
            new_sc_df[id_col].apply(lambda x: clean_store_id(x, strict=False)),
            errors="coerce",
        )

        # FIXED: dayfirst=False enforces MM/DD/YYYY for input
        new_sc_df["DATE LAST AUDITED"] = pd.to_datetime(
            new_sc_df.get("DATE LAST AUDITED", np.nan), dayfirst=False, errors="coerce"
        )
        new_sc_df = new_sc_df.dropna(subset=["Store_Num", "DATE LAST AUDITED"]).copy()

        conn = sqlite3.connect(DB_FILE)
        try:
            historical_sc = pd.read_sql("SELECT * FROM sc_memory", conn)
            historical_sc["DATE LAST AUDITED"] = pd.to_datetime(
                historical_sc["DATE LAST AUDITED"], errors="coerce"
            )
            historical_sc["Store_Num"] = pd.to_numeric(
                historical_sc["Store_Num"], errors="coerce"
            )
        except:
            historical_sc = pd.DataFrame()

        combined_sc = pd.concat([historical_sc, new_sc_df], ignore_index=True)

        if "TICKET #" in combined_sc.columns:
            combined_sc["TICKET_CLEAN_FOR_DEDUP"] = combined_sc["TICKET #"].astype(str)
            combined_sc = combined_sc.drop_duplicates(
                subset=["Store_Num", "DATE LAST AUDITED", "TICKET_CLEAN_FOR_DEDUP"],
                keep="last",
            ).copy()
            combined_sc = combined_sc.drop(columns=["TICKET_CLEAN_FOR_DEDUP"])
        else:
            combined_sc = combined_sc.drop_duplicates(
                subset=["Store_Num", "DATE LAST AUDITED"], keep="last"
            ).copy()

        combined_sc.astype(str).to_sql(
            "sc_memory", conn, if_exists="replace", index=False
        )
        conn.close()

        try:
            if target_year.upper() != "ALL" and target_month.upper() != "ALL":
                target_date_cutoff = pd.to_datetime(
                    f"{target_year}-{target_month}-01"
                ) + pd.offsets.MonthEnd(0)
                combined_sc_filtered = combined_sc[
                    combined_sc["DATE LAST AUDITED"] <= target_date_cutoff
                ].copy()
            elif target_year.upper() != "ALL" and target_month.upper() == "ALL":
                target_date_cutoff = pd.to_datetime(f"{target_year}-12-31")
                combined_sc_filtered = combined_sc[
                    combined_sc["DATE LAST AUDITED"] <= target_date_cutoff
                ].copy()
            else:
                combined_sc_filtered = combined_sc.copy()
        except:
            combined_sc_filtered = combined_sc.copy()

        sc_latest = (
            combined_sc_filtered.sort_values(by="DATE LAST AUDITED")
            .drop_duplicates(subset=["Store_Num"], keep="last")
            .copy()
        )

        sc_latest["Clean_Modem_1"] = ""
        sc_latest["Clean_Modem_2"] = ""
        modem_cols = [
            c
            for c in sc_latest.columns
            if "MODEM" in c.upper() and "CLEAN" not in c.upper()
        ]

        def extract_modems(row):
            serials = []
            for col in modem_cols:
                val = str(row.get(col, ""))
                parts = [
                    clean_serial(m)
                    for m in val.replace("|", "/").split("/")
                    if clean_serial(m)
                ]
                serials.extend(parts)
            m1 = serials[0] if len(serials) > 0 else ""
            m2 = serials[1] if len(serials) > 1 else ""
            return pd.Series([m1, m2])

        if modem_cols:
            sc_latest[["Clean_Modem_1", "Clean_Modem_2"]] = sc_latest.apply(
                extract_modems, axis=1
            )

        if "MIKROTIK SERIALS" in sc_latest.columns:
            sc_latest["MIKROTIK SERIALS"] = sc_latest["MIKROTIK SERIALS"].apply(
                clean_serial
            )

        winning_serials = {}

        for idx, row in sc_latest.iterrows():
            store_num = row["Store_Num"]
            audit_date = pd.to_datetime(row["DATE LAST AUDITED"], errors="coerce")

            serials_to_check = [
                row.get("Clean_Modem_1", ""),
                row.get("Clean_Modem_2", ""),
                row.get("MIKROTIK SERIALS", ""),
            ]
            for serial in serials_to_check:
                serial = str(serial).strip()
                if serial and serial.upper() not in ["", "NAN", "NONE"]:
                    if serial in winning_serials:
                        if pd.notna(audit_date) and pd.notna(
                            winning_serials[serial]["date"]
                        ):
                            if audit_date > winning_serials[serial]["date"]:
                                winning_serials[serial] = {
                                    "store": store_num,
                                    "date": audit_date,
                                }
                    else:
                        winning_serials[serial] = {
                            "store": store_num,
                            "date": audit_date,
                        }

        for idx, row in sc_latest.iterrows():
            store_num = row["Store_Num"]
            for col in ["Clean_Modem_1", "Clean_Modem_2", "MIKROTIK SERIALS"]:
                serial = str(row.get(col, "")).strip()
                if serial and serial.upper() not in ["", "NAN", "NONE"]:
                    winner = winning_serials.get(serial)
                    if winner and winner["store"] != store_num:
                        sc_latest.at[idx, col] = f"MOVED TO st{int(winner['store'])}"

        atis_df["Store_Num"] = pd.to_numeric(atis_df["Store_Num"], errors="coerce")
        sc_latest["Store_Num"] = pd.to_numeric(sc_latest["Store_Num"], errors="coerce")

        overlap_cols = [
            c for c in atis_df.columns if c in sc_latest.columns and c != "Store_Num"
        ]
        if overlap_cols:
            atis_df = atis_df.drop(columns=overlap_cols)

        merged_df = pd.merge(atis_df, sc_latest, on="Store_Num", how="left")

        is_audited_target_month = pd.Series(True, index=merged_df.index)
        if target_year.upper() != "ALL":
            is_audited_target_month &= merged_df["DATE LAST AUDITED"].dt.year == int(
                target_year
            )
        if target_month.upper() != "ALL":
            is_audited_target_month &= merged_df["DATE LAST AUDITED"].dt.month == int(
                target_month
            )

        is_audited_target_month &= merged_df["DATE LAST AUDITED"].notna()

        merged_df["Audit Status"] = np.where(
            is_audited_target_month, "Audited", "Pending Audit / Needs Revisiting"
        )

        mapping = {
            host_col: "ATIS_HOST",
            "NAME": "STORE_NAME",
            "STATUS": "STORE_STATUS",
            "Audit Status": "AUDIT_STATUS",
            "DATE LAST AUDITED": "LAST_AUDIT_DATE",
            "TICKET #": "SC_TICKET_NUM",
            "Clean_Modem_1": "SC_MODEM_1",
            "Clean_Modem_2": "SC_MODEM_2",
            "MIKROTIK SERIALS": "SC_MIKROTIK",
        }

        available_cols = [c for c in mapping.keys() if c in merged_df.columns]
        centralized_df = merged_df[available_cols].copy()
        centralized_df.rename(columns=mapping, inplace=True)

        if "SC_TICKET_NUM" in centralized_df.columns:
            centralized_df["SC_TICKET_NUM"] = (
                centralized_df["SC_TICKET_NUM"]
                .astype(str)
                .str.replace(r"\.0$", "", regex=True)
                .replace(["nan", "None"], "")
            )

        if "LAST_AUDIT_DATE" in centralized_df.columns:
            centralized_df.insert(
                centralized_df.columns.get_loc("LAST_AUDIT_DATE") + 1,
                "AUDIT_MONTH",
                centralized_df["LAST_AUDIT_DATE"].dt.strftime("%B %Y").fillna(""),
            )
            # FIXED: Output format set strictly to MM/DD/YYYY
            centralized_df["LAST_AUDIT_DATE"] = (
                centralized_df["LAST_AUDIT_DATE"].dt.strftime("%m/%d/%Y").fillna("")
            )

        total_stores = len(centralized_df)
        audited_df = centralized_df[centralized_df["AUDIT_STATUS"] == "Audited"]
        audited, pending = len(audited_df), total_stores - len(audited_df)
        completion_rate = (
            round((audited / total_stores) * 100, 2) if total_stores > 0 else 0
        )

        combined_valid = combined_sc.dropna(subset=["DATE LAST AUDITED"]).copy()
        combined_valid["CHART_MONTH"] = (
            combined_valid["DATE LAST AUDITED"].dt.strftime("%B %Y").fillna("")
        )

        store_audits_per_month = (
            combined_valid.dropna(subset=["Store_Num"])
            .groupby("CHART_MONTH")["Store_Num"]
            .nunique()
            .to_dict()
        )
        ticket_counts_per_month = {}
        if "TICKET #" in combined_valid.columns:

            def clean_ticket(val):
                v = str(val).strip()
                if v.lower() in ["nan", "none", "null", ""]:
                    return None
                return v[:-2] if v.endswith(".0") else v

            combined_valid["Clean_Ticket"] = combined_valid["TICKET #"].apply(
                clean_ticket
            )
            ticket_counts_per_month = (
                combined_valid.dropna(subset=["Clean_Ticket"])
                .groupby("CHART_MONTH")["Clean_Ticket"]
                .nunique()
                .to_dict()
            )

        all_months = set(
            list(store_audits_per_month.keys()) + list(ticket_counts_per_month.keys())
        )
        chart_data = sorted(
            [
                {
                    "month": m,
                    "audits": store_audits_per_month.get(m, 0),
                    "tickets": ticket_counts_per_month.get(m, 0),
                }
                for m in all_months
                if m != ""
            ],
            key=lambda x: pd.to_datetime(x["month"]),
        )

        if os.path.exists(HISTORY_FILE):
            with open(HISTORY_FILE, "r") as f:
                history = json.load(f)
        else:
            history = {"last_audited": audited, "last_completion": completion_rate}

        audited_delta, completion_delta = audited - history["last_audited"], round(
            completion_rate - history["last_completion"], 2
        )
        with open(HISTORY_FILE, "w") as f:
            json.dump({"last_audited": audited, "last_completion": completion_rate}, f)

        csv_buffer = io.StringIO()
        centralized_df.to_csv(csv_buffer, index=False)
        csv_string = csv_buffer.getvalue()

        excel_buffer = io.BytesIO()
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            centralized_df.to_excel(writer, index=False, sheet_name="Masterlist")
            worksheet = writer.sheets["Masterlist"]
            header_font, header_fill = Font(bold=True, color="FFFFFF"), PatternFill(
                start_color="1D1D1F", end_color="1D1D1F", fill_type="solid"
            )
            green_fill, red_fill = PatternFill(
                start_color="D1FAE5", end_color="D1FAE5", fill_type="solid"
            ), PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            for col_num, column_title in enumerate(centralized_df.columns, 1):
                cell = worksheet.cell(row=1, column=col_num)
                cell.font, cell.fill = header_font, header_fill
                worksheet.column_dimensions[
                    worksheet.cell(row=1, column=col_num).column_letter
                ].width = max(len(str(column_title)), 18)
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions
            if "AUDIT_STATUS" in centralized_df.columns:
                status_idx = centralized_df.columns.get_loc("AUDIT_STATUS") + 1
                for row_num in range(2, len(centralized_df) + 2):
                    cell = worksheet.cell(row=row_num, column=status_idx)
                    if cell.value == "Audited":
                        cell.fill = green_fill
                    elif cell.value == "Pending Audit / Needs Revisiting":
                        cell.fill = red_fill

        excel_base64 = base64.b64encode(excel_buffer.getvalue()).decode("utf-8")
        return {
            "metrics": {
                "total_stores": total_stores,
                "audited_stores": audited,
                "pending_stores": pending,
                "completion_rate": completion_rate,
                "audited_delta": audited_delta,
                "completion_delta": completion_delta,
                "chart_data": chart_data,
            },
            "csv_data": csv_string,
            "excel_base64": excel_base64,
        }
    except Exception as e:
        logging.error(f"Error processing files: {str(e)}")
        raise HTTPException(
            status_code=500, detail=f"Failed to process files. Error: {str(e)}"
        )


@app.post("/api/crossmatch")
async def crossmatch_audit(
    masterlist: UploadFile = File(...), rt_dump: UploadFile = File(...)
):
    try:
        ml_content = await masterlist.read()
        if masterlist.filename.endswith(".csv"):
            ml_df = pd.read_csv(io.BytesIO(ml_content), dtype=str)
        else:
            ml_df = pd.read_excel(io.BytesIO(ml_content), dtype=str)

        if "AUDIT_STATUS" in ml_df.columns:
            pending_df = ml_df[
                ml_df["AUDIT_STATUS"] == "Pending Audit / Needs Revisiting"
            ].copy()
        else:
            pending_df = ml_df.copy()

        pending_df["Store_Num"] = pd.to_numeric(
            pending_df.get("ATIS_HOST", pd.Series()).apply(clean_store_id),
            errors="coerce",
        )
        pending_df = pending_df.dropna(subset=["Store_Num"])

        rt_content = await rt_dump.read()
        if rt_dump.filename.endswith(".csv"):
            rt_df = pd.read_csv(io.BytesIO(rt_content), low_memory=False, dtype=str)
        else:
            rt_df = pd.read_excel(io.BytesIO(rt_content), dtype=str)

        rt_df.columns = [str(c).strip() for c in rt_df.columns]
        rt_store_col = next(
            (
                c
                for c in rt_df.columns
                if any(
                    x in c.lower()
                    for x in ["subject", "store", "host", "title", "name"]
                )
            ),
            None,
        )
        rt_date_col = next(
            (
                c
                for c in rt_df.columns
                if any(
                    x in c.lower() for x in ["resolved", "created", "date", "updated"]
                )
            ),
            None,
        )
        rt_ticket_col = next(
            (
                c
                for c in rt_df.columns
                if any(x in c.lower() for x in ["ticket", "id", "#"])
            ),
            None,
        )

        if not rt_store_col:
            raise Exception("Could not identify a Store/Subject column in the RT file.")
        rt_df["Store_Num"] = pd.to_numeric(
            rt_df[rt_store_col].apply(clean_store_id), errors="coerce"
        )

        if rt_date_col:
            # FIXED: dayfirst=False for consistency
            rt_df[rt_date_col] = pd.to_datetime(
                rt_df[rt_date_col], dayfirst=False, errors="coerce"
            )
            rt_df = rt_df.sort_values(by=rt_date_col)

        latest_rt = (
            rt_df.dropna(subset=["Store_Num"])
            .drop_duplicates(subset=["Store_Num"], keep="last")
            .copy()
        )

        rename_dict = {
            rt_ticket_col: "LATEST_RT_TICKET",
            rt_date_col: "LATEST_TICKET_DATE",
        }
        if "Status" in rt_df.columns:
            rename_dict["Status"] = "TICKET_STATUS"
        latest_rt = latest_rt.rename(columns=rename_dict)

        cols_to_keep = [
            "Store_Num",
            "LATEST_RT_TICKET",
            "LATEST_TICKET_DATE",
            "TICKET_STATUS",
        ]
        cols_to_keep = [c for c in cols_to_keep if c in latest_rt.columns]
        latest_rt = latest_rt[cols_to_keep]

        overlap_rt = [
            c for c in pending_df.columns if c in latest_rt.columns and c != "Store_Num"
        ]
        if overlap_rt:
            pending_df = pending_df.drop(columns=overlap_rt)

        action_plan_df = pd.merge(pending_df, latest_rt, on="Store_Num", how="left")

        if "LATEST_TICKET_DATE" in action_plan_df.columns:
            action_plan_df["LATEST_TICKET_DATE"] = (
                action_plan_df["LATEST_TICKET_DATE"]
                .dt.strftime("%B %d, %Y")
                .fillna("No Ticket Found")
            )
        if "LATEST_RT_TICKET" in action_plan_df.columns:
            action_plan_df["LATEST_RT_TICKET"] = (
                action_plan_df["LATEST_RT_TICKET"]
                .fillna("No Ticket Found")
                .astype(str)
                .str.replace(r"\.0$", "", regex=True)
            )

        cols = action_plan_df.columns.tolist()
        for c in ["TICKET_STATUS", "LATEST_TICKET_DATE", "LATEST_RT_TICKET"]:
            if c in cols:
                cols.insert(2, cols.pop(cols.index(c)))

        action_plan_df["SC_PULL-OUT DEVICES"] = ""
        action_plan_df["REMARKS"] = ""

        excel_buffer = io.BytesIO()
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            action_plan_df.to_excel(
                writer, index=False, sheet_name="Revisit Action Plan"
            )
            worksheet = writer.sheets["Revisit Action Plan"]
            header_font, header_fill = Font(bold=True, color="FFFFFF"), PatternFill(
                start_color="5856D6", end_color="5856D6", fill_type="solid"
            )
            for col_num, column_title in enumerate(action_plan_df.columns, 1):
                cell = worksheet.cell(row=1, column=col_num)
                cell.font, cell.fill = header_font, header_fill
                worksheet.column_dimensions[
                    worksheet.cell(row=1, column=col_num).column_letter
                ].width = max(len(str(column_title)), 18)
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

        excel_base64 = base64.b64encode(excel_buffer.getvalue()).decode("utf-8")
        return {
            "matched_count": len(
                action_plan_df[action_plan_df["LATEST_RT_TICKET"] != "No Ticket Found"]
            ),
            "pending_count": len(action_plan_df),
            "excel_base64": excel_base64,
        }
    except Exception as e:
        logging.error(f"Error in Backtrack Engine: {str(e)}")
        raise HTTPException(
            status_code=500, detail=f"Failed to process backtrack. Error: {str(e)}"
        )


@app.post("/api/direct-merge")
async def direct_merge(
    completed_plan: UploadFile = File(...), masterlist: UploadFile = File(...)
):
    try:
        content = await completed_plan.read()
        if completed_plan.filename.endswith(".csv"):
            plan_df = pd.read_csv(io.BytesIO(content), dtype=str)
        else:
            plan_df = pd.read_excel(io.BytesIO(content), dtype=str)

        plan_df.columns = [str(c).strip() for c in plan_df.columns]

        if "REMARKS" not in plan_df.columns:
            raise Exception(
                "Could not find the 'REMARKS' column. Please ensure you are uploading the correct Action Plan file."
            )

        completed_stores = plan_df[
            plan_df["REMARKS"]
            .astype(str)
            .str.contains("(?i)ok|done|complete|updated", regex=True)
        ].copy()

        if completed_stores.empty:
            raise Exception(
                "No stores found with 'OK' in the REMARKS column. Please mark completed rows before uploading."
            )

        host_col = (
            "ATIS_HOST"
            if "ATIS_HOST" in completed_stores.columns
            else completed_stores.columns[0]
        )

        new_records = []
        for _, row in completed_stores.iterrows():
            store_num = clean_store_id(str(row.get(host_col, "")))
            if pd.isna(store_num):
                continue

            modem_1 = str(row.get("SC_MODEM_1", "")).strip().replace("nan", "")
            modem_2 = str(row.get("SC_MODEM_2", "")).strip().replace("nan", "")
            modems = " / ".join([m for m in [modem_1, modem_2] if m])

            record = {
                "STORE ID / NAME": f"st{int(store_num)}",
                "Store_Num": store_num,
                # FIXED: dayfirst=False for MM/DD/YYYY input on merged Action Plans
                "DATE LAST AUDITED": pd.to_datetime(
                    row.get("LAST_AUDIT_DATE", ""), dayfirst=False, errors="coerce"
                ),
                "MODEM SERIALS": modems,
                "MIKROTIK SERIALS": str(row.get("SC_MIKROTIK", ""))
                .strip()
                .replace("nan", ""),
                "TICKET #": str(row.get("LATEST_RT_TICKET", ""))
                .strip()
                .replace("nan", ""),
            }
            new_records.append(record)

        new_records_df = pd.DataFrame(new_records)
        new_records_df = new_records_df.dropna(subset=["DATE LAST AUDITED"])

        conn = sqlite3.connect(DB_FILE)
        try:
            historical_sc = pd.read_sql("SELECT * FROM sc_memory", conn)
            historical_sc["DATE LAST AUDITED"] = pd.to_datetime(
                historical_sc["DATE LAST AUDITED"], errors="coerce"
            )
            historical_sc["Store_Num"] = pd.to_numeric(
                historical_sc["Store_Num"], errors="coerce"
            )
        except:
            historical_sc = pd.DataFrame()

        combined_sc = pd.concat([historical_sc, new_records_df], ignore_index=True)

        if "TICKET #" in combined_sc.columns:
            combined_sc["TICKET_CLEAN_FOR_DEDUP"] = combined_sc["TICKET #"].astype(str)
            combined_sc = combined_sc.drop_duplicates(
                subset=["Store_Num", "DATE LAST AUDITED", "TICKET_CLEAN_FOR_DEDUP"],
                keep="last",
            ).copy()
            combined_sc = combined_sc.drop(columns=["TICKET_CLEAN_FOR_DEDUP"])
        else:
            combined_sc = combined_sc.drop_duplicates(
                subset=["Store_Num", "DATE LAST AUDITED"], keep="last"
            ).copy()

        combined_sc.astype(str).to_sql(
            "sc_memory", conn, if_exists="replace", index=False
        )
        conn.close()

        sc_latest = (
            combined_sc.sort_values(by="DATE LAST AUDITED")
            .drop_duplicates(subset=["Store_Num"], keep="last")
            .copy()
        )

        sc_latest["Clean_Modem_1"] = ""
        sc_latest["Clean_Modem_2"] = ""
        modem_cols = [
            c
            for c in sc_latest.columns
            if "MODEM" in c.upper() and "CLEAN" not in c.upper()
        ]

        def extract_modems(row):
            serials = []
            for col in modem_cols:
                val = str(row.get(col, ""))
                parts = [
                    clean_serial(m)
                    for m in val.replace("|", "/").split("/")
                    if clean_serial(m)
                ]
                serials.extend(parts)
            m1 = serials[0] if len(serials) > 0 else ""
            m2 = serials[1] if len(serials) > 1 else ""
            return pd.Series([m1, m2])

        if modem_cols:
            sc_latest[["Clean_Modem_1", "Clean_Modem_2"]] = sc_latest.apply(
                extract_modems, axis=1
            )
        if "MIKROTIK SERIALS" in sc_latest.columns:
            sc_latest["MIKROTIK SERIALS"] = sc_latest["MIKROTIK SERIALS"].apply(
                clean_serial
            )

        winning_serials = {}
        for idx, row in sc_latest.iterrows():
            store_num = row["Store_Num"]
            audit_date = pd.to_datetime(row["DATE LAST AUDITED"], errors="coerce")
            serials_to_check = [
                row.get("Clean_Modem_1", ""),
                row.get("Clean_Modem_2", ""),
                row.get("MIKROTIK SERIALS", ""),
            ]
            for serial in serials_to_check:
                serial = str(serial).strip()
                if serial and serial.upper() not in ["", "NAN", "NONE"]:
                    if serial in winning_serials:
                        if pd.notna(audit_date) and pd.notna(
                            winning_serials[serial]["date"]
                        ):
                            if audit_date > winning_serials[serial]["date"]:
                                winning_serials[serial] = {
                                    "store": store_num,
                                    "date": audit_date,
                                }
                    else:
                        winning_serials[serial] = {
                            "store": store_num,
                            "date": audit_date,
                        }

        for idx, row in sc_latest.iterrows():
            store_num = row["Store_Num"]
            for col in ["Clean_Modem_1", "Clean_Modem_2", "MIKROTIK SERIALS"]:
                serial = str(row.get(col, "")).strip()
                if serial and serial.upper() not in ["", "NAN", "NONE"]:
                    winner = winning_serials.get(serial)
                    if winner and winner["store"] != store_num:
                        sc_latest.at[idx, col] = f"MOVED TO st{int(winner['store'])}"

        ml_content = await masterlist.read()
        if masterlist.filename.endswith(".csv"):
            ml_df = pd.read_csv(io.BytesIO(ml_content), dtype=str)
        else:
            ml_df = pd.read_excel(io.BytesIO(ml_content), dtype=str)

        ml_host_col = "ATIS_HOST" if "ATIS_HOST" in ml_df.columns else ml_df.columns[0]
        ml_df["Store_Num"] = pd.to_numeric(
            ml_df[ml_host_col].apply(lambda x: clean_store_id(x, strict=False)),
            errors="coerce",
        )
        sc_latest["Store_Num"] = pd.to_numeric(sc_latest["Store_Num"], errors="coerce")

        mapping = {
            "DATE LAST AUDITED": "NEW_LAST_AUDIT_DATE",
            "TICKET #": "NEW_SC_TICKET_NUM",
            "Clean_Modem_1": "NEW_SC_MODEM_1",
            "Clean_Modem_2": "NEW_SC_MODEM_2",
            "MIKROTIK SERIALS": "NEW_SC_MIKROTIK",
        }
        sc_latest_subset = sc_latest[
            [
                "Store_Num",
                "DATE LAST AUDITED",
                "TICKET #",
                "Clean_Modem_1",
                "Clean_Modem_2",
                "MIKROTIK SERIALS",
            ]
        ].rename(columns=mapping)

        overlap_merge = [
            c
            for c in ml_df.columns
            if c in sc_latest_subset.columns and c != "Store_Num"
        ]
        if overlap_merge:
            ml_df = ml_df.drop(columns=overlap_merge)

        merged_df = pd.merge(ml_df, sc_latest_subset, on="Store_Num", how="left")

        mask = merged_df["NEW_LAST_AUDIT_DATE"].notna()

        if "LAST_AUDIT_DATE" in merged_df.columns:
            # FIXED: Output format set strictly to MM/DD/YYYY upon Direct Merge download
            merged_df.loc[mask, "LAST_AUDIT_DATE"] = (
                merged_df.loc[mask, "NEW_LAST_AUDIT_DATE"]
                .dt.strftime("%m/%d/%Y")
                .fillna("")
            )
        if "AUDIT_MONTH" in merged_df.columns:
            merged_df.loc[mask, "AUDIT_MONTH"] = (
                merged_df.loc[mask, "NEW_LAST_AUDIT_DATE"]
                .dt.strftime("%B %Y")
                .fillna("")
            )
        if "SC_MODEM_1" in merged_df.columns:
            merged_df.loc[mask, "SC_MODEM_1"] = merged_df.loc[mask, "NEW_SC_MODEM_1"]
        if "SC_MODEM_2" in merged_df.columns:
            merged_df.loc[mask, "SC_MODEM_2"] = merged_df.loc[mask, "NEW_SC_MODEM_2"]
        if "SC_MIKROTIK" in merged_df.columns:
            merged_df.loc[mask, "SC_MIKROTIK"] = merged_df.loc[mask, "NEW_SC_MIKROTIK"]
        if "SC_TICKET_NUM" in merged_df.columns:
            merged_df.loc[mask, "SC_TICKET_NUM"] = (
                merged_df.loc[mask, "NEW_SC_TICKET_NUM"]
                .astype(str)
                .str.replace(r"\.0$", "", regex=True)
            )
        if "AUDIT_STATUS" in merged_df.columns:
            merged_df.loc[mask, "AUDIT_STATUS"] = "Audited"

        merged_df = merged_df.drop(
            columns=[
                "Store_Num",
                "NEW_LAST_AUDIT_DATE",
                "NEW_SC_TICKET_NUM",
                "NEW_SC_MODEM_1",
                "NEW_SC_MODEM_2",
                "NEW_SC_MIKROTIK",
            ]
        )

        excel_buffer = io.BytesIO()
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            merged_df.to_excel(writer, index=False, sheet_name="Updated Masterlist")
            worksheet = writer.sheets["Updated Masterlist"]
            header_font, header_fill = Font(bold=True, color="FFFFFF"), PatternFill(
                start_color="1D1D1F", end_color="1D1D1F", fill_type="solid"
            )
            green_fill, red_fill = PatternFill(
                start_color="D1FAE5", end_color="D1FAE5", fill_type="solid"
            ), PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            for col_num, column_title in enumerate(merged_df.columns, 1):
                cell = worksheet.cell(row=1, column=col_num)
                cell.font, cell.fill = header_font, header_fill
                worksheet.column_dimensions[
                    worksheet.cell(row=1, column=col_num).column_letter
                ].width = max(len(str(column_title)), 18)
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            if "AUDIT_STATUS" in merged_df.columns:
                status_idx = merged_df.columns.get_loc("AUDIT_STATUS") + 1
                for row_num in range(2, len(merged_df) + 2):
                    cell = worksheet.cell(row=row_num, column=status_idx)
                    if cell.value == "Audited":
                        cell.fill = green_fill
                    elif cell.value == "Pending Audit / Needs Revisiting":
                        cell.fill = red_fill

        excel_base64 = base64.b64encode(excel_buffer.getvalue()).decode("utf-8")

        return {
            "merged_count": len(new_records_df),
            "total_processed": len(plan_df),
            "excel_base64": excel_base64,
        }

    except Exception as e:
        logging.error(f"Error in Direct Merge: {str(e)}")
        raise HTTPException(
            status_code=500, detail=f"Failed to merge data. Error: {str(e)}"
        )


# --- Phase 4: THE RECONCILIATION ENGINE ---
@app.post("/api/asset-tracker")
async def asset_tracker(
    atis_file: UploadFile = File(...),
    sc_file: UploadFile = File(...),
    asset_file: UploadFile = File(...),
):
    try:
        atis_content = await atis_file.read()
        atis_df = pd.read_csv(io.BytesIO(atis_content), dtype=str)
        atis_df.columns = [str(c).strip() for c in atis_df.columns]
        atis_df = atis_df[
            [c for c in atis_df.columns if c != "" and "unnamed" not in c.lower()]
        ]
        host_col = "HOST" if "HOST" in atis_df.columns else atis_df.columns[0]

        store_name_map = {}
        for _, row in atis_df.iterrows():
            raw_host = str(row.get(host_col, ""))
            store_num = clean_store_id(raw_host)
            store_name = str(row.get("NAME", "Unknown"))
            if pd.notna(store_num):
                store_name_map[store_num] = f"{raw_host} ({store_name})"

        sc_content = await sc_file.read()
        if sc_file.filename.endswith(".csv"):
            sc_df = pd.read_csv(io.BytesIO(sc_content), low_memory=False, dtype=str)
        else:
            sc_df = pd.read_excel(io.BytesIO(sc_content), dtype=str)
        sc_df.columns = [str(c).strip() for c in sc_df.columns]

        conn = sqlite3.connect(DB_FILE)
        try:
            historical_sc = pd.read_sql("SELECT * FROM sc_memory", conn).astype(str)
        except:
            historical_sc = pd.DataFrame()
        conn.close()

        combined_sc = pd.concat([historical_sc, sc_df], ignore_index=True)
        deployed_assets = {}
        sc_serial_cols = [
            c
            for c in combined_sc.columns
            if any(x in c.upper() for x in ["MODEM", "MIKROTIK", "SERIAL"])
        ]

        for _, row in combined_sc.iterrows():
            id_col = (
                "STORE ID / NAME"
                if "STORE ID / NAME" in combined_sc.columns
                else combined_sc.columns[0]
            )
            raw_store = str(row.get(id_col, ""))
            store_num = clean_store_id(raw_store)

            display_store = (
                store_name_map.get(store_num, raw_store)
                if pd.notna(store_num)
                else raw_store
            )
            date = str(row.get("DATE LAST AUDITED", ""))

            serials_to_check = []
            for s_col in sc_serial_cols:
                raw_val = str(row.get(s_col, ""))
                parts = [
                    m.strip() for m in raw_val.replace("|", "/").split("/") if m.strip()
                ]
                serials_to_check.extend(parts)

            for raw_serial in serials_to_check:
                cleaned_serial = clean_serial(raw_serial)
                if cleaned_serial != "":
                    current_record = deployed_assets.get(cleaned_serial)
                    if current_record:
                        try:
                            # FIXED: dayfirst=False ensures asset tracking engine honors MM/DD
                            new_date = pd.to_datetime(date, dayfirst=False)
                            old_date = pd.to_datetime(
                                current_record["GROUND_TRUTH_AUDIT_DATE"],
                                dayfirst=False,
                            )
                            if new_date > old_date:
                                deployed_assets[cleaned_serial] = {
                                    "GROUND_TRUTH_STORE": display_store,
                                    "GROUND_TRUTH_AUDIT_DATE": date,
                                    "RECONCILIATION_STATUS": "VERIFIED DEPLOYED",
                                }
                        except:
                            pass
                    else:
                        deployed_assets[cleaned_serial] = {
                            "GROUND_TRUTH_STORE": display_store,
                            "GROUND_TRUTH_AUDIT_DATE": date,
                            "RECONCILIATION_STATUS": "VERIFIED DEPLOYED",
                        }

        # --- Phase 3: Load & Deduplicate Asset File ---
        af_content = await asset_file.read()
        if asset_file.filename.endswith(".csv"):
            af_df = pd.read_csv(io.BytesIO(af_content), low_memory=False, dtype=str)
        else:
            af_df = pd.read_excel(io.BytesIO(af_content), dtype=str)

        target_cols = [
            c
            for c in af_df.columns
            if "serial" in c.lower() or "device" in c.lower() or "sim" in c.lower()
        ]
        if not target_cols:
            raise Exception(
                "Could not find any 'Serial No.' columns in the Supply Chain Asset file."
            )

        date_col = next(
            (
                c
                for c in af_df.columns
                if "date processed" in c.lower() or "date deployed" in c.lower()
            ),
            None,
        )
        if date_col:
            # FIXED: dayfirst=False ensures asset tracking engine honors MM/DD
            af_df[date_col] = pd.to_datetime(
                af_df[date_col], dayfirst=False, errors="coerce"
            )
            af_df = af_df.sort_values(by=date_col)

        primary_serial_col = next(
            (c for c in af_df.columns if "device serial" in c.lower()), target_cols[0]
        )
        af_df["CLEAN_PRIMARY_SERIAL"] = af_df[primary_serial_col].apply(clean_serial)

        blanks_df = af_df[af_df["CLEAN_PRIMARY_SERIAL"] == ""].copy()
        valid_df = af_df[af_df["CLEAN_PRIMARY_SERIAL"] != ""].copy()
        valid_df = valid_df.drop_duplicates(
            subset=["CLEAN_PRIMARY_SERIAL"], keep="last"
        )
        af_df = pd.concat([valid_df, blanks_df], ignore_index=True)
        af_df = af_df.drop(columns=["CLEAN_PRIMARY_SERIAL"])

        if date_col:
            af_df[date_col] = af_df[date_col].dt.strftime("%Y-%m-%d").fillna("")

        # Formatting defaults
        af_df["RECONCILIATION_STATUS"] = "Unverified / Not Audited Yet"
        af_df["GROUND_TRUTH_STORE"] = "Missing / No Matching Records Found"
        af_df["GROUND_TRUTH_AUDIT_DATE"] = "Missing / No Matching Records Found"

        asset_status_col = next(
            (
                c
                for c in af_df.columns
                if "status" in c.lower() and "asset" in c.lower()
            ),
            None,
        )

        matched_assets = 0
        for idx, row in af_df.iterrows():
            # Phase 4 (Blank Check)
            is_blank = True
            for t_col in target_cols:
                if clean_serial(row.get(t_col, "")) != "":
                    is_blank = False
                    break

            if is_blank:
                af_df.at[idx, "RECONCILIATION_STATUS"] = "Blank / No Serial Indicated"
                af_df.at[idx, "GROUND_TRUTH_STORE"] = "N/A"
                af_df.at[idx, "GROUND_TRUTH_AUDIT_DATE"] = "N/A"
                continue

            # Phase 4 (Reconciliation)
            matched = False
            for t_col in target_cols:
                if matched:
                    break

                raw_val = str(row.get(t_col, "")).strip()
                cleaned_val = clean_serial(raw_val)

                if cleaned_val != "" and cleaned_val in deployed_assets:
                    matched = True
                    matched_assets += 1

                    status = (
                        str(row.get(asset_status_col, "")).upper().strip()
                        if asset_status_col
                        else "IN STORE"
                    )

                    if "BUFFER" in status or "RETURNED" in status:
                        recon_status = "Administrative Review (Found active but marked Buffer/Returned)"
                    else:
                        recon_status = "VERIFIED DEPLOYED"

                    af_df.at[idx, "RECONCILIATION_STATUS"] = recon_status
                    af_df.at[idx, "GROUND_TRUTH_STORE"] = deployed_assets[cleaned_val][
                        "GROUND_TRUTH_STORE"
                    ]
                    af_df.at[idx, "GROUND_TRUTH_AUDIT_DATE"] = deployed_assets[
                        cleaned_val
                    ]["GROUND_TRUTH_AUDIT_DATE"]

        cols = af_df.columns.tolist()
        new_cols = [
            "RECONCILIATION_STATUS",
            "GROUND_TRUTH_STORE",
            "GROUND_TRUTH_AUDIT_DATE",
        ]
        for c in new_cols:
            cols.remove(c)

        dev_serial_col = next((c for c in cols if "device serial" in c.lower()), None)
        if dev_serial_col:
            serial_idx = cols.index(dev_serial_col) + 1
        else:
            serial_idx = len(cols)

        final_cols = cols[:serial_idx] + new_cols + cols[serial_idx:]
        af_df = af_df[final_cols]

        excel_buffer = io.BytesIO()
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            af_df.to_excel(writer, index=False, sheet_name="Asset Reconciliation")
            worksheet = writer.sheets["Asset Reconciliation"]

            header_font = Font(bold=True, color="FFFFFF")
            default_fill = PatternFill(
                start_color="FF9500", end_color="FF9500", fill_type="solid"
            )
            verified_fill = PatternFill(
                start_color="34C759", end_color="34C759", fill_type="solid"
            )
            warning_fill = PatternFill(
                start_color="FF3B30", end_color="FF3B30", fill_type="solid"
            )

            for col_num, column_title in enumerate(af_df.columns, 1):
                cell = worksheet.cell(row=1, column=col_num)
                cell.font = header_font
                cell.fill = PatternFill(
                    start_color="1D1D1F", end_color="1D1D1F", fill_type="solid"
                )
                worksheet.column_dimensions[
                    worksheet.cell(row=1, column=col_num).column_letter
                ].width = max(len(str(column_title)), 18)

            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            status_col_idx = af_df.columns.get_loc("RECONCILIATION_STATUS") + 1
            for row_num in range(2, len(af_df) + 2):
                status_cell = worksheet.cell(row=row_num, column=status_col_idx)
                if status_cell.value == "VERIFIED DEPLOYED":
                    status_cell.fill = verified_fill
                elif "Administrative Review" in str(status_cell.value):
                    status_cell.fill = warning_fill
                elif "Blank" in str(status_cell.value):
                    status_cell.fill = PatternFill(
                        start_color="86868B", end_color="86868B", fill_type="solid"
                    )
                else:
                    status_cell.fill = default_fill

        excel_base64 = base64.b64encode(excel_buffer.getvalue()).decode("utf-8")
        return {
            "total_assets": len(af_df),
            "matched_assets": matched_assets,
            "excel_base64": excel_base64,
        }

    except Exception as e:
        logging.error(f"Error in Asset Tracker: {str(e)}")
        raise HTTPException(
            status_code=500, detail=f"Failed to reconcile assets. Error: {str(e)}"
        )
