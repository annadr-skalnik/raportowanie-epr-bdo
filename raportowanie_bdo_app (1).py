import io
import re
from datetime import date
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Raportowanie BDO – Elektronika i Baterie", layout="wide")
st.title("Raportowanie BDO – Elektronika i Baterie")
st.caption(
    "Aplikacja przelicza pliki z raportami BDO: grupuje kanały po końcówce kraju, "
    "dzieli kategorie na Baterie i Elektronikę, pomija uchwyty, ujemne ilości oraz wiersze Razem "
    "i wyodrębnia marki NITECORE, BLACK DIAMOND oraz PETZL wyłącznie dla Niemiec (.de)."
)

BATERIE_KEYWORDS = [
    "akumulator",
    "panel solarny",
    "powerbank",
    "zasilacz",
    "ładowarka",
    "zestaw",
]
DE_BRANDS = ["NITECORE", "BLACK DIAMOND", "PETZL"]

MONTH_MAP = {
    "styczeń": (1, "Q1"),
    "luty": (2, "Q1"),
    "marzec": (3, "Q1"),
    "kwiecień": (4, "Q2"),
    "maj": (5, "Q2"),
    "czerwiec": (6, "Q2"),
    "lipiec": (7, "Q3"),
    "sierpień": (8, "Q3"),
    "wrzesień": (9, "Q3"),
    "październik": (10, "Q4"),
    "listopad": (11, "Q4"),
    "grudzień": (12, "Q4"),
}


def parse_month_label(label: object):
    if not isinstance(label, str):
        return None
    match = re.match(r"^\s*([A-Za-ząćęłńóśźżĄĆĘŁŃÓŚŹŻ]+),\s*(\d{4})\s*$", label.strip())
    if not match:
        return None
    month_name = match.group(1).lower()
    year = int(match.group(2))
    if month_name not in MONTH_MAP:
        return None
    month_num, quarter = MONTH_MAP[month_name]
    return {
        "label": label.strip(),
        "year": year,
        "month": month_num,
        "quarter": f"{quarter} {year}",
        "sort_key": (year, month_num),
    }


def quarter_end_date(quarter_label: str) -> date:
    q_part, year_part = quarter_label.split()
    year = int(year_part)
    if q_part == "Q1":
        return date(year, 3, 31)
    if q_part == "Q2":
        return date(year, 6, 30)
    if q_part == "Q3":
        return date(year, 9, 30)
    return date(year, 12, 31)


def extract_country(val: object) -> str:
    if pd.isna(val):
        return "BRAK"
    text = str(val).strip().lower()
    if "." in text:
        return "." + text.split(".")[-1].strip()
    return text


def map_bdo_group(cat: object) -> str:
    cat_lower = str(cat).strip().lower()
    if any(keyword in cat_lower for keyword in BATERIE_KEYWORDS):
        return "Baterie"
    return "Elektronika"


def to_excel_bytes(df_map: dict) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df_tbl in df_map.items():
            safe_name = sheet_name[:31]
            df_tbl.to_excel(writer, sheet_name=safe_name, index=False)
            ws = writer.sheets[safe_name]
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 12), 45)
    return output.getvalue()


def build_report_table(df_raw: pd.DataFrame, period_label: str, month_cols: list) -> pd.DataFrame:
    rows = df_raw.iloc[6:].copy()
    rows = rows[rows[6].notna()].copy()

    rows["waga_clean"] = pd.to_numeric(
        rows[5].astype(str).str.replace(" Razem", "", regex=False).str.strip(),
        errors="coerce",
    )
    rows["kraj"] = rows[0].apply(extract_country)
    rows["grupa_bdo"] = rows[1].apply(map_bdo_group)
    rows["marka_clean"] = rows[2].astype(str).str.strip().str.upper()

    is_razem = (
        rows[0].astype(str).str.contains("Razem", case=False, na=False)
        | rows[1].astype(str).str.contains("Razem", case=False, na=False)
        | rows[2].astype(str).str.contains("Razem", case=False, na=False)
        | rows[3].astype(str).str.contains("Razem", case=False, na=False)
        | rows[6].astype(str).str.contains("Razem", case=False, na=False)
    )
    is_uchwyt = (
        rows[1].astype(str).str.lower().str.contains("uchwyt", na=False)
        | rows[3].astype(str).str.lower().str.contains("uchwyt", na=False)
    )

    rows = rows[~is_razem & ~is_uchwyt & (rows["waga_clean"] > 0)].copy()

    qty_sum = pd.Series(0.0, index=rows.index)
    weight_sum = pd.Series(0.0, index=rows.index)
    pos_count = pd.Series(0, index=rows.index)

    for col_idx in month_cols:
        q = pd.to_numeric(rows[col_idx], errors="coerce").fillna(0.0)
        q_pos = q.clip(lower=0.0)
        qty_sum += q_pos
        weight_sum += q_pos * rows["waga_clean"]
        pos_count += (q_pos > 0).astype(int)

    rows["qty"] = qty_sum
    rows["weight"] = weight_sum
    rows["pos_count"] = pos_count

    output_rows = []
    countries = sorted([c for c in rows["kraj"].unique() if c != "BRAK"])

    for country in countries:
        c_df = rows[rows["kraj"] == country]
        if country == ".de":
            for grp in ["Baterie", "Elektronika"]:
                for brand in DE_BRANDS:
                    m_df = c_df[(c_df["grupa_bdo"] == grp) & (c_df["marka_clean"] == brand)]
                    output_rows.append(
                        {
                            "Okres": period_label,
                            "Kraj": country,
                            "Grupa BDO": grp,
                            "Marka": brand,
                            "Liczba pozycji": int(m_df["pos_count"].sum()),
                            "Sprzedaż [szt.]": int(m_df["qty"].sum()),
                            "Waga łączna [kg]": round(float(m_df["weight"].sum()), 4),
                        }
                    )
        else:
            for grp in ["Baterie", "Elektronika"]:
                g_df = c_df[c_df["grupa_bdo"] == grp]
                output_rows.append(
                    {
                        "Okres": period_label,
                        "Kraj": country,
                        "Grupa BDO": grp,
                        "Marka": "—",
                        "Liczba pozycji": int(g_df["pos_count"].sum()),
                        "Sprzedaż [szt.]": int(g_df["qty"].sum()),
                        "Waga łączna [kg]": round(float(g_df["weight"].sum()), 4),
                    }
                )

    result_df = pd.DataFrame(output_rows)
    total_row = pd.DataFrame(
        [
            {
                "Okres": period_label,
                "Kraj": "Razem",
                "Grupa BDO": "Baterie + Elektronika",
                "Marka": "Wszystkie",
                "Liczba pozycji": int(result_df["Liczba pozycji"].sum()),
                "Sprzedaż [szt.]": int(result_df["Sprzedaż [szt.]"].sum()),
                "Waga łączna [kg]": round(float(result_df["Waga łączna [kg]"].sum()), 4),
            }
        ]
    )
    return pd.concat([result_df, total_row], ignore_index=True)


def check_google_calendar_quarter_end(quarter_label: str, credentials_json_str: str, calendar_id: str):
    """Opcjonalna funkcja sprawdzająca Kalendarz Google (wymaga google-api-python-client i google-auth)."""
    if not credentials_json_str.strip():
        return None, "Nie podano klucza JSON konta usługi Google."
    try:
        import json
        from google.oauth2 import service_account
        from googleapiclient.discovery import build

        info = json.loads(credentials_json_str)
        creds = service_account.Credentials.from_service_account_info(
            info, scopes=["https://www.googleapis.com/auth/calendar.readonly"]
        )
        service = build("calendar", "v3", credentials=creds)
        q_end = quarter_end_date(quarter_label)
        time_min = f"{q_end.isoformat()}T00:00:00Z"
        time_max = f"{q_end.isoformat()}T23:59:59Z"
        events_result = (
            service.events()
            .list(calendarId=calendar_id.strip() or "primary", timeMin=time_min, timeMax=time_max, singleEvents=True)
            .execute()
        )
        events = events_result.get("items", [])
        return len(events) > 0, f"Znaleziono wydarzeń w dniu {q_end.isoformat()}: {len(events)}"
    except Exception as exc:
        return None, f"Błąd połączenia z Kalendarzem Google: {exc}"


with st.sidebar:
    st.header("Ustawienia kalendarza")
    ref_date = st.date_input("Data kalendarzowa (do sprawdzania końca kwartału)", value=date.today())
    force_quarter_preview = st.checkbox("Wymuś podgląd kwartału (niezależnie od daty)", value=False)

    st.divider()
    st.subheader("Opcjonalnie: Kalendarz Google")
    use_gcal = st.checkbox("Sprawdzaj wydarzenie końca kwartału w Kalendarzu Google", value=False)
    gcal_id = st.text_input("ID kalendarza", value="primary")
    gcal_json = st.text_area("Klucz JSON (Service Account)", value="", height=100)

uploaded_file = st.file_uploader(
    "Załącz plik Excel (np. Raportowanie BDO - elektronika.xlsx)",
    type=["xlsx"],
)

if uploaded_file is not None:
    xls = pd.ExcelFile(uploaded_file)
    default_sheet = (
        "Raportowanie BDO - elektronika"
        if "Raportowanie BDO - elektronika" in xls.sheet_names
        else xls.sheet_names[0]
    )
    sheet_name = st.selectbox("Wybierz arkusz", options=xls.sheet_names, index=xls.sheet_names.index(default_sheet))
    df_raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)

    month_entries = []
    for col_idx, val in df_raw.iloc[4].items():
        parsed = parse_month_label(val)
        if parsed is not None:
            parsed["col_idx"] = col_idx
            month_entries.append(parsed)

    month_entries.sort(key=lambda item: item["sort_key"])

    if not month_entries:
        st.error("Nie wykryto kolumn z miesiącami (np. 'Listopad, 2026') w wierszu 4.")
    else:
        labels = [item["label"] for item in month_entries]
        selected_label = st.selectbox("Wybierz miesiąc raportowy", options=labels, index=len(labels) - 1)
        selected_month = next(item for item in month_entries if item["label"] == selected_label)

        st.subheader(f"Tabela miesięczna – {selected_month['label']}")
        monthly_df = build_report_table(df_raw, selected_month["label"], [selected_month["col_idx"]])
        st.dataframe(monthly_df, use_container_width=True)

        sheets_to_export = {f"Miesiac_{selected_month['label'][:15]}": monthly_df}

        csv_monthly = monthly_df.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="Pobierz tabelę miesięczną (CSV)",
            data=csv_monthly,
            file_name=f"bdo_miesiac_{selected_month['label'].replace(', ', '_').replace(' ', '_').lower()}.csv",
            mime="text/csv",
        )

        quarter_label = selected_month["quarter"]
        q_end = quarter_end_date(quarter_label)
        quarter_month_cols = [item["col_idx"] for item in month_entries if item["quarter"] == quarter_label]
        quarter_month_names = [item["label"] for item in month_entries if item["quarter"] == quarter_label]

        quarter_unlocked = force_quarter_preview or (ref_date > q_end)
        if use_gcal:
            gcal_found, gcal_msg = check_google_calendar_quarter_end(quarter_label, gcal_json, gcal_id)
            st.caption(gcal_msg)
            if gcal_found is True:
                quarter_unlocked = True

        st.subheader(f"Podsumowanie kwartalne – {quarter_label}")
        if quarter_unlocked:
            st.caption(f"Uwzględnione miesiące w kwarcie: {', '.join(quarter_month_names)}")
            quarterly_df = build_report_table(df_raw, quarter_label, quarter_month_cols)
            st.dataframe(quarterly_df, use_container_width=True)
            sheets_to_export[f"Kwartal_{quarter_label}"] = quarterly_df

            csv_quarterly = quarterly_df.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                label="Pobierz podsumowanie kwartalne (CSV)",
                data=csv_quarterly,
                file_name=f"bdo_kwartal_{quarter_label.replace(' ', '_').lower()}.csv",
                mime="text/csv",
            )
        else:
            st.info(
                f"Kwartał {quarter_label} kończy się {q_end.isoformat()}. "
                f"Według ustawionej daty kalendarzowej ({ref_date.isoformat()}) kwartał jeszcze trwa, "
                "więc podsumowanie kwartalne nie jest jeszcze udostępnione (możesz je włączyć w panelu bocznym)."
            )

        xlsx_bytes = to_excel_bytes(sheets_to_export)
        st.download_button(
            label="Pobierz raport jako plik Excel (.xlsx)",
            data=xlsx_bytes,
            file_name=f"raport_bdo_{selected_month['label'].replace(', ', '_').replace(' ', '_').lower()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
