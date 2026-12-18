import io
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# PDF reporting dependencies
try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import (
        SimpleDocTemplate,
        Paragraph,
        Spacer,
        Table,
        TableStyle,
        PageBreak,
    )
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False


# ---------------------------------------------------------
# 1. PAGE CONFIGURATION
# ---------------------------------------------------------
st.set_page_config(
    page_title="PetroAI Intelligence Platform",
    page_icon="🛢️",
    layout="wide",
)

st.title("🛢️ PetroAI Intelligence Platform")
st.caption("Petroleum Engineering Meets Artificial Intelligence")


# ---------------------------------------------------------
# 2. SAMPLE DATA AND DATA PREPARATION
# ---------------------------------------------------------
SAMPLE_DATA = pd.DataFrame(
    {
        "Well Name": ["Well A", "Well B", "Well C", "Well D", "Well E"],
        "Oil Production": [500, 700, 450, 600, 350],
        "Gas Production": [2.5, 3.2, 1.8, 2.8, 1.5],
        "Water Production": [50, 80, 30, 65, 25],
    }
)

REQUIRED_COLUMNS = [
    "Well Name",
    "Oil Production",
    "Gas Production",
    "Water Production",
]


def prepare_production_data(raw_data: pd.DataFrame) -> pd.DataFrame:
    """Normalize uploaded CSV columns and calculate water cut."""
    data = raw_data.copy()

    # Normalize column labels
    data.columns = [str(column).strip() for column in data.columns]

    # Support the earlier sample CSV heading "Well"
    aliases = {
        "Well": "Well Name",
        "well": "Well Name",
        "WELL": "Well Name",
        "Oil": "Oil Production",
        "Oil Production (STB/day)": "Oil Production",
        "Gas": "Gas Production",
        "Gas Production (MMSCF/day)": "Gas Production",
        "Water": "Water Production",
        "Water Production (STB/day)": "Water Production",
    }
    data = data.rename(columns=aliases)

    missing = [column for column in REQUIRED_COLUMNS if column not in data.columns]
    if missing:
        raise ValueError(
            "CSV mein required columns missing hain: " + ", ".join(missing)
        )

    data = data[REQUIRED_COLUMNS].copy()
    data["Well Name"] = data["Well Name"].astype(str).str.strip()

    numeric_columns = [
        "Oil Production",
        "Gas Production",
        "Water Production",
    ]
    for column in numeric_columns:
        data[column] = pd.to_numeric(data[column], errors="coerce")

    if data[numeric_columns].isna().any().any():
        raise ValueError(
            "Oil, Gas aur Water Production columns mein blank ya non-numeric values hain."
        )

    if (data[numeric_columns] < 0).any().any():
        raise ValueError("Production values negative nahi ho sakti.")

    if data.empty:
        raise ValueError("CSV file mein koi production record nahi mila.")

    if (data["Well Name"] == "").any():
        raise ValueError("Well Name column mein blank well names hain.")

    total_liquid = data["Oil Production"] + data["Water Production"]
    data["Water Cut (%)"] = 0.0
    nonzero_liquid = total_liquid > 0
    data.loc[nonzero_liquid, "Water Cut (%)"] = (
        data.loc[nonzero_liquid, "Water Production"]
        / total_liquid[nonzero_liquid]
        * 100
    )

    return data


def classify_well_performance(oil_rate: float, average_oil: float) -> str:
    """Comparative classification relative to the uploaded dataset average."""
    if average_oil <= 0:
        return "Needs Review"
    if oil_rate >= average_oil:
        return "Good"
    if oil_rate >= average_oil * 0.75:
        return "Moderate"
    return "Needs Review"


def build_alerts(
    data: pd.DataFrame,
    critical_water_cut_threshold: float,
    high_water_cut_threshold: float,
    low_oil_threshold: float,
) -> pd.DataFrame:
    """Apply alert priority: Critical, then Warning, then Normal."""
    alerts = data.copy()

    statuses = []
    severities = []
    messages = []
    recommendations = []

    for _, well in alerts.iterrows():
        water_cut = float(well["Water Cut (%)"])
        oil_rate = float(well["Oil Production"])
        well_name = str(well["Well Name"])

        if water_cut > critical_water_cut_threshold:
            status = "Critical"
            severity = "Critical"
            message = (
                f"{well_name} has critical water cut of {water_cut:.2f}%."
            )
            recommendation = (
                "Prioritize well review. Verify water production measurements "
                "and investigate possible water influx or production changes."
            )
        elif (
            water_cut > high_water_cut_threshold
            or oil_rate < low_oil_threshold
        ):
            status = "Warning"
            severity = "Warning"
            reasons = []
            if water_cut > high_water_cut_threshold:
                reasons.append(f"water cut is {water_cut:.2f}%")
            if oil_rate < low_oil_threshold:
                reasons.append(f"oil production is {oil_rate:.2f} STB/day")
            message = f"{well_name}: " + " and ".join(reasons) + "."
            recommendation = (
                "Review recent well tests, production history, operating "
                "conditions, and measurement quality."
            )
        else:
            status = "Normal"
            severity = "Normal"
            message = f"{well_name} is within the configured alert thresholds."
            recommendation = (
                "Continue routine production surveillance and monitor trends."
            )

        statuses.append(status)
        severities.append(severity)
        messages.append(message)
        recommendations.append(recommendation)

    alerts["Alert Status"] = statuses
    alerts["Alert Severity"] = severities
    alerts["Alert Message"] = messages
    alerts["Engineering Recommendation"] = recommendations
    return alerts


def create_excel_report(
    data: pd.DataFrame,
    scores_df: pd.DataFrame,
    alerts_df: pd.DataFrame,
    ranked_wells: pd.DataFrame,
) -> bytes:
    """Create a formatted multi-sheet Excel engineering report."""
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        scores_df.to_excel(writer, sheet_name="Performance Scores", index=False)
        alerts_df[
            [
                "Well Name",
                "Alert Status",
                "Alert Severity",
                "Alert Message",
                "Engineering Recommendation",
            ]
        ].to_excel(writer, sheet_name="Alert Summary", index=False)
        ranked_wells.to_excel(writer, sheet_name="Well Ranking", index=False)
        data.to_excel(writer, sheet_name="Production Data", index=False)

        workbook = writer.book
        header_fill = PatternFill(
            fill_type="solid",
            fgColor="17365D",
        )
        header_font = Font(
            bold=True,
            color="FFFFFF",
        )

        for worksheet in workbook.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for cell in worksheet[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True,
                )

            for column_cells in worksheet.columns:
                max_length = 0
                column_letter = get_column_letter(column_cells[0].column)
                for cell in column_cells:
                    value = "" if cell.value is None else str(cell.value)
                    max_length = max(max_length, len(value))
                worksheet.column_dimensions[column_letter].width = min(
                    max(max_length + 3, 12), 42
                )

            worksheet.row_dimensions[1].height = 30

    output.seek(0)
    return output.getvalue()


def create_pdf_report(
    data: pd.DataFrame,
    ranked_wells: pd.DataFrame,
    alerts_df: pd.DataFrame,
    average_score: float,
) -> bytes:
    """Build a PDF report with metadata, KPIs, rankings, alerts and well data."""
    if not REPORTLAB_AVAILABLE:
        raise RuntimeError(
            "PDF generation ke liye reportlab install karein: pip install reportlab"
        )

    buffer = io.BytesIO()
    pdf_doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=30,
        leftMargin=30,
        topMargin=30,
        bottomMargin=30,
    )
    pdf_styles = getSampleStyleSheet()
    pdf_content = []

    report_datetime = datetime.now()
    report_date = report_datetime.strftime("%d-%m-%Y")
    report_time = report_datetime.strftime("%I:%M %p")

    pdf_content.append(
        Paragraph("PetroAI Intelligence Platform", pdf_styles["Title"])
    )
    pdf_content.append(
        Paragraph("Well Production and Performance Report", pdf_styles["Heading2"])
    )
    pdf_content.append(
        Paragraph(
            f"Report Generated: {report_date} | {report_time}",
            pdf_styles["Normal"],
        )
    )
    pdf_content.append(
        Paragraph(
            f"Report Type: Production Surveillance | Total Wells: {len(data)}",
            pdf_styles["Normal"],
        )
    )
    pdf_content.append(Spacer(1, 15))

    # Production KPI Summary
    pdf_content.append(Paragraph("Production KPI Summary", pdf_styles["Heading2"]))
    kpi_data = [
        ["Metric", "Value"],
        ["Total Wells", str(len(data))],
        ["Total Oil Production", f"{data['Oil Production'].sum():,.2f} STB/day"],
        ["Total Gas Production", f"{data['Gas Production'].sum():,.2f} MMSCF/day"],
        ["Total Water Production", f"{data['Water Production'].sum():,.2f} STB/day"],
        ["Average Well Performance Score", f"{average_score:.2f}/100"],
    ]
    kpi_table = Table(kpi_data, colWidths=[250, 250], repeatRows=1)
    kpi_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.darkblue),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("PADDING", (0, 0), (-1, -1), 6),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]
        )
    )
    pdf_content.append(kpi_table)
    pdf_content.append(Spacer(1, 15))

    # Well Performance Ranking
    pdf_content.append(
        Paragraph("Well Performance Ranking", pdf_styles["Heading2"])
    )
    ranking_data = [["Rank", "Well Name", "Oil Production (STB/day)", "Score"]]
    for _, well in ranked_wells.iterrows():
        ranking_data.append(
            [
                str(int(well["Rank"])),
                str(well["Well Name"]),
                f"{well['Oil Production']:,.2f}",
                f"{well['Performance Score']:.2f}",
            ]
        )
    ranking_table = Table(
        ranking_data,
        colWidths=[45, 120, 180, 90],
        repeatRows=1,
    )
    ranking_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.darkblue),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("PADDING", (0, 0), (-1, -1), 6),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
            ]
        )
    )
    pdf_content.append(ranking_table)
    pdf_content.append(Spacer(1, 15))

    # Well-wise Production Data
    pdf_content.append(
        Paragraph("Well-wise Production Data", pdf_styles["Heading2"])
    )
    production_data = [
        [
            "Well Name",
            "Oil (STB/day)",
            "Gas (MMSCF/day)",
            "Water (STB/day)",
            "Water Cut (%)",
        ]
    ]
    for _, well in data.iterrows():
        production_data.append(
            [
                str(well["Well Name"]),
                f"{well['Oil Production']:,.2f}",
                f"{well['Gas Production']:,.2f}",
                f"{well['Water Production']:,.2f}",
                f"{well['Water Cut (%)']:.2f}%",
            ]
        )

    production_table = Table(
        production_data,
        colWidths=[75, 105, 105, 105, 95],
        repeatRows=1,
    )
    production_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.darkblue),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("PADDING", (0, 0), (-1, -1), 5),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]
        )
    )
    pdf_content.append(production_table)
    pdf_content.append(Spacer(1, 15))

    # Engineering Alert Summary
    pdf_content.append(
        Paragraph("Engineering Alert Summary", pdf_styles["Heading2"])
    )
    alert_data = [["Well Name", "Status", "Recommendation"]]
    for _, well in alerts_df.iterrows():
        alert_data.append(
            [
                str(well["Well Name"]),
                str(well["Alert Status"]),
                Paragraph(
                    str(well["Engineering Recommendation"]),
                    pdf_styles["BodyText"],
                ),
            ]
        )
    alert_table = Table(
        alert_data,
        colWidths=[85, 75, 325],
        repeatRows=1,
    )
    alert_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.darkblue),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("PADDING", (0, 0), (-1, -1), 5),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]
        )
    )
    pdf_content.append(alert_table)
    pdf_content.append(Spacer(1, 10))
    pdf_content.append(
        Paragraph(
            "Note: Alerts, classifications and performance scores are preliminary "
            "comparative screening outputs. They are not validated industry "
            "standards and must not replace qualified engineering review.",
            pdf_styles["Italic"],
        )
    )

    pdf_doc.build(pdf_content)
    buffer.seek(0)
    return buffer.getvalue()


# ---------------------------------------------------------
# 3. SIDEBAR NAVIGATION AND THRESHOLD SETTINGS
# ---------------------------------------------------------
st.sidebar.title("🛢️ PetroAI Navigation")
page = st.sidebar.radio(
    "Select Module",
    [
        "Dashboard",
        "Production Surveillance",
        "About",
    ],
)

st.sidebar.divider()
st.sidebar.subheader("Alert Threshold Settings")

critical_water_cut_threshold = st.sidebar.number_input(
    "Critical Water Cut (%)",
    min_value=0.0,
    max_value=100.0,
    value=20.0,
    step=1.0,
)
high_water_cut_threshold = st.sidebar.number_input(
    "High Water Cut (%)",
    min_value=0.0,
    max_value=100.0,
    value=10.0,
    step=1.0,
)
low_oil_threshold = st.sidebar.number_input(
    "Low Oil Production (STB/day)",
    min_value=0.0,
    value=400.0,
    step=50.0,
)

if high_water_cut_threshold > critical_water_cut_threshold:
    st.sidebar.warning(
        "High Water Cut threshold critical threshold se zyada hai. "
        "Please thresholds review karein."
    )


# ---------------------------------------------------------
# 4. CSV UPLOAD
# ---------------------------------------------------------
st.sidebar.divider()
st.sidebar.subheader("Production Data")

uploaded_file = st.sidebar.file_uploader(
    "Upload Production CSV",
    type=["csv"],
)

if uploaded_file is not None:
    try:
        raw_data = pd.read_csv(uploaded_file)
        data = prepare_production_data(raw_data)
        data_source_label = f"Uploaded file: {uploaded_file.name}"
    except Exception as error:
        st.error(f"CSV file process nahi ho saki: {error}")
        st.stop()
else:
    data = prepare_production_data(SAMPLE_DATA)
    data_source_label = "Demonstration dataset (sample data)"

st.caption(f"Data source: {data_source_label}")

# ---------------------------------------------------------
# 5. CALCULATIONS USED ACROSS THE APP
# ---------------------------------------------------------
total_oil = float(data["Oil Production"].sum())
total_gas = float(data["Gas Production"].sum())
total_water = float(data["Water Production"].sum())
total_wells = int(len(data))
average_oil = float(data["Oil Production"].mean()) if total_wells else 0.0

highest_well = data.loc[data["Oil Production"].idxmax()]
lowest_well = data.loc[data["Oil Production"].idxmin()]

data["Performance Classification"] = data["Oil Production"].apply(
    lambda value: classify_well_performance(value, average_oil)
)

max_oil = float(data["Oil Production"].max()) if total_wells else 0.0
if max_oil > 0:
    data["Oil Score"] = (data["Oil Production"] / max_oil) * 100
else:
    data["Oil Score"] = 0.0

data["Water Score"] = (100 - data["Water Cut (%)"]).clip(lower=0, upper=100)
data["Performance Score"] = (
    0.60 * data["Oil Score"] + 0.40 * data["Water Score"]
).round(2)

def score_category(score: float) -> str:
    if score >= 80:
        return "Good"
    if score >= 60:
        return "Moderate"
    return "Needs Review"

data["Performance Category"] = data["Performance Score"].apply(score_category)

ranked_wells = (
    data.sort_values("Oil Production", ascending=False)
    .reset_index(drop=True)
    .copy()
)
ranked_wells.insert(0, "Rank", range(1, len(ranked_wells) + 1))

water_cut_ranked = (
    data.sort_values("Water Cut (%)", ascending=False)
    .reset_index(drop=True)
    .copy()
)
water_cut_ranked.insert(0, "Water Cut Rank", range(1, len(water_cut_ranked) + 1))

alerts_df = build_alerts(
    data,
    critical_water_cut_threshold,
    high_water_cut_threshold,
    low_oil_threshold,
)

alert_summary_df = (
    alerts_df[
        [
            "Well Name",
            "Alert Status",
            "Alert Severity",
            "Alert Message",
            "Engineering Recommendation",
        ]
    ]
    .copy()
)

well_scores_df = data[
    [
        "Well Name",
        "Oil Production",
        "Water Cut (%)",
        "Oil Score",
        "Water Score",
        "Performance Score",
        "Performance Category",
    ]
].copy()

average_score = float(data["Performance Score"].mean()) if total_wells else 0.0
highest_score_well = data.loc[data["Performance Score"].idxmax()]
lowest_score_well = data.loc[data["Performance Score"].idxmin()]


# ---------------------------------------------------------
# 6. DASHBOARD
# ---------------------------------------------------------
if page == "Dashboard":
    st.header("Production Dashboard")
    st.write("Quick overview of the uploaded oilfield production data.")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Oil", f"{total_oil:,.0f} STB/day")
    col2.metric("Total Gas", f"{total_gas:,.2f} MMSCF/day")
    col3.metric("Total Water", f"{total_water:,.0f} STB/day")
    col4.metric("Total Wells", total_wells)

    st.subheader("Oil Production Trend by Well")
    chart_data = data.set_index("Well Name")[["Oil Production"]]
    st.bar_chart(chart_data)

    st.subheader("Production Data")
    st.dataframe(data, use_container_width=True)

    col1, col2 = st.columns(2)
    with col1:
        st.success(
            f"Highest Producing Well: {highest_well['Well Name']} "
            f"({highest_well['Oil Production']:,.0f} STB/day)"
        )
    with col2:
        st.info(
            f"Lowest Producing Well: {lowest_well['Well Name']} "
            f"({lowest_well['Oil Production']:,.0f} STB/day)"
        )

    st.subheader("Automated Production Insights")
    st.write(
        f"- Average oil production per well is **{average_oil:,.2f} STB/day**."
    )
    st.write(
        f"- **{highest_well['Well Name']}** has the highest oil production."
    )
    st.write(
        f"- **{lowest_well['Well Name']}** has the lowest oil production."
    )
    st.write(
        f"- Field average water cut is "
        f"**{data['Water Cut (%)'].mean():.2f}%**."
    )

    st.subheader("Production Comparison")
    comparison = data.set_index("Well Name")[
        ["Oil Production", "Water Production"]
    ]
    st.bar_chart(comparison)


# ---------------------------------------------------------
# 7. PRODUCTION SURVEILLANCE
# ---------------------------------------------------------
elif page == "Production Surveillance":
    st.header("Production Surveillance")

    st.subheader("Production KPIs")
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Oil", f"{total_oil:,.0f} STB/day")
    col2.metric("Total Gas", f"{total_gas:,.2f} MMSCF/day")
    col3.metric("Total Water", f"{total_water:,.0f} STB/day")
    col4.metric("Total Wells", total_wells)

    st.subheader("Well Production Ranking")
    st.dataframe(
        ranked_wells[
            ["Rank", "Well Name", "Oil Production", "Gas Production", "Water Production"]
        ],
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Well Performance Analytics")
    performance_summary = (
        data["Performance Classification"].value_counts()
        .rename_axis("Performance Category")
        .reset_index(name="Number of Wells")
    )
    st.dataframe(performance_summary, use_container_width=True, hide_index=True)
    st.bar_chart(
        data.set_index("Well Name")[["Oil Production"]]
    )

    st.subheader("Water Cut Analysis")
    water_cut_columns = [
        "Well Name",
        "Oil Production",
        "Water Production",
        "Water Cut (%)",
    ]
    st.dataframe(
        water_cut_ranked[
            ["Water Cut Rank"] + water_cut_columns
        ],
        use_container_width=True,
        hide_index=True,
    )
    st.bar_chart(
        data.set_index("Well Name")[["Water Cut (%)"]]
    )

    highest_wc_well = data.loc[data["Water Cut (%)"].idxmax()]
    lowest_wc_well = data.loc[data["Water Cut (%)"].idxmin()]
    col1, col2 = st.columns(2)
    col1.warning(
        f"Highest Water Cut: {highest_wc_well['Well Name']} "
        f"({highest_wc_well['Water Cut (%)']:.2f}%)"
    )
    col2.success(
        f"Lowest Water Cut: {lowest_wc_well['Well Name']} "
        f"({lowest_wc_well['Water Cut (%)']:.2f}%)"
    )

    st.subheader("Water Cut vs Oil Production")
    st.scatter_chart(
        data,
        x="Water Cut (%)",
        y="Oil Production",
        color="Performance Category",
    )

    st.subheader("Intelligent Production Comparison")
    for _, well in ranked_wells.iterrows():
        relative = (
            "above" if well["Oil Production"] >= average_oil else "below"
        )
        st.write(
            f"- {well['Well Name']} production is {relative} the field "
            f"average ({average_oil:,.2f} STB/day)."
        )

    st.divider()
    st.subheader("Production Alerts & Monitoring")

    critical_count = int((alerts_df["Alert Status"] == "Critical").sum())
    warning_count = int((alerts_df["Alert Status"] == "Warning").sum())
    normal_count = int((alerts_df["Alert Status"] == "Normal").sum())

    col1, col2, col3 = st.columns(3)
    col1.metric("Critical Alerts", critical_count)
    col2.metric("Warning Alerts", warning_count)
    col3.metric("Normal Wells", normal_count)

    st.subheader("Well-wise Alert Summary")
    st.dataframe(
        alerts_df[
            [
                "Well Name",
                "Oil Production",
                "Water Cut (%)",
                "Alert Status",
                "Alert Severity",
                "Alert Message",
            ]
        ],
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Alert Status Distribution")
    alert_chart = (
        alerts_df["Alert Status"]
        .value_counts()
        .reindex(["Critical", "Warning", "Normal"], fill_value=0)
    )
    st.bar_chart(alert_chart)

    st.subheader("Individual Well Alert Details")
    selected_alert_well = st.selectbox(
        "Select a well to inspect",
        options=alerts_df["Well Name"].tolist(),
        key="alert_well_selector",
    )
    selected_alert = alerts_df[
        alerts_df["Well Name"] == selected_alert_well
    ].iloc[0]

    col1, col2, col3 = st.columns(3)
    col1.metric("Oil Production", f"{selected_alert['Oil Production']:,.2f} STB/day")
    col2.metric("Gas Production", f"{selected_alert['Gas Production']:,.2f} MMSCF/day")
    col3.metric("Water Production", f"{selected_alert['Water Production']:,.2f} STB/day")
    st.write(f"**Water Cut:** {selected_alert['Water Cut (%)']:.2f}%")
    st.write(f"**Alert Status:** {selected_alert['Alert Status']}")
    st.write(f"**Engineering Insight:** {selected_alert['Alert Message']}")
    st.write(
        f"**Engineering Recommendation:** "
        f"{selected_alert['Engineering Recommendation']}"
    )

    st.divider()
    st.subheader("Well Performance Scoring")

    st.caption(
        "Preliminary comparative model: Oil Score 60% + Water Score 40%. "
        "This is not a validated industry-standard scoring method."
    )

    st.dataframe(
        well_scores_df.sort_values("Performance Score", ascending=False),
        use_container_width=True,
        hide_index=True,
    )

    st.subheader("Performance Score Comparison")
    score_chart = data.set_index("Well Name")[["Performance Score"]]
    st.bar_chart(score_chart)

    good_count = int((data["Performance Category"] == "Good").sum())
    moderate_count = int((data["Performance Category"] == "Moderate").sum())
    review_count = int(
        (data["Performance Category"] == "Needs Review").sum()
    )

    st.subheader("Performance Category Distribution")
    category_summary = pd.DataFrame(
        {
            "Performance Category": ["Good", "Moderate", "Needs Review"],
            "Number of Wells": [good_count, moderate_count, review_count],
        }
    )
    st.dataframe(category_summary, use_container_width=True, hide_index=True)
    st.bar_chart(
        category_summary.set_index("Performance Category")
    )

    st.subheader("Overall Field Performance Summary")
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Average Score", f"{average_score:.2f}/100")
    col2.metric("Highest Score", f"{highest_score_well['Performance Score']:.2f}")
    col3.metric("Lowest Score", f"{lowest_score_well['Performance Score']:.2f}")
    col4.metric("Good Wells", good_count)

    if average_score >= 80:
        field_status = "Excellent"
        st.success(f"Overall Field Performance Status: {field_status}")
    elif average_score >= 60:
        field_status = "Satisfactory"
        st.info(f"Overall Field Performance Status: {field_status}")
    else:
        field_status = "Needs Improvement"
        st.warning(f"Overall Field Performance Status: {field_status}")

    st.subheader("Field Performance Insights")
    st.write(
        f"- Highest scoring well: **{highest_score_well['Well Name']}** "
        f"({highest_score_well['Performance Score']:.2f}/100)."
    )
    st.write(
        f"- Lowest scoring well: **{lowest_score_well['Well Name']}** "
        f"({lowest_score_well['Performance Score']:.2f}/100)."
    )
    st.write(
        f"- Category distribution: {good_count} Good, {moderate_count} Moderate, "
        f"{review_count} Needs Review."
    )

    st.divider()
    st.header("Automated Engineering Reports")

    excel_bytes = create_excel_report(
        data,
        well_scores_df,
        alerts_df,
        ranked_wells,
    )
    st.download_button(
        label="Download Excel Performance Report",
        data=excel_bytes,
        file_name="PetroAI_Well_Performance_Report.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        key="download_excel_report",
    )

    if REPORTLAB_AVAILABLE:
        try:
            pdf_bytes = create_pdf_report(
                data,
                ranked_wells,
                alerts_df,
                average_score,
            )
            st.download_button(
                label="Download PDF Engineering Report",
                data=pdf_bytes,
                file_name="PetroAI_Engineering_Report.pdf",
                mime="application/pdf",
                key="download_pdf_report",
            )
        except Exception as error:
            st.error(f"PDF report generate nahi ho saki: {error}")
    else:
        st.warning(
            "PDF report ke liye reportlab dependency install karein: "
            "pip install reportlab"
        )


# ---------------------------------------------------------
# 8. ABOUT PAGE
# ---------------------------------------------------------
elif page == "About":
    st.header("About PetroAI Intelligence Platform")

    st.write(
        """
        PetroAI Intelligence Platform is a petroleum engineering analytics
        prototype designed to support production surveillance, well performance
        evaluation, operational screening, and engineering reporting.
        """
    )

    st.subheader("Current Capabilities")
    st.markdown(
        """
        - CSV-based production data upload
        - Production KPIs and well ranking
        - Water cut analysis and visualization
        - Comparative well performance classification
        - Dynamic production alerts and engineering recommendations
        - Preliminary well performance scoring
        - Automated Excel and PDF engineering reports
        """
    )

    st.subheader("Technology Stack")
    st.markdown(
        """
        - Python
        - Streamlit
        - Pandas
        - OpenPyXL
        - ReportLab
        """
    )

    st.subheader("Important Engineering Disclaimer")
    st.warning(
        "PetroAI is a developing prototype. Alert thresholds and performance "
        "scores are configurable or preliminary comparative screening tools. "
        "They are not validated industry standards and must not be used as "
        "the sole basis for operational, safety, production, or investment "
        "decisions. All findings require review by qualified personnel."
    )

    st.caption("Developed as a petroleum engineering and digital oilfield analytics project.")
