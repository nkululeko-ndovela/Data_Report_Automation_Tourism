import os
import argparse
import logging
import pandas as pd
import matplotlib.pyplot as plt
from datetime import datetime
from io import BytesIO
import schedule, time, smtplib

from reportlab.lib.pagesizes import A4
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Image, Table, TableStyle, PageBreak)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm

from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders


DATA_PATH = "data/tourism_data.xlsx"
REPORTS_DIR = "reports"
CHARTS_DIR = os.path.join(REPORTS_DIR, "charts")
LOGO_PATH = "assets/logo.png"  

EMAIL_SENDER = ""
EMAIL_PASSWORD = ""  # Use App Passwords for Gmail
EMAIL_RECEIVERS = ["","",""]
EMAIL_RECEIVERS = EMAIL_RECEIVERS

EMAIL_SUBJECT = "Eastern Cape Tourism Trends Report – 2024"


logging.basicConfig(format="%(asctime)s - %(levelname)s - %(message)s", level=logging.INFO)


def load_data(path=DATA_PATH):
    if not os.path.exists(path):
        raise FileNotFoundError(f"Data file not found at {path}")
    df = pd.read_excel(path, engine="openpyxl")
    return df

def prepare_df(df):
    df.columns = [c.strip() for c in df.columns]

    if "Travel_Date" in df.columns:
        df["Travel_Date"] = pd.to_datetime(df["Travel_Date"], errors="coerce")
  
    for col in ["Food_Cost", "Guide_Cost", "Accommodation_Cost", "Total_Cost", "Tourists_Per_Booking", "Nights_Stayed"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df

def compute_stats(df):
    stats = {}
    stats["total_bookings"] = int(len(df))
    stats["total_tourists"] = int(df["Tourists_Per_Booking"].sum()) if "Tourists_Per_Booking" in df.columns else 0
    stats["total_revenue"] = float(df["Total_Cost"].sum()) if "Total_Cost" in df.columns else 0.0
    stats["avg_spend_per_booking"] = stats["total_revenue"] / stats["total_bookings"] if stats["total_bookings"] else 0.0


    if "Accommodation_Type" in df.columns:
        accom = df["Accommodation_Type"].value_counts()
    else:
        accom = pd.Series()
    stats["accommodation_breakdown"] = accom

    costs = {}
    if "Food_Cost" in df.columns: costs["Food"] = df["Food_Cost"].sum()
    if "Guide_Cost" in df.columns: costs["Guide"] = df["Guide_Cost"].sum()
    if "Accommodation_Cost" in df.columns: costs["Accommodation"] = df["Accommodation_Cost"].sum()
    stats["costs_breakdown"] = costs

 
    if "Travel_Agent" in df.columns and "Total_Cost" in df.columns:
        stats["revenue_by_agent"] = df.groupby("Travel_Agent")["Total_Cost"].sum().sort_values(ascending=False)
    else:
        stats["revenue_by_agent"] = pd.Series()


    if "Travel_Date" in df.columns and df["Travel_Date"].notnull().any():
        monthly = df.groupby(df["Travel_Date"].dt.to_period("M"))["Tourists_Per_Booking"].sum()
        monthly.index = monthly.index.to_timestamp()
        stats["tourists_trend"] = monthly
    else:
        stats["tourists_trend"] = pd.Series()

    stats["top_places"] = df["Visited_Places"].value_counts().head(10) if "Visited_Places" in df.columns else pd.Series()

    stats["visitor_origins"] = df["Place_of_Origin"].value_counts().head(12) if "Place_of_Origin" in df.columns else pd.Series()

    return stats

def ensure_dirs():
    os.makedirs(REPORTS_DIR, exist_ok=True)
    os.makedirs(CHARTS_DIR, exist_ok=True)

def make_charts(df, stats):
    ensure_dirs()
  
    pie_path = None
    if not stats["accommodation_breakdown"].empty:
        fig = plt.figure(figsize=(6,4))
        stats["accommodation_breakdown"].plot.pie(autopct="%1.1f%%", startangle=90)
        plt.title("Accommodation Type Breakdown")
        plt.ylabel("")
        pie_path = os.path.join(CHARTS_DIR, "accommodation_pie.png")
        plt.tight_layout(); fig.savefig(pie_path, bbox_inches="tight"); plt.close(fig)
    stats["accommodation_pie"] = pie_path


    costs_path = None
    if stats["costs_breakdown"]:
        fig = plt.figure(figsize=(6,4))
        names = list(stats["costs_breakdown"].keys())
        vals = list(stats["costs_breakdown"].values())
        plt.bar(names, vals)
        plt.title("Cost Breakdown by Category (Total)")
        plt.ylabel("Amount (ZAR)")
        costs_path = os.path.join(CHARTS_DIR, "costs_bar.png")
        plt.tight_layout(); fig.savefig(costs_path, bbox_inches="tight"); plt.close(fig)
    stats["costs_bar"] = costs_path


    rev_path = None
    if not stats["revenue_by_agent"].empty:
        fig = plt.figure(figsize=(7,4))
        stats["revenue_by_agent"].plot.bar()
        plt.title("Revenue by Travel Agent")
        plt.ylabel("Total Revenue (ZAR)")
        plt.xticks(rotation=30, ha="right")
        rev_path = os.path.join(CHARTS_DIR, "revenue_by_agent.png")
        plt.tight_layout(); fig.savefig(rev_path, bbox_inches="tight"); plt.close(fig)
    stats["revenue_by_agent_chart"] = rev_path


    trend_path = None
    if not stats["tourists_trend"].empty:
        fig = plt.figure(figsize=(7,4))
        stats["tourists_trend"].plot(marker="o")
        plt.title("Tourists per Month")
        plt.ylabel("Number of Tourists")
        plt.xlabel("Month")
        plt.xticks(rotation=30)
        trend_path = os.path.join(CHARTS_DIR, "tourists_trend.png")
        plt.tight_layout(); fig.savefig(trend_path, bbox_inches="tight"); plt.close(fig)
    stats["tourists_trend_chart"] = trend_path

    return stats


def build_pdf(stats, df, output_pdf):
    styles = getSampleStyleSheet()
    normal = styles["Normal"]
    heading = styles["Heading1"]
    small = ParagraphStyle("small", parent=normal, fontSize=9, leading=11)

    doc = SimpleDocTemplate(output_pdf, pagesize=A4,
                            rightMargin=18, leftMargin=18, topMargin=18, bottomMargin=18)
    elems = []


    elems.append(Paragraph("Eastern Cape Tourism Trends Report – 2024", styles["Title"]))
    elems.append(Spacer(1,6))
    elems.append(Paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", small))
    elems.append(Spacer(1,12))


    intro_lines = (
        "Dear Eastern Cape Tourism Stakeholders,<br/><br/>"
        "I hope this message finds you well. My name is <b>Ree Ndovela</b>, and I am a data analyst with a passion for leveraging "
        "data-driven insights to improve and grow the tourism sector. I have recently conducted an analysis of tourism trends in the "
        "Eastern Cape Wild Coast, using data mined from the internet and social media. While the data is not 100% exhaustive, it "
        "highlights key challenges and opportunities that can help drive strategic decision-making for sustainable tourism growth."
    )
    elems.append(Paragraph(intro_lines, small))
    elems.append(Spacer(1,12))


    findings = (
        f"<b>Key Findings from the Analysis (sample data):</b><br/>"
        f"• Total bookings analysed: {stats['total_bookings']}<br/>"
        f"• Total tourists (sum of booking sizes): {stats['total_tourists']}<br/>"
        f"• Total revenue (sample): R{stats['total_revenue']:.2f}<br/>"
        f"• Average spend per booking: R{stats['avg_spend_per_booking']:.2f}<br/>"
    )
    elems.append(Paragraph(findings, normal))
    elems.append(Spacer(1,12))


    elems.append(Paragraph("<b>Accommodation Trends</b>", styles["Heading2"]))
    accom = stats["accommodation_breakdown"]
    if not accom.empty:

        table_data = [["Accommodation Type", "Bookings", "Share (%)"]]
        total = accom.sum()
        for idx, val in accom.items():
            table_data.append([str(idx), int(val), f"{(val/total*100):.2f}%"])
        t = Table(table_data, colWidths=[150,80,80])
        t.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#003366")),
            ("TEXTCOLOR",(0,0),(-1,0),colors.white),
            ("ALIGN",(0,0),(-1,-1),"CENTER"),
            ("GRID",(0,0),(-1,-1),0.4,colors.grey),
            ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
        ]))
        elems.append(t)
        elems.append(Spacer(1,8))
        if stats.get("accommodation_pie"):
            elems.append(Image(stats["accommodation_pie"], width=120*mm, height=70*mm))
    else:
        elems.append(Paragraph("No accommodation data available.", normal))
    elems.append(PageBreak())


    elems.append(Paragraph("<b>Cost Breakdown</b>", styles["Heading2"]))
    costs = stats["costs_breakdown"]
    if costs:
        table_data = [["Category", "Total (ZAR)"]]
        for k, v in costs.items():
            table_data.append([k, f"R{v:,.2f}"])
        t2 = Table(table_data, colWidths=[200,120])
        t2.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,0),colors.lightgrey),
            ("GRID",(0,0),(-1,-1),0.4,colors.grey),
            ("ALIGN",(0,0),(-1,-1),"CENTER"),
            ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
        ]))
        elems.append(t2)
        elems.append(Spacer(1,8))
        if stats.get("costs_bar"):
            elems.append(Image(stats["costs_bar"], width=150*mm, height=80*mm))
    else:
        elems.append(Paragraph("No cost data available.", normal))
    elems.append(Spacer(1,12))

    if stats.get("revenue_by_agent_chart"):
        elems.append(Paragraph("<b>Revenue by Travel Agent</b>", styles["Heading2"]))
        elems.append(Image(stats["revenue_by_agent_chart"], width=150*mm, height=80*mm))
        elems.append(Spacer(1,12))

    if stats.get("tourists_trend_chart"):
        elems.append(Paragraph("<b>Tourists Trend (Monthly)</b>", styles["Heading2"]))
        elems.append(Image(stats["tourists_trend_chart"], width=150*mm, height=80*mm))
    elems.append(PageBreak())


    elems.append(Paragraph("<b>Top Visited Places</b>", styles["Heading2"]))
    top = stats["top_places"]
    if not top.empty:
        table_data = [["Place", "Bookings"]]
        for k, v in top.items():
            table_data.append([str(k), int(v)])
        t3 = Table(table_data, colWidths=[220,80])
        t3.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.lightgrey),("GRID",(0,0),(-1,-1),0.4,colors.grey)]))
        elems.append(t3)
    else:
        elems.append(Paragraph("No visited places data.", normal))
    elems.append(Spacer(1,12))


    elems.append(Paragraph("<b>Visitor Origins</b>", styles["Heading2"]))
    orig = stats["visitor_origins"]
    if not orig.empty:
        table_data = [["Origin","Bookings"]]
        for k,v in orig.items():
            table_data.append([str(k), int(v)])
        t4 = Table(table_data, colWidths=[220,80])
        t4.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.lightgrey),("GRID",(0,0),(-1,-1),0.4,colors.grey)]))
        elems.append(t4)
    else:
        elems.append(Paragraph("No origin data.", normal))
    elems.append(Spacer(1,12))

 
    insights = (
        "<b>Insights & Recommendations:</b><br/>"
        "• Improve tourism safety measures and crime reporting systems, especially for camping tourists and solo travellers.<br/>"
        "• Develop data-driven marketing strategies to highlight hotspots and attract more visitors.<br/>"
        "• Optimize accommodation and tour offerings based on demand trends.<br/>"
        "• Support infrastructure planning to enhance accessibility and tourism experience.<br/><br/>"
        "NB: This data is a pilot sample and not 100% accurate."
    )
    elems.append(Paragraph(insights, normal))
    elems.append(Spacer(1,18))


    signature = (
        "Best regards,<br/><br/>"
        "<b>Ree Ndovela</b><br/>"
        "Honour's Degree in Information Technology, specialising with Data.<br/><br/>"
        "📧 mnyamenihomestay@gmail.com<br/>"
        "📞 078 185 1046<br/>"
        "📍 Mnyameni Homestay, Bizana"
    )
    elems.append(Paragraph(signature, normal))

    doc.build(elems)
    return output_pdf


def send_email_with_attachment(subject, body_text, attachment_path):
    msg = MIMEMultipart()
    msg["From"] = EMAIL_SENDER
    
    msg["To"] = ", ".join(EMAIL_RECEIVERS)
    msg["Subject"] = subject

    msg.attach(MIMEText(body_text, "plain"))

    with open(attachment_path, "rb") as f:
        part = MIMEBase("application", "pdf")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(attachment_path)}"')
    msg.attach(part)

    try:
        with smtplib.SMTP("smtp.gmail.com", 587) as server:
            server.starttls()
            server.login(EMAIL_SENDER, EMAIL_PASSWORD)
            server.send_message(msg)
        logging.info(f"Email sent to: {EMAIL_RECEIVERS}")
    except Exception as e:
        logging.error("Error sending email: %s", e)
        raise


def job():
    logging.info("Starting report job...")
    df = load_data()
    df = prepare_df(df)
    stats = compute_stats(df)
    stats = make_charts(df, stats)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_pdf = os.path.join(REPORTS_DIR, f"Eastern_Cape_Tourism_Report_{timestamp}.pdf")
    build_pdf(stats, df, output_pdf)  
    logging.info("PDF saved to %s", output_pdf)

    email_body = (
        "Dear Eastern Cape Tourism Stakeholders,\n\n"
        "Please find attached the Eastern Cape Tourism Trends Report (sample data). The report contains analysis, charts and recommendations.\n\n"
        f"Total bookings analysed: {stats['total_bookings']}\n"
        f"Total tourists (sum of booking sizes): {stats['total_tourists']}\n"
        f"Total revenue (sample): R{stats['total_revenue']:.2f}\n"
        f"Average spend per booking: R{stats['avg_spend_per_booking']:.2f}\n\n"
        "Best regards,\nRee Ndovela\nmnyamenihomestay@gmail.com\n078 185 1046\n"
    )

    send_email_with_attachment(EMAIL_SUBJECT, email_body, output_pdf)
    logging.info("Job finished.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Tourism report automation")
    parser.add_argument("--test", action="store_true", help="Send report immediately for testing")
    args = parser.parse_args()

    ensure_dirs()
   
    if args.test:
        logging.info("Running immediate test job...")
        job()
    else:

        logging.info("Running initial job now (test send)...")
        job()
     
        schedule.every().monday.at("09:00").do(job)
        logging.info("Scheduler started: will run every Monday at 09:00")
        while True:
            schedule.run_pending()
            time.sleep(60)
