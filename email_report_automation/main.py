import os
import pandas as pd
import matplotlib.pyplot as plt
from datetime import datetime
from io import BytesIO


from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image, Table, TableStyle, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm

import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders


DATA_XLSX = "data/tourism_data.xlsx"
DATA_CSV = "data/tourism_data.csv"
REPORTS_DIR = "reports"
CHARTS_DIR = os.path.join(REPORTS_DIR, "charts")

EMAIL_SENDER = "@gmail"          # replace with your email
EMAIL_PASSWORD = "password"     # Gmail App Password
EMAIL_RECEIVER = "email" # recipient email

EMAIL_SUBJECT = "Eastern Cape Tourism Trends Report – 2024"

os.makedirs(REPORTS_DIR, exist_ok=True)
os.makedirs(CHARTS_DIR, exist_ok=True)


def load_data():
    if os.path.exists(DATA_XLSX):
        df = pd.read_excel(DATA_XLSX, engine="openpyxl")
    elif os.path.exists(DATA_CSV):
        df = pd.read_csv(DATA_CSV)
    else:
        raise FileNotFoundError(f"Place your data file at {DATA_XLSX} or {DATA_CSV}")
    return df

def clean_and_prepare(df):
    df.columns = [c.strip() for c in df.columns]

    if 'Travel_Date' in df.columns:
        df['Travel_Date'] = pd.to_datetime(df['Travel_Date'], errors='coerce')
    cost_cols = ['Food_Cost', 'Guide_Cost', 'Accommodation_Cost', 'Total_Cost']
    for c in cost_cols:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)

    if 'Tourists_Per_Booking' in df.columns:
        df['Tourists_Per_Booking'] = pd.to_numeric(df['Tourists_Per_Booking'], errors='coerce').fillna(0)
    return df


def generate_stats_and_charts(df):
    stats = {}


    stats['total_bookings'] = len(df)
    stats['total_tourists'] = int(df['Tourists_Per_Booking'].sum()) if 'Tourists_Per_Booking' in df.columns else 0
    stats['total_revenue'] = float(df['Total_Cost'].sum()) if 'Total_Cost' in df.columns else 0.0
    stats['avg_spend_per_booking'] = stats['total_revenue'] / stats['total_bookings'] if stats['total_bookings'] else 0

    if 'Accommodation_Type' in df.columns:
        accom_counts = df['Accommodation_Type'].value_counts()
        stats['accommodation_breakdown'] = accom_counts
  
        plt.figure(figsize=(6,4))
        accom_counts.plot.pie(autopct='%1.1f%%')
        plt.ylabel('')
        plt.title('Accommodation Type Breakdown')
        pie_path = os.path.join(CHARTS_DIR, 'accommodation_pie.png')
        plt.savefig(pie_path, bbox_inches='tight')
        plt.close()
        stats['accommodation_pie'] = pie_path
    else:
        stats['accommodation_breakdown'] = pd.Series()
        stats['accommodation_pie'] = None

    cost_cols_map = {
        'Food_Cost': 'Food',
        'Guide_Cost': 'Guide',
        'Accommodation_Cost': 'Accommodation'
    }
    present_costs = {v: df[k].sum() for k,v in cost_cols_map.items() if k in df.columns}
    stats['costs_breakdown'] = present_costs
    if present_costs:
        plt.figure(figsize=(6,4))
        names = list(present_costs.keys())
        vals = list(present_costs.values())
        plt.bar(names, vals)
        plt.title('Cost Breakdown by Category (Total)')
        plt.ylabel('Amount (ZAR)')
        bar_costs_path = os.path.join(CHARTS_DIR, 'costs_bar.png')
        plt.savefig(bar_costs_path, bbox_inches='tight')
        plt.close()
        stats['costs_bar'] = bar_costs_path
    else:
        stats['costs_bar'] = None

    if 'Travel_Agent' in df.columns and 'Total_Cost' in df.columns:
        rev_by_agent = df.groupby('Travel_Agent')['Total_Cost'].sum().sort_values(ascending=False)
        plt.figure(figsize=(7,4))
        rev_by_agent.plot.bar()
        plt.title('Revenue by Travel Agent')
        plt.ylabel('Total Revenue (ZAR)')
        plt.xticks(rotation=30, ha='right')
        rev_agent_path = os.path.join(CHARTS_DIR, 'revenue_by_agent.png')
        plt.savefig(rev_agent_path, bbox_inches='tight')
        plt.close()
        stats['revenue_by_agent'] = rev_agent_path
    else:
        stats['revenue_by_agent'] = None

    if 'Travel_Date' in df.columns and df['Travel_Date'].notnull().any():
        counts_by_date = df.groupby(df['Travel_Date'].dt.to_period('M'))['Tourists_Per_Booking'].sum()
        counts_by_date.index = counts_by_date.index.to_timestamp()
        plt.figure(figsize=(7,4))
        counts_by_date.plot(marker='o')
        plt.title('Tourists per Month')
        plt.ylabel('Number of Tourists')
        plt.xlabel('Month')
        plt.xticks(rotation=30)
        trend_path = os.path.join(CHARTS_DIR, 'tourists_trend.png')
        plt.savefig(trend_path, bbox_inches='tight')
        plt.close()
        stats['tourists_trend'] = trend_path
    else:
        stats['tourists_trend'] = None


    if 'Visited_Places' in df.columns:
        top_places = df['Visited_Places'].value_counts().head(10)
        stats['top_places'] = top_places
    else:
        stats['top_places'] = pd.Series()


    if 'Place_of_Origin' in df.columns:
        origins = df['Place_of_Origin'].value_counts()
        stats['visitor_origins'] = origins
    else:
        stats['visitor_origins'] = pd.Series()

    return stats

def build_pdf_report(df, stats, output_pdf_path):
    doc = SimpleDocTemplate(output_pdf_path, pagesize=A4,
                            rightMargin=20, leftMargin=20, topMargin=30, bottomMargin=20)
    styles = getSampleStyleSheet()
    normal = styles['Normal']
    heading = styles['Heading1']
    heading.alignment = 0

    elems = []


    elems.append(Paragraph("Eastern Cape Tourism Trends Report – 2024", styles['Title']))
    elems.append(Spacer(1,12))
    subtitle_style = ParagraphStyle('subtitle', parent=normal, fontSize=10, leading=12)
    elems.append(Paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", subtitle_style))
    elems.append(Spacer(1,12))

    # Executive summary (using your text + computed numbers)
    exec_text = f"""
    Dear Eastern Cape Tourism Stakeholders,<br/><br/>
    I hope this message finds you well. My name is <b>Ree Ndovela</b>, and I am a data analyst with a passion for leveraging data-driven insights to improve and grow the tourism sector. I have recently conducted an analysis of tourism trends in the Eastern Cape Wild Coast, using data mined from the internet and social media. While the data is not 100% exhaustive, it highlights key challenges and opportunities that can help drive strategic decision-making for sustainable tourism growth.<br/><br/>
    <b>Key Findings from the Analysis (sample data):</b><br/>
    • Total bookings analysed: {stats['total_bookings']}<br/>
    • Total tourists (sum of booking sizes): {stats['total_tourists']}<br/>
    • Total revenue (sample): R{stats['total_revenue']:.2f}<br/>
    • Average spend per booking: R{stats['avg_spend_per_booking']:.2f}<br/>
    """
    elems.append(Paragraph(exec_text, normal))
    elems.append(Spacer(1,12))

    elems.append(Paragraph("<b>Accommodation Trends</b>", styles['Heading2']))
    if stats.get('accommodation_breakdown') is not None and not stats['accommodation_breakdown'].empty:
        accom_table_data = [["Accommodation Type", "Bookings", "Share (%)"]]
        total = stats['accommodation_breakdown'].sum()
        for idx, val in stats['accommodation_breakdown'].items():
            accom_table_data.append([idx, int(val), f"{(val/total*100):.2f}%"])
        t = Table(accom_table_data, hAlign='LEFT', colWidths=[120, 60, 80])
        t.setStyle(TableStyle([('BACKGROUND',(0,0),(2,0),colors.lightgrey),
                               ('GRID',(0,0),(-1,-1),0.5,colors.grey)]))
        elems.append(t)
        elems.append(Spacer(1,6))
        if stats.get('accommodation_pie'):
            elems.append(Image(stats['accommodation_pie'], width=140*mm, height=80*mm))
    else:
        elems.append(Paragraph("No accommodation data available.", normal))
    elems.append(PageBreak())


    elems.append(Paragraph("<b>Cost Breakdown</b>", styles['Heading2']))
    if stats.get('costs_breakdown'):
        cost_table = [["Category", "Total (ZAR)"]]
        for k,v in stats['costs_breakdown'].items():
            cost_table.append([k, f"R{v:,.2f}"])
        t2 = Table(cost_table, hAlign='LEFT', colWidths=[150,120])
        t2.setStyle(TableStyle([('BACKGROUND',(0,0),(1,0),colors.lightgrey),
                                ('GRID',(0,0),(-1,-1),0.5,colors.grey)]))
        elems.append(t2)
        elems.append(Spacer(1,6))
        if stats.get('costs_bar'):
            elems.append(Image(stats['costs_bar'], width=150*mm, height=80*mm))
    else:
        elems.append(Paragraph("No cost data available.", normal))

    elems.append(Spacer(1,12))


    if stats.get('revenue_by_agent'):
        elems.append(Paragraph("<b>Revenue by Travel Agent</b>", styles['Heading2']))
        elems.append(Image(stats['revenue_by_agent'], width=150*mm, height=80*mm))
        elems.append(Spacer(1,12))


    if stats.get('tourists_trend'):
        elems.append(Paragraph("<b>Tourists Trend (Monthly)</b>", styles['Heading2']))
        elems.append(Image(stats['tourists_trend'], width=150*mm, height=80*mm))
        elems.append(Spacer(1,12))

    elems.append(PageBreak())

 
    elems.append(Paragraph("<b>Top Visited Places</b>", styles['Heading2']))
    if not stats['top_places'].empty:
        places_table = [["Place", "Bookings"]]
        for idx, val in stats['top_places'].items():
            places_table.append([idx, int(val)])
        t3 = Table(places_table, hAlign='LEFT', colWidths=[180,80])
        t3.setStyle(TableStyle([('BACKGROUND',(0,0),(1,0),colors.lightgrey),
                                ('GRID',(0,0),(-1,-1),0.5,colors.grey)]))
        elems.append(t3)
    else:
        elems.append(Paragraph("No visited places data.", normal))
    elems.append(Spacer(1,12))

    elems.append(Paragraph("<b>Visitor Origins</b>", styles['Heading2']))
    if not stats['visitor_origins'].empty:
        origins_table = [["Origin", "Bookings"]]
        for idx, val in stats['visitor_origins'].items():
            origins_table.append([idx, int(val)])
        t4 = Table(origins_table, hAlign='LEFT', colWidths=[180,80])
        t4.setStyle(TableStyle([('BACKGROUND',(0,0),(1,0),colors.lightgrey),
                                ('GRID',(0,0),(-1,-1),0.5,colors.grey)]))
        elems.append(t4)
    else:
        elems.append(Paragraph("No origin data.", normal))

    elems.append(Spacer(1,12))


    insights = """
    <b>Insights & Recommendations:</b><br/>
    • Improve tourism safety measures and crime reporting systems, especially for camping tourists and solo travellers.<br/>
    • Develop data-driven marketing strategies to highlight hotspots and attract more visitors.<br/>
    • Optimize accommodation and tour offerings based on demand trends.<br/>
    • Support infrastructure planning to enhance accessibility and tourism experience.<br/><br/>
    NB: This data is a pilot sample and not 100% accurate.
    """
    elems.append(Paragraph(insights, normal))
    elems.append(Spacer(1,18))

  
    contact = """
    Best regards,<br/><br/>
    <b>Ree Ndovela</b><br/>
    Honour's Degree in Information Technology, specialising with Data.<br/><br/>
    📧 mnyamenihomestay@gmail.com<br/>
    📞 078 185 1046<br/>
    📍 Mnyameni Homestay, Bizana
    """
    elems.append(Paragraph(contact, normal))

    doc.build(elems)
    return output_pdf_path


def send_email_with_attachment(subject, body_text, attachment_path):
    msg = MIMEMultipart()
    msg['From'] = EMAIL_SENDER
    msg['To'] = EMAIL_RECEIVER
    msg['Subject'] = subject


    from email.mime.text import MIMEText
    msg.attach(MIMEText(body_text, 'plain'))


    with open(attachment_path, "rb") as f:
        part = MIMEBase('application', 'pdf')
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header('Content-Disposition', f'attachment; filename="{os.path.basename(attachment_path)}"')
    msg.attach(part)

  
    try:
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(EMAIL_SENDER, EMAIL_PASSWORD)
        server.send_message(msg)
        server.quit()
        print("Email sent successfully!")
    except Exception as e:
        print("Error sending email:", e)
        raise


def build_email_body(stats):

    body = f"""Dear Eastern Cape Tourism Stakeholders,

I hope this email finds you well. My name is Ree Ndovela, and I am a data analyst with a passion for leveraging data-driven insights to improve and grow the tourism sector. I have recently conducted an analysis of tourism trends in the Eastern Cape Wild Coast, using data mined from the internet and social media. While the data is not 100% exhaustive, it highlights key challenges and opportunities that can help drive strategic decision-making for sustainable tourism growth.

Key Findings from the Analysis:

Accommodation Trends: {format_accommodation_summary(stats)}
Tourism Hotspots: Popular destinations in this sample include {format_top_places(stats)}.
Crime Impact: Camping tourists and solo travellers without guides report higher crime incidents, affecting visitor safety and tourism appeal.
Revenue Correlation: Areas with well-maintained roads see higher tourist volumes and revenue, emphasizing the need for infrastructure investment.

Proposal for Collaboration:

I would love the opportunity to work with ECSATOURISM, lodges, municipalities, and other key stakeholders to:

1. Improve tourism safety measures and crime reporting systems.
2. Develop data-driven marketing strategies to attract more visitors.
3. Optimize accommodation and tour offerings based on demand trends.
4. Support infrastructure planning to enhance accessibility and tourism experience.

I am open to discussions on how we can use data analytics to address challenges and drive growth in the sector. Please let me know a suitable time to connect and explore potential collaboration opportunities.

NB: This data is a pilot sample and not 100% accurate.

Looking forward to your response.

Best regards,

Ree Ndovela

Honour's Degree in Information Technology, specialising with Data.

📧 mnyamenihomestay@gmail.com
📞 0781851046
📍 Mnyameni Homestay, Bizana
"""
    return body

def format_accommodation_summary(stats):
    s = stats.get('accommodation_breakdown')
    if s is None or s.empty:
        return "No accommodation data available."
    total = s.sum()
    parts = []
    for idx, val in s.items():
        parts.append(f"{idx} ({(val/total*100):.1f}%)")
    return ", ".join(parts)

def format_top_places(stats):
    tp = stats.get('top_places')
    if tp is None or tp.empty:
        return "N/A"
    return ", ".join(tp.index.astype(str).tolist())


def main():
    print("Loading data...")
    df = load_data()
    df = clean_and_prepare(df)
    print("Generating stats and charts...")
    stats = generate_stats_and_charts(df)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_pdf = os.path.join(REPORTS_DIR, f"Eastern_Cape_Tourism_Report_{timestamp}.pdf")
    print("Building PDF report...")
    pdf_path = build_pdf_report(df, stats, output_pdf)

    print("Preparing email...")
    email_body = build_email_body(stats)


    print("PDF report saved to:", pdf_path)
    print("Sending email to:", EMAIL_RECEIVER)
    send_email_with_attachment(EMAIL_SUBJECT, email_body, pdf_path)
    print("Done.")

if __name__ == "__main__":
    main()
