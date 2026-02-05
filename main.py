import logging
import pandas as pd
import json
from datetime import date
import smtplib
from email.message import EmailMessage



#Setup Logging (VERY IMPORTANT)
logging.basicConfig(
    filename="logs/automation.log",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

logging.info("Automation script started")





#Load Data (Data Collection)
try:
    orders = pd.read_csv("data/orders.csv")
    shipping = pd.read_csv("data/shipping.csv")

    with open("data/payments.json") as f:
        payments = pd.DataFrame(json.load(f))

    logging.info("Data loaded successfully")

except Exception as e:
    logging.error(f"Data loading failed: {e}")
    raise





#Data Processing & Calculations
try:
    orders["total_price"] = orders["quantity"] * orders["unit_price"]

    total_sales = orders["total_price"].sum()
    failed_payments = payments[payments["status"] == "Failed"]
    delayed_shipments = shipping[shipping["shipping_status"] == "Delayed"]

    logging.info("Data processing completed")

except Exception as e:
    logging.error(f"Processing error: {e}")
    raise





#Generate Excel Report
report_path = f"reports/daily_report_{date.today()}.xlsx"

try:
    with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
        orders.to_excel(writer, sheet_name="Orders", index=False)
        payments.to_excel(writer, sheet_name="Payments", index=False)
        delayed_shipments.to_excel(writer, sheet_name="Shipping Issues", index=False)

    logging.info("Excel report generated")

except Exception as e:
    logging.error(f"Report generation failed: {e}")
    raise







#Email Automation (SMTP)
EMAIL_ADDRESS = "ravindu.01999@gmail.com"
EMAIL_PASSWORD = "hatb phxl dvmr lulr"

try:
    msg = EmailMessage()
    msg["Subject"] = "Daily Sales Report"
    msg["From"] = EMAIL_ADDRESS
    msg["To"] = "ravindu0032@gmail.com"

    msg.set_content(f"""
Daily Report Summary

Total Sales: ${total_sales}
Failed Payments: {len(failed_payments)}
Delayed Shipments: {len(delayed_shipments)}
""")

    with open(report_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="octet-stream",
            filename=report_path
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
        smtp.send_message(msg)

    logging.info("Email sent successfully")

except Exception as e:
    logging.error(f"Email sending failed: {e}")
