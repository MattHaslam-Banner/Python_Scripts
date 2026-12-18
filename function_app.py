# https://learn.microsoft.com/en-us/azure/azure-functions/add-bindings-existing-function?tabs=python-v2%2Cisolated-process%2Cnode-v4&pivots=programming-language-python

# import sys
#
# sys.path.append("./custom_packages")

from sys import prefix

from azure.identity import DefaultAzureCredential
import azure.functions as func
from azure.keyvault.secrets import SecretClient
from azure.storage.blob import BlobServiceClient
import base64
from datetime import UTC, datetime, timezone, timedelta
from collections import defaultdict
from io import StringIO, BytesIO
import logging
import os
from openpyxl import load_workbook
from openpyxl.styles import Border, Side, Font
import pandas as pd
import pyodbc
from sendgrid import SendGridAPIClient
from sendgrid.helpers.mail import Mail, Attachment, FileContent, FileName, FileType, Disposition
from azure.storage.blob import BlobServiceClient, generate_blob_sas, BlobSasPermissions, ContentSettings
from sqlalchemy import create_engine, text
import urllib
import json
import csv
import io
import logging
import tempfile
from PyPDF2 import PdfReader
from openai import AzureOpenAI
import fitz
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    PageBreak,
    Table,
    TableStyle
)
from reportlab.lib import colors
import zipfile
import uuid

# import time
app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)

def set_secret(secret_value: str, secret_name: str):
    """ """
    # Read Key Vault
    key_vault_url = os.environ["KEY_VAULT"]
    credential = DefaultAzureCredential(
        managed_identity_client_id="c168f556-9145-40a8-8f27-90f39a026f28"
    )
    client = SecretClient(vault_url=key_vault_url, credential=credential)

    # Return secret
    set_secret = client.set_secret(secret_name, secret_value)
    return set_secret


def get_secret(secret_name: str):
    """
    """
    # Read Key Vault
    key_vault_url = os.environ["KEY_VAULT"]
    credential = DefaultAzureCredential(
        managed_identity_client_id="c168f556-9145-40a8-8f27-90f39a026f28"
    )
    client = SecretClient(vault_url=key_vault_url, credential=credential)

    # Return secret
    retrieved_secret = client.get_secret(secret_name)
    return retrieved_secret.value


def read_data():
    """

    :return:
    """
    # Define your Azure SQL Database connection_db details
    server_name = "ban-powbi-sql-01.database.windows.net"
    database_name = "banner-platform"
    driver = (
        "{ODBC Driver 18 for SQL Server}"  # Use the appropriate driver version
    )
    sqlserver_username = get_secret("ban-powbi-sql-01-username")
    sqlserver_password = get_secret("ban-powbi-sql-01-password")
    connection_string = f"DRIVER={driver};SERVER={server_name};DATABASE={database_name};UID={sqlserver_username};PWD={sqlserver_password};TrustServerCertificate=yes"

    # Generate connection
    connection = pyodbc.connect(connection_string)

    # Queries for price, stock, and sales
    query_price = "SELECT * FROM clean_swi_txbannerwebplatform.PriceBySchool"
    query_stock = "SELECT * FROM clean_swi_txbannerwebplatform.StockBySchool"
    query_sales = "SELECT * FROM clean_swi_txbannerwebplatform.SalesBySchool"
    query_recipients = "SELECT * FROM clean_swi_txbannerwebplatform.PurchaseOrderFormRecipients"

    # Extract dataframes
    df_price = pd.read_sql(query_price, connection)
    df_stock = pd.read_sql(query_stock, connection)
    df_sales = pd.read_sql(query_sales, connection)
    df_recipients = pd.read_sql(query_recipients, connection)

    # Return Dataframes
    return df_price, df_stock, df_sales, df_recipients


def build_excel(
    df_price: pd.DataFrame,
    df_stock: pd.DataFrame,
    df_sales: pd.DataFrame,
    recipient: pd.Series
):
    """

    :param df_price:
    :param df_stock:
    :param df_sales:
    :param school_name:
    :return:
    """
    school_name = recipient.SchoolName
    account_number = recipient.AccountNumber

    # Filter data
    df_price_school = df_price[df_price["Customer"] == school_name].copy()
    df_stock_school = df_stock[df_stock["Customer"] == school_name].copy()
    df_sales_school = df_sales[df_sales["Customer"] == school_name].copy()

    # Create new sheet
    df_po_school = df_price_school.copy()
    df_po_school = df_po_school[["ItemId", "Name", "ColourName", "SizeName", "Price"]].copy()
    df_po_school.columns = ["c1", "c2", "c3", "c4", "c5"]
    df_po_school["c6"] = ""
    df_po_school = df_po_school.sort_values(by=["c2", "c3", "c4"])
    len_po = df_po_school.shape[0]

    # Padding
    df_padding = pd.DataFrame([
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
        {'c1': '', 'c2': '', 'c3': '', 'c4': '', 'c5': '', 'c6': ''},
    ])
    df_po_school = pd.concat([df_padding, df_po_school], axis=0, ignore_index=True)
    df_po_school["c0"] = ""
    df_po_school = df_po_school[["c0", "c1", "c2", "c3", "c4", "c5", "c6"]]

    # Update values
    df_po_school.iat[10, 1] = "Item Number"
    df_po_school.iat[10, 2] = "Name"
    df_po_school.iat[10, 3] = "Colour"
    df_po_school.iat[10, 4] = "Size"
    df_po_school.iat[10, 5] = "Price"
    df_po_school.iat[10, 6] = "Quantity"
    df_po_school.iat[10, 1] = "Item Number"
    df_po_school.iat[4, 1] = "Account Number"
    df_po_school.iat[5, 1] = "Purchase Order"
    df_po_school.iat[6, 1] = "FAO"
    df_po_school.iat[7, 1] = "Delivery Address"

    # Create writer
    buffer = BytesIO()
    # Write DataFrames to BytesIO without calling save()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df_po_school.to_excel(writer, sheet_name='Form', index=False, header=False)
        # df_price_school.to_excel(writer, sheet_name='Price', index=False)
        df_stock_school.to_excel(writer, sheet_name='Stock', index=False)
        df_sales_school.to_excel(writer, sheet_name='Sales', index=False)
    buffer.seek(0)

    # Improve formatting
    # Load the workbook from the buffer
    wb = load_workbook(buffer)
    ws = wb['Form']  # Access the 'Items' sheet
    ws.sheet_view.showGridLines = False

    # Apply currency format to the 'Price' column (column B, starting from row 2)
    for row in ws.iter_rows(min_row=12, min_col=6, max_col=6):  # Assuming 'Price' is in column B
        for cell in row:
            cell.number_format = u'£#,##0.00'  # Currency format (GBP)

    # Define a black border style
    black_border = Border(
        left=Side(border_style="thin", color="000000"),
        right=Side(border_style="thin", color="000000"),
        top=Side(border_style="thin", color="000000"),
        bottom=Side(border_style="thin", color="000000")
    )

    # Auto-adjust column width based on the maximum length of the content
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter  # Get the column letter
        for cell in column:
            try:
                max_length = max(max_length, len(str(cell.value)))  # Update max_length if current cell's value is longer
            except:
                pass
        # Set the column width, adding some padding
        adjusted_width = max_length + 2  # Adding extra space for padding
        ws.column_dimensions[column_letter].width = adjusted_width

    # Set font bold
    bold_font = Font(bold=True)
    ws['B5'].font = bold_font
    ws['B6'].font = bold_font
    ws['B7'].font = bold_font
    ws['B8'].font = bold_font
    ws['B11'].font = bold_font
    ws['C11'].font = bold_font
    ws['D11'].font = bold_font
    ws['E11'].font = bold_font
    ws['F11'].font = bold_font
    ws['G11'].font = bold_font

    # Merge cells
    ws.merge_cells('C5:G5')
    ws.merge_cells('C6:G6')
    ws.merge_cells('C7:G7')
    ws.merge_cells('C8:G8')

    # Apply black border to specific cells
    for row in range(5, 12 + len_po):  # Rows 1 to 3
        if row not in [9, 10]:
            for col in range(2, 8):  # Columns A to C
                cell = ws.cell(row=row, column=col)
                cell.border = black_border  # Apply the border

    # Add school name
    ws['B2'] = f"{school_name} - SWI {datetime.now().year} Order Form"
    ws['B2'].font = Font(underline='single', bold=True)
    ws['C5'] = account_number

    # Save the workbook back to the BytesIO buffer
    buffer = BytesIO()
    wb.save(buffer)

    # Reset the buffer position to the start if you need to further process or write it somewhere
    buffer.seek(0)
    return buffer


def send_email_with_attachment(buffer: BytesIO, recipient: pd.Series):
    """

    :param buffer:
    :param recipient:
    :return:
    """
    # Set your API key
    # API Keys:
    # sendgrid-api-key -> kiko.rullan@banner.co.uk
    # sendgrid-api-key-Nov24 -> nasiruddin.patel@banner.co.uk
    sendgrid_api_key = get_secret("sendgrid-api-key-Nov24")

    # Create the email object
    email_recipient = recipient.ContactEmail # recipient.ContactEmail
    to_emails = [email.strip() for email in recipient.ContactEmail.split(";")]

    message = Mail(
        from_email="nasiruddin.patel@banner.co.uk",
        to_emails=to_emails,
        subject=f"Banner Order Form - {recipient.SchoolName}",
        html_content=f'<p>Hi {recipient.ContactFirstName},</p><p>Please find attached the Stock And Sales Report. For any queries, please contact swicam@monkhouse.com. </p><p>Thank you.</p>'
    )

    # Encode the buffer content to base64
    buffer_content = buffer.getvalue()
    encoded_file = base64.b64encode(buffer_content).decode('utf-8')

    # Create an attachment object for the Excel file
    attachment = Attachment(
        FileContent(encoded_file),  # Base64 encoded file content
        FileName(f'{recipient.SchoolName}.xlsx'),  # Name of the attachment file
        FileType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),  # MIME type for Excel
        Disposition('attachment')  # Disposition (attached file)
    )

    # Add attachment to the email
    message.attachment = attachment

    try:
        # Send the email
        sg = SendGridAPIClient(sendgrid_api_key)
        response = sg.send(message)
        logging.info(f"Email sent! Status Code: {response.status_code}")
    except Exception as e:
        logging.info(f"Error sending email: {str(e)}")


@app.function_name(name="build_order_forms")
@app.route(route="build_order_forms")
def funct_build_reports(req: func.HttpRequest) -> func.HttpResponse:
    """
    TEST FUNCTION
    """

    # Read data
    df_price, df_stock, df_sales, df_recipients = read_data()

    # Loop over recipients
    # recipient.SchoolName == "The Co-Operative Academy of Manchester"
    for index, recipient in df_recipients.iterrows():
        if index < 1000:
            logging.info(recipient)
            # Build excel
            buffer = build_excel(df_price=df_price, df_stock=df_stock, df_sales=df_sales, recipient=recipient)
            # Send email
            send_email_with_attachment(buffer=buffer, recipient=recipient)

    # Connect
    # connection_string = # get_secret("bannerdwstorage_connection_string")
    # blob_service_client = BlobServiceClient.from_connection_string(connection_string)
    # container = "school-report"
    # blob_client = blob_service_client.get_blob_client(container=container, blob="SchoolReportTemplate.xlsx")
    # blob_client.upload_blob(buffer, overwrite=True)

    return func.HttpResponse("BUILT ORDER FORM ran successfully!", status_code=200)


@app.route(route="Line_Reports")
def Line_Reports(req: func.HttpRequest) -> func.HttpResponse:

    ReportRecipients = fetch_datalake_query("SELECT * FROM [dbo].[azure_autoReport_recipients] WHERE reportBranch = 'lineReports'")
    ReportDetails = fetch_datalake_query("SELECT * FROM [dbo].[azure_autoReport_config] WHERE report_Branch = 'lineReports'")
    emailLinks = []
    logging.warning("data collected")   

    recipient_emails = ReportRecipients.iloc[0]["EmailRecipients"]
    logging.warning(f"Recipient emails: {recipient_emails}")   
    logging.warning("starting reports")   


    for row in ReportDetails.itertuples():
        try:
            dataset = fetch_datalake_query(row.SQL_Script)
            buffer = build_raw_Excel(dataset)
            fileprefix = row.Report_Name.replace(" ", "_")
            filename = (
                f"{fileprefix}_"
                f"{datetime.now():%Y%m%d_%H%M%S}.csv"
            )
            sas_url = upload_report_to_blob(
                buffer=buffer,
                filename=filename
            )

            tempTuple = (row.Report_Name, sas_url)

            emailLinks.append(tempTuple)

            del dataset
            buffer.close()
            buffer = None

        except Exception as e:
            logging.exception(
                f"Failed to process report '{row.Report_Name}': {str(e)}"
       )

    if emailLinks:
        logging.warning("starting emails")   
        send_URL_email_report(emailLinks, recipient_emails)

    return func.HttpResponse("Test Function")

def fetch_datalake_query(querystr: str):
    """

    :return:
    """
    # Define your Azure SQL Database connection_db details
    server_name = "ban-powbi-sql-01.database.windows.net"
    database_name = "banner-platform"
    driver = (
        "{ODBC Driver 18 for SQL Server}"  # Use the appropriate driver version
    )

    sqlserver_username = get_secret("ban-powbi-sql-01-username")
    sqlserver_password = get_secret("ban-powbi-sql-01-password")
    connection_string = f"DRIVER={driver};SERVER={server_name};DATABASE={database_name};UID={sqlserver_username};PWD={sqlserver_password};TrustServerCertificate=yes"

    with pyodbc.connect(connection_string) as connection:
        df = pd.read_sql(querystr, connection)

    logging.info(
        f"Query returned {len(df):,} rows x {len(df.columns)} columns"
    )

    memory_mb = df.memory_usage(deep=True).sum() / (1024 * 1024)
    logging.info(f"DataFrame memory usage: {memory_mb:.2f} MB")

    # Return Dataframes
    return df

def build_raw_Excel(
    df: pd.DataFrame
):
    """
    Build an Excel file in memory and return it as a BytesIO object.
    """

    buffer = BytesIO()

    df.to_csv(
        buffer,
        index=False
    )

    buffer.seek(0)

    excel_size_mb = len(buffer.getvalue()) / (1024 * 1024)
    logging.info(f"Excel size: {excel_size_mb:.2f} MB")

    return buffer


def upload_report_to_blob(buffer: BytesIO, filename: str):
    """
    Upload report to blob storage and return SAS URL
    """
    ##
    connection_string = get_secret("bannerreportblobsecret")
    storage_account_name = get_secret("banner-report-blob-name")
    storage_account_key = get_secret("bannerreportblob")
    container_name = "line-reports"
    blob_service_client = BlobServiceClient.from_connection_string(connection_string)
    blob_client = blob_service_client.get_blob_client(
        container=container_name,
        blob=filename
    )
    buffer.seek(0)
    logging.warning(f"uploading file")
    blob_client.upload_blob(
        buffer,
        overwrite=True
    )

    try:
        sas_token = generate_blob_sas(
            account_name=storage_account_name,
            container_name=container_name,
            blob_name=filename,
            account_key=storage_account_key,
            permission=BlobSasPermissions(read=True),
            expiry=datetime.now(UTC) + timedelta(days=7)
        )

    except Exception as e:
        logging.exception("SAS generation failed")
        raise

    sas_url = (
        f"https://{storage_account_name}.blob.core.windows.net/"
        f"{container_name}/{filename}?{sas_token}"
    )

    return sas_url

def send_URL_email_report(reportLinks: [], emails: str):
    """
    Send report download link via email.

    :param report_name:
    :param sas_url:
    :return:
    """
    sendgrid_api_key = get_secret("sendgrid-api-key-Nov24")
    logging.warning(f"emails: {emails}")
    to_emails = [email.strip() for email in emails.split(";")]
    ##to_emails = "george.petch@monkhouse.com"


    links_html = ""

    for report_name, sas_url in reportLinks:
        links_html += f"""
        <p>
            {sas_url}
                Download {report_name}
            </a>
        </p>
        """

    html_content = f"""
        <p>Hi,</p>

        <p>Your reports are ready.</p>

        {links_html}

        <p>
            These links will expire in 7 days.
        </p>

        <p>
            For any queries please contact Banner IT.
        </p>

        <p>
            Thank you
        </p>
        """

    message = Mail(
        from_email="nasiruddin.patel@banner.co.uk",
        to_emails=to_emails,
        subject="Monkhouse Line Reports",
        html_content=html_content
    )

    try:
        sg = SendGridAPIClient(sendgrid_api_key)
        response = sg.send(message)

        logging.info(
            f"Email sent successfully. Status Code: {response.status_code}"
        )

    except Exception as e:
        logging.error(
            f"Error sending email: {str(e)}"
        )
        raise

@app.route(route="PO_fetch_PreCheck_view", auth_level=func.AuthLevel.FUNCTION)
def PO_fetch_PreCheck_view(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json_for_VBA(f"dbo.Retail_Purchase_Order_PreCheckView")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="upload_Stock_Take_File_to_blob", auth_level=func.AuthLevel.FUNCTION)
def upload_Stock_Take_File_To_blob(req: func.HttpRequest) -> func.HttpResponse:

    file_data = req.get_body()
    logging.info(f"Received {len(file_data)} bytes")

    filename = req.headers.get(
        "x-filename",
        "upload.xlsx"
    )

    connection_string = get_secret("bannerreportblobsecret")
    storage_account_name = get_secret("banner-report-blob-name")
    storage_account_key = get_secret("bannerreportblob")

    container_name = "monkhouse-stock-take"
    logging.warning(f"got secrets for blob storage: {container_name}")

    blob_service_client = BlobServiceClient.from_connection_string(connection_string)

    logging.warning(f"connected to blob service client")

    logging.warning(f"get blob client")
    blob_client = blob_service_client.get_blob_client(
        container=container_name,
        blob=filename
    )

    blob_client.upload_blob(
        file_data,
        overwrite=True
    )

    return func.HttpResponse(
        f"Received {len(file_data)} bytes",
        status_code=200
    )


def upload_file_to_lake(buffer: BytesIO, filename: str):
    """
    Upload report to blob storage and return SAS URL
    """


@app.route(route="Retail_product_attributes", auth_level=func.AuthLevel.FUNCTION)
def Retail_product_attributes(req: func.HttpRequest) -> func.HttpResponse:

    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLake(file_data, False, "Retail_ProductAttributes", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

def get_datalake_connection():
    conn_str = get_datalake_conn_string()
    conn = pyodbc.connect(conn_str)
    return conn

def get_datalake_conn_string(): 
    # SQL Connection
    server = "ban-powbi-sql-01.database.windows.net"
    database = "banner-platform"

    sqlserver_username = get_secret("ban-powbi-sql-01-username")
    sqlserver_password = get_secret("ban-powbi-sql-01-password")

    conn_str = (
        f"Driver={{ODBC Driver 18 for SQL Server}};"
        f"Server=tcp:{server};"
        f"Database={database};"
        f"UID={sqlserver_username};"
        f"PWD={sqlserver_password};"
        "Encrypt=yes;"
        "TrustServerCertificate=yes;"
    )

    return conn_str

def get_datalake_conn_string_BO_Live(): 
    # SQL Connection
    server = "ban-powbi-sql-01.database.windows.net"
    database = "bo_live"

    sqlserver_username = get_secret("ban-powbi-sql-01-username")
    sqlserver_password = get_secret("ban-powbi-sql-01-password")

    conn_str = (
        f"Driver={{ODBC Driver 18 for SQL Server}};"
        f"Server=tcp:{server};"
        f"Database={database};"
        f"UID={sqlserver_username};"
        f"PWD={sqlserver_password};"
        "Encrypt=yes;"
        "TrustServerCertificate=yes;"
    )

    return conn_str


def trigger_sproc(sproc: str):
    conn = get_datalake_connection()
    cursor = conn.cursor()
    cursor.execute(f"EXEC {sproc}")
    conn.commit()
    conn.close()

def fetch_sproc_data_json_for_VBA(sproc: str):

    conn = get_datalake_connection()
    cursor = conn.cursor()
    cursor.execute(f"EXEC {sproc}")
    # Get column names
    columns = [col[0] for col in cursor.description]
    # Get data rows
    data = []
    try:
        for row in cursor.fetchall():
            data.append(list(row))
        result = {
            "columns": columns,
            "data": data
        }
    except Exception as e:
        logging.exception("Error fetching data from sproc")
        result = {
            "columns": columns,
            "data": [],
            "error": str(e)
        }
    conn.close()
    logging.warning(f"complete {sproc}")
    return result



def UploadCSVtoLake(filedata: bytes, delete_existing: bool, table_name: str, schema: str = "dbo") -> func.HttpResponse:

    try:
        try:
            df = pd.read_csv(
            BytesIO(filedata),
            dtype=str,
            keep_default_na=False,
            encoding="utf-8"
            )
        except UnicodeDecodeError:
            df = pd.read_csv(
            BytesIO(filedata),
            dtype=str,
            keep_default_na=False,
            encoding="cp1252"
            )

        params = urllib.parse.quote_plus(
            get_datalake_conn_string()
        )

        engine = create_engine(
            f"mssql+pyodbc:///?odbc_connect={params}",
            fast_executemany=True
        )

        # Optional truncate
        if delete_existing:
            with engine.begin() as conn:
                conn.execute(
                    text(f"TRUNCATE TABLE {schema}.[{table_name}]")
                )

        ##Used for error converting blank strings to int (if applicable)
        df = df.replace('', None)

        # Insert data
        df.to_sql(
            table_name,
            engine,
            schema=schema,
            if_exists="append",
            index=False,
            chunksize=5000
        )

        return func.HttpResponse(
            f"Uploaded {len(df):,} rows",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

def UploadCSVtoLakeAutoTypeSet(filedata: bytes, delete_existing: bool, table_name: str, schema: str = "dbo") -> func.HttpResponse:
    logging.warning(f"Uploading CSV to Lake: {table_name} in schema {schema}")
    try:
        try:
            df = pd.read_csv(
            BytesIO(filedata),

            keep_default_na=False,
            encoding="utf-8"
            )
        except UnicodeDecodeError:
            df = pd.read_csv(
            BytesIO(filedata),
            keep_default_na=False,
            encoding="cp1252"
            )

        params = urllib.parse.quote_plus(
            get_datalake_conn_string()
        )

        engine = create_engine(
            f"mssql+pyodbc:///?odbc_connect={params}",
            fast_executemany=True
        )

        # Optional truncate
        if delete_existing:
            with engine.begin() as conn:
                conn.execute(
                    text(f"TRUNCATE TABLE {schema}.[{table_name}]")
                )

        ##Used for error converting blank strings to int (if applicable)
        df = df.replace('', None)

        for col in df.columns:
            logging.warning(f"Column: {col}, Data Type: {df[col].dtype}")

        # Insert data
        df.to_sql(
            table_name,
            engine,
            schema=schema,
            if_exists="append",
            index=False,
            chunksize=5000
        )

        return func.HttpResponse(
            f"Uploaded {len(df):,} rows",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )


def UploadCSVtoLakeCustomTypeSet(file_data: bytes, delete_existing: bool, table_name: str, schema: str = "dbo") -> func.HttpResponse:


    params = urllib.parse.quote_plus(
        get_datalake_conn_string()
    )

    engine = create_engine(
        f"mssql+pyodbc:///?odbc_connect={params}",
        fast_executemany=False
    )

    # Optional truncate
    if delete_existing:
        with engine.begin() as conn:
            conn.execute(
                text(f"TRUNCATE TABLE {schema}.[{table_name}]")
            )

    logging.warning(f"Uploading CSV to Lake: {table_name} in schema {schema}")
    # Read raw CSV with no header
    try: 
        raw_df = pd.read_csv(
            io.BytesIO(file_data),
            header=None,
            dtype=str,
            keep_default_na=False,
            encoding="utf-8"
        )

    except UnicodeDecodeError:
        raw_df = pd.read_csv(
        BytesIO(file_data),
        header=None,
        dtype=str,
        keep_default_na=False,
        encoding="cp1252"
        )

    # Row 1 = column names
    column_names = raw_df.iloc[0].tolist()

    # Row 2 = datatypes
    column_types = raw_df.iloc[1].tolist()

    # Row 3 onwards = data
    df = raw_df.iloc[2:].copy()

    # Apply headers
    df.columns = column_names

    # Reset row index
    df.reset_index(drop=True, inplace=True)

    for col in df.columns:
        max_len = df[col].astype(str).str.len().max()
        print(f"{col}: {max_len}")

    # Apply datatypes
    for col, datatype in zip(column_names, column_types):

        datatype = str(datatype).strip().upper()

        if datatype == "INT":
            df[col] = pd.to_numeric(df[col], errors="coerce")

        elif datatype == "FLOAT":
            df[col] = pd.to_numeric(df[col], errors="coerce")

        elif datatype == "DECIMAL":
            df[col] = pd.to_numeric(df[col], errors="coerce")

        elif datatype == "DATE":
            df[col] = pd.to_datetime(
                df[col],
                dayfirst=True,
                errors="coerce"
            ).dt.date

        elif datatype == "DATETIME":
            df[col] = pd.to_datetime(
                df[col],
                dayfirst=True,
                errors="coerce"
            )

        else:
            df[col] = df[col].astype(str)

    if "Price" in df.columns:
        # Convert empty strings to NULL
        df["Price"] = df["Price"].replace(
            r"^\s*$",
            None,
            regex=True
        )

        # Convert valid prices to numeric
        df["Price"] = pd.to_numeric(
            df["Price"],
            errors="coerce"
        )

        # Convert NaN to Python None for SQL NULL
        df["Price"] = df["Price"].astype(object).where(
            pd.notna(df["Price"]),
            None
        )

    logging.info("DataFrame types:\n%s", df.dtypes.to_string())

    # Attempt the normal bulk upload first
    try:
        with engine.begin() as conn:
            df.to_sql(
                table_name,
                conn,
                schema=schema,
                if_exists="append",
                index=False,
                method=None
            )

        logging.info(
            "Successfully uploaded %s rows to %s.%s",
            len(df), schema, table_name
        )

    except Exception:
        logging.exception(
            "Bulk upload failed. Starting row-level diagnostics."
        )

        # Use a separate connection and explicitly roll back
        # every diagnostic insert.
        with engine.connect() as conn:
            trans = conn.begin()

            try:
                for index, row in df.iterrows():

                    row_df = df.iloc[[index]].copy()

                    try:
                        # Savepoint allows us to continue testing
                        # after a failed individual insert.
                        savepoint = conn.begin_nested()

                        try:
                            row_df.to_sql(
                                table_name,
                                conn,
                                schema=schema,
                                if_exists="append",
                                index=False,
                                method=None
                            )
                            savepoint.commit()

                        except Exception:
                            savepoint.rollback()
                            raise

                    except Exception as row_error:
                        # CSV row 1 = headers
                        # CSV row 2 = data types
                        # CSV row 3 = first data row
                        csv_line = index + 3

                        logging.error(
                            "FAILED CSV LINE: %s | DataFrame index: %s",
                            csv_line, index
                        )

                        logging.error(
                            "ROW VALUES: %s",
                            row.to_dict()
                        )

                        logging.error(
                            "ROW PYTHON TYPES: %s",
                            {
                                col: type(value).__name__
                                for col, value in row.items()
                            }
                        )

                        logging.error(
                            "SQL ERROR: %s",
                            str(row_error)
                        )

            finally:
                # Roll back ALL diagnostic inserts
                trans.rollback()

        # Preserve the original bulk-upload error
        raise


@app.route(route="PO_Upload_1a_upload_staging_test", auth_level=func.AuthLevel.FUNCTION)
def PO_Upload_1a_upload_staging_test(req: func.HttpRequest) -> func.HttpResponse:

    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSet(file_data, True, "Retail_PurchaseOrder_1_Staging", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="PO_Upload_1b_Fetch_Staging_Test", auth_level=func.AuthLevel.FUNCTION)
def PO_Upload_1b_Fetch_Staging_Test(req: func.HttpRequest) -> func.HttpResponse:

    try: 
        logging.warning(f"Fetching data from sproc: dbo.[Retail_PurchaseOrders_1_staging_test]")

        result = fetch_sproc_data_json_for_VBA("dbo.[Retail_PurchaseOrders_1_staging_test]")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )
    except Exception as e:
        logging.exception(str(e))
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="PO_Upload_2a_upload_approved", auth_level=func.AuthLevel.FUNCTION)
def PO_Upload_2a_upload_approved(req: func.HttpRequest) -> func.HttpResponse:
    logging.warning("Uploading approved purchase orders")
    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSet(file_data, False, "Retail_PurchaseOrders_2_Approved", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )



def fetch_sproc_data_json_for_VBA(sproc: str):

    conn = get_datalake_connection()
    cursor = conn.cursor()
    cursor.execute(f"EXEC {sproc}")
    columns = [col[0] for col in cursor.description]
    # Get data rows
    data = []
    logging.warning(f"Fetching data rows")
    try:
        for row in cursor.fetchall():
            data.append(list(row))
        result = {
            "columns": columns,
            "data": data
        }
    except Exception as e:
        logging.exception("Error fetching data from sproc")
        result = {
            "columns": columns,
            "data": [],
            "error": str(e)
        }
    conn.close()
    logging.warning(f"complete {sproc}")
    return result

def fetch_view_data_json_for_VBA(view_name: str):

    conn = get_datalake_connection()
    cursor = conn.cursor()

    cursor.execute(f"SELECT * FROM {view_name}")

    columns = [col[0] for col in cursor.description]

    data = []
    logging.warning(f"Fetching data from view {view_name}")

    try:
        for row in cursor.fetchall():
            data.append(list(row))

        result = {
            "columns": columns,
            "data": data
        }

    except Exception as e:
        logging.exception("Error fetching data from view")
        result = {
            "columns": columns,
            "data": [],
            "error": str(e)
        }

    conn.close()
    logging.warning(f"Complete {view_name}")

    return result

@app.route(route="Replen_Upload", auth_level=func.AuthLevel.FUNCTION)
def Replen_Upload(req: func.HttpRequest) -> func.HttpResponse:

    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLakeBOLive(file_data, True, "store_replen_master", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="Replen_Upload_Banner_platform", auth_level=func.AuthLevel.FUNCTION)
def Replen_Upload_Banner_platform(req: func.HttpRequest) -> func.HttpResponse:

    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLake(file_data, True, "Retail_Replen_StoreLevels", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

def UploadCSVtoLakeBOLive(filedata: bytes, delete_existing: bool, table_name: str, schema: str = "dbo") -> func.HttpResponse:

    try:
        try:
            df = pd.read_csv(
            BytesIO(filedata),
            dtype=str,
            keep_default_na=False,
            encoding="utf-8"
            )
        except UnicodeDecodeError:
            df = pd.read_csv(
            BytesIO(filedata),
            dtype=str,
            keep_default_na=False,
            encoding="cp1252"
            )

        params = urllib.parse.quote_plus(
            get_datalake_conn_string_BO_Live()
        )

        engine = create_engine(
            f"mssql+pyodbc:///?odbc_connect={params}",
            fast_executemany=True
        )

        # Optional truncate
        if delete_existing:
            with engine.begin() as conn:
                conn.execute(
                    text(f"TRUNCATE TABLE {schema}.[{table_name}]")
                )

        ##Used for error converting blank strings to int (if applicable)
        df = df.replace('', None)

        # Insert data
        df.to_sql(
            table_name,
            engine,
            schema=schema,
            if_exists="append",
            index=False,
            chunksize=5000
        )

        return func.HttpResponse(
            f"Uploaded {len(df):,} rows",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="fetchStoreSales", auth_level=func.AuthLevel.FUNCTION)
def fetchStoreByWeekByLocation(req: func.HttpRequest) -> func.HttpResponse:

    try:
        body = req.get_json()
    except ValueError:
        return func.HttpResponse(
            "Request body must be valid JSON",
            status_code=400
        )

    store_code = body.get("storeCode")

    if not store_code:
        return func.HttpResponse(
            "storeCode is required",
            status_code=400
        )

    logging.warning(f"Fetching store sales for store code: {store_code}")

    try:
        result = fetch_sproc_data_json_for_VBA(
            f"dbo.retail_fetchStoreWeeklySales @location_name='{store_code}'"
        )

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )


def fetch_sproc_data_csv(sproc: str):

    logging.warning(f"Fetching data from sproc: {sproc}")

    conn = get_datalake_connection()
    cursor = conn.cursor()

    cursor.execute(f"EXEC {sproc}")

    output = io.StringIO()
    writer = csv.writer(output)

    # headers
    columns = [col[0] for col in cursor.description]
    writer.writerow(columns)

    # data
    for row in cursor:
        writer.writerow(row)

    conn.close()

    return output.getvalue()

@app.route(route="fetchStoreByWeekByLocationCSV", auth_level=func.AuthLevel.FUNCTION)
def fetchStoreByWeekByLocationCSV(req: func.HttpRequest) -> func.HttpResponse:

    try:
        body = req.get_json()
    except ValueError:
        return func.HttpResponse(
            "Request body must be valid JSON",
            status_code=400
        )

    store_code = body.get("storeCode")

    if not store_code:
        return func.HttpResponse(
            "storeCode is required",
            status_code=400
        )

    try:

        csv_data = fetch_sproc_data_csv(
            f"dbo.retail_fetchStoreWeeklySales @location_name='{store_code}'"
        )

        return func.HttpResponse(
            csv_data,
            mimetype="text/csv",
            headers={
                "Content-Disposition":
                f'attachment; filename="{store_code}_sales.csv"'
            },
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="data_Upload_SC_LeadTimeMatrix", auth_level=func.AuthLevel.FUNCTION)
def data_Upload_SC_LeadTimeMatrix(req: func.HttpRequest) -> func.HttpResponse:
    logging.warning("Uploading supply chain lead time matrix")
    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSet(file_data, True, "Retail_SupplyChain_Product_Leadtimes", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="data_Upload_SC_MOQs", auth_level=func.AuthLevel.FUNCTION)
def data_Upload_SC_MOQs(req: func.HttpRequest) -> func.HttpResponse:
    logging.warning("Uploading supply chain MOQs")
    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSet(file_data, True, "Retail_SupplyChain_Product_MOQs", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="data_Upload_Location_Capacity", auth_level=func.AuthLevel.FUNCTION)
def data_Upload_Location_Capacity(req: func.HttpRequest) -> func.HttpResponse:
    logging.warning("Uploading location unit capacity data")
    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSet(file_data, True, "Retail_SupplyChain_Location_Capacity", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="data_Upload_Location_Budget_Capacity", auth_level=func.AuthLevel.FUNCTION)
def data_Upload_Location_Budget_Capacity(req: func.HttpRequest) -> func.HttpResponse:
    logging.warning("Uploading location budget capacity data")
    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSet(file_data, True, "Retail_SupplyChain_Budget_Capacity", "dbo")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="fetchStockAgeReport", auth_level=func.AuthLevel.FUNCTION)
def fetchStockAgeReport(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_csv(
            f"dbo.retail_age_of_stock_report"
        )

        return func.HttpResponse(
            result,
            mimetype="text/csv",
            headers={
                "Content-Disposition":
                f'attachment; filename="age_of_stock.csv"'
            },
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

def fetch_view_data_csv(View: str):

    logging.warning(f"Fetching data from view: {View}")

    conn = get_datalake_connection()
    cursor = conn.cursor()

    cursor.execute(f"SELECT * FROM {View}")

    output = io.StringIO()
    writer = csv.writer(output)

    # headers
    columns = [col[0] for col in cursor.description]
    writer.writerow(columns)

    # data
    for row in cursor:
        writer.writerow(row)

    conn.close()

    return output.getvalue()

@app.route(route="data_upload_custom_attribute", auth_level=func.AuthLevel.FUNCTION)
def data_upload_custom_attribute(req: func.HttpRequest) -> func.HttpResponse:
    logging.warning("Uploading custom product attributes")
    try:
        # Get uploaded file
        file_data = req.get_body()

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSet(file_data, True, "Retail_Custom_Product_Attribute_Staging", "dbo")

        trigger_sproc("dbo.retail_update_custom_product_attribute")

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")
        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="fetch_custom_attributes", auth_level=func.AuthLevel.FUNCTION)
def fetch_custom_attributes(req: func.HttpRequest) -> func.HttpResponse:

    trigger_sproc("dbo.Build_Retail_Custom_Product_Attributes_Pivot")

    try:
        result = fetch_view_data_csv(
            f"dbo.Retail_Custom_Product_Attributes_Pivot"
        )

        return func.HttpResponse(
            result,
            mimetype="text/csv",
            headers={
                "Content-Disposition":
                f'attachment; filename="age_of_stock    .csv"'
            },
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )



@app.route(
    route="data_upload_to_lake_generic", auth_level=func.AuthLevel.FUNCTION)
def data_upload_to_lake_generic(    req: func.HttpRequest) -> func.HttpResponse:
    logging.warning("generic uploader")

    try:
        file_data = req.get_body()

        table_name = req.headers.get("x-table-name")
        schema_name = req.headers.get("x-schema-name")
        truncate_table = req.headers.get("x-truncate_table")

        delete_existing = (
            req.headers.get("x-truncate_table", "false")
            .strip()
            .lower() == "true"
        )

        logging.warning(req.headers)
        logging.warning(f"table_name: {table_name}, schema_name: {schema_name}, truncate_table: {truncate_table}")

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        if not table_name:
            return func.HttpResponse(
                "No table name supplied",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSet(
            file_data,
            delete_existing,
            table_name,
            schema_name
        )

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes to {schema_name}.{table_name}",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")

        return func.HttpResponse(
            str(e),
            status_code=500
        )

@app.route(route="data_upload_to_lake_generic", auth_level=func.AuthLevel.FUNCTION)
def data_upload_to_lake_generic_with_upsert(req: func.HttpRequest) -> func.HttpResponse:
    logging.warning("generic uploader")

    try:
        file_data = req.get_body()

        table_name = req.headers.get("x-table-name")
        schema_name = req.headers.get("x-schema-name")
        truncate_table = req.headers.get("x-truncate_table")
        key_columns = req.headers.get("x-key-columns")

        if not file_data:
            return func.HttpResponse(
                "No file received",
                status_code=400
            )

        if not table_name:
            return func.HttpResponse(
                "No table name supplied",
                status_code=400
            )

        UploadCSVtoLakeCustomTypeSetWithUpsert(
            file_data,
            truncate_table,
            table_name,
            key_columns,
            schema_name
        )

        return func.HttpResponse(
            f"Uploaded {len(file_data)} bytes to {schema_name}.{table_name}",
            status_code=200
        )

    except Exception as e:
        logging.exception("Upload failed")

        return func.HttpResponse(
            str(e),
            status_code=500
        )

def UploadCSVtoLakeCustomTypeSetWithUpsert(
    file_data: bytes,
    delete_existing: bool,
    table_name: str,
    key_columns: list[str],
    schema: str = "dbo"
):

    params = urllib.parse.quote_plus(
        get_datalake_conn_string()
    )

    engine = create_engine(
        f"mssql+pyodbc:///?odbc_connect={params}",
        fast_executemany=True
    )

    # Optional truncate
    if delete_existing:
        with engine.begin() as conn:
            conn.execute(
                text(f"TRUNCATE TABLE {schema}.[{table_name}]")
            )

    logging.warning(
        f"Uploading CSV to Lake: {table_name} in schema {schema}"
    )

    # -------------------------------
    # Read CSV
    # -------------------------------

    try:
        raw_df = pd.read_csv(
            io.BytesIO(file_data),
            header=None,
            dtype=str,
            keep_default_na=False,
            encoding="utf-8"
        )

    except UnicodeDecodeError:

        raw_df = pd.read_csv(
            io.BytesIO(file_data),
            header=None,
            dtype=str,
            keep_default_na=False,
            encoding="cp1252"
        )

    # Row 1 = Column Names
    column_names = raw_df.iloc[0].tolist()

    # Row 2 = Datatypes
    column_types = raw_df.iloc[1].tolist()

    # Row 3+ = Data
    df = raw_df.iloc[2:].copy()

    df.columns = column_names

    df.reset_index(
        drop=True,
        inplace=True
    )

    # -------------------------------
    # Apply Datatypes
    # -------------------------------

    for col, datatype in zip(column_names, column_types):

        datatype = str(datatype).strip().upper()

        if datatype == "INT":

            df[col] = pd.to_numeric(
                df[col],
                errors="coerce"
            )

        elif datatype in ("FLOAT", "DECIMAL"):

            df[col] = pd.to_numeric(
                df[col],
                errors="coerce"
            )

        elif datatype == "DATE":

            df[col] = pd.to_datetime(
                df[col],
                dayfirst=True,
                errors="coerce"
            ).dt.date

        elif datatype == "DATETIME":

            df[col] = pd.to_datetime(
                df[col],
                dayfirst=True,
                errors="coerce"
            )

        else:

            df[col] = df[col].astype(str)

    logging.warning(
        f"Processed {len(df)} rows"
    )

    # -------------------------------
    # Build Existing Key Set
    # -------------------------------

    key_select = ", ".join(
        [f"[{col}]" for col in key_columns]
    )

    existing_keys_df = pd.read_sql(
        f"""
        SELECT {key_select}
        FROM {schema}.[{table_name}]
        """,
        engine
    )

    existing_keys = set(
        existing_keys_df[key_columns]
        .fillna("")
        .astype(str)
        .agg("|".join, axis=1)
    )

    # -------------------------------
    # Generate Composite Key
    # -------------------------------

    df["_upsert_key"] = (
        df[key_columns]
        .fillna("")
        .astype(str)
        .agg("|".join, axis=1)
    )

    # -------------------------------
    # Split Updates / Inserts
    # -------------------------------

    inserts = df[
        ~df["_upsert_key"].isin(existing_keys)
    ].copy()

    updates = df[
        df["_upsert_key"].isin(existing_keys)
    ].copy()

    logging.warning(
        f"Found {len(inserts)} inserts and {len(updates)} updates"
    )

    # -------------------------------
    # INSERT NEW RECORDS
    # -------------------------------

    if not inserts.empty:

        inserts = inserts.drop(
            columns=["_upsert_key"],
            errors="ignore"
        )

        inserts.to_sql(
            table_name,
            engine,
            schema=schema,
            if_exists="append",
            index=False,
            method=None
        )

        logging.warning(
            f"Inserted {len(inserts)} rows"
        )

    # -------------------------------
    # UPDATE EXISTING RECORDS
    # -------------------------------

    if not updates.empty:

        update_columns = [
            col
            for col in updates.columns
            if col not in key_columns
            and col != "_upsert_key"
        ]

        set_clause = ", ".join(
            [
                f"[{col}] = :{col}"
                for col in update_columns
            ]
        )

        where_clause = " AND ".join(
            [
                f"[{col}] = :{col}"
                for col in key_columns
            ]
        )

        update_sql = text(
            f"""
            UPDATE {schema}.[{table_name}]
            SET {set_clause}
            WHERE {where_clause}
            """
        )

        with engine.begin() as conn:

            for _, row in updates.iterrows():

                params = {}

                for col in updates.columns:

                    if col == "_upsert_key":
                        continue

                    value = row[col]

                    if pd.isna(value):
                        value = None

                    params[col] = value

                conn.execute(
                    update_sql,
                    params
                )

        logging.warning(
            f"Updated {len(updates)} rows"
        )

    return {
        "table": table_name,
        "rows_processed": len(df),
        "rows_inserted": len(inserts),
        "rows_updated": len(updates)
    }

@app.route(
    route="fetch_generic_view_data_CSV",
    auth_level=func.AuthLevel.FUNCTION
)
def fetch_generic_view_data_CSV(req: func.HttpRequest) -> func.HttpResponse:

    view_name = req.headers.get("x-view-name")
    schema_name = req.headers.get("x-schema-name")

    if not view_name or not schema_name:
        return func.HttpResponse(
            "Missing x-view-name or x-schema-name header",
            status_code=400
        )

    try:
        view = f"{schema_name}.{view_name}"

        result = fetch_view_data_csv(view)

        return func.HttpResponse(
            result,
            mimetype="text/csv",
            headers={
                "Content-Disposition":
                f'attachment; filename="{view_name}.csv"'
            },
            status_code=200
        )

    except Exception:
        logging.exception(f"Fetch failed for view {schema_name}.{view_name}")

        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="fetch_TC_orders_csv", auth_level=func.AuthLevel.FUNCTION)
def fetch_TC_orders_csv(req: func.HttpRequest) -> func.HttpResponse:

    try:
        conn = get_datalake_connection()
        cursor = conn.cursor()

        sql = """
        SELECT 
              [order_id]
            , [order_id_num]
            , [order_number]
            , CAST([created_at] AS VARCHAR(50))     AS [created_at]
            , CAST([cancelled_at] AS VARCHAR(50))   AS [cancelled_at]
            , [currency_code]
            , [financial_status]
            , [fulfillment_status]
            , [source_name]
            , [is_test]
            , [customer_first_name]
            , [customer_last_name]
            , [shipping_name]
            , [billing_name]
            , [order_line]
            , [line_item_id]
            , [title]
            , [sku]
            , [variant_title]
            , [vendor]
            , [product_id]
            , [product_id_num]
            , [variant_id]
            , [variant_id_num]
            , [option1_name]
            , [option1_value]
            , [option2_name]
            , [option2_value]
            , [option3_name]
            , [option3_value]
            , [quantity]
            , [current_quantity]
            , [fulfillable_quantity]
            , [taxable]
            , [requires_shipping]
            , [unit_price]
            , [discounted_unit_price]
            , [total_discount]
            , [line_value_before_discount]
            , [line_value_after_discount]
            , [price_currency]
        FROM [TC_View].[Orders]
        """

        cursor.execute(sql)

        import csv
        import io

        output = io.StringIO()
        writer = csv.writer(output)

        headers = [column[0] for column in cursor.description]
        writer.writerow(headers)

        for row in cursor.fetchall():
            writer.writerow(row)

        csv_data = output.getvalue()

        cursor.close()
        conn.close()

        return func.HttpResponse(
            csv_data,
            mimetype="text/csv",
            headers={
                "Content-Disposition":
                    'attachment; filename="Orders.csv"'
            },
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed for TC_View.Orders")

        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="FetchExistingNSPByCode", auth_level=func.AuthLevel.FUNCTION)
def FetchExistingNSPByCode(req: func.HttpRequest) -> func.HttpResponse:

    try:
        nsp_code = req.params.get("nsp")

        if not nsp_code:
            return func.HttpResponse(
                "Missing nsp parameter",
                status_code=400
            )

        result = fetch_sproc_data_json(
            f"dbo.Retail_NSP_LoadExistingRecord @NSP='{nsp_code}'"
        )

        if not result.get("data"):
            return func.HttpResponse(
                json.dumps({"success": False, "message": "NSP not found"}),
                mimetype="application/json",
                status_code=404
            )

        json_dump = result["data"][0]["Json_Dump"]

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "nspReference": result["data"][0]["NSP_Reference"],
                "formData": json.loads(json_dump)
            }),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Internal server error"
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(route="fetchGTMRProducts", auth_level=func.AuthLevel.FUNCTION)
def fetchGTMRProducts(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json(f"dbo.Retail_GTMR_ProductSelectionData")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="fetchNSPSchools", auth_level=func.AuthLevel.FUNCTION)
def fetchNSPSchools(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json(f"dbo.retail_NSP_fetchSchools")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )



@app.route(route="fetchNSPStores", auth_level=func.AuthLevel.FUNCTION)
def fetchNSPStores(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json(f"dbo.retail_simple_store_view")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="fetchGTMRProductGroups", auth_level=func.AuthLevel.FUNCTION)
def fetchGTMRProductGroups(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json(f"dbo.Retail_GTMR_Product_Groups")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )


@app.route(route="fetchGTMRProductSizeDetail", auth_level=func.AuthLevel.FUNCTION)
def fetchGTMRProductSizeDetail(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json(f"dbo.Retail_GTMR_Product_Size_Detail")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="fetchGTMRProductColour", auth_level=func.AuthLevel.FUNCTION)
def fetchGTMRProductColour(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json(f"dbo.Retail_GTMR_Product_Colours")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception("Fetch failed")
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="fetchGTMRPlainItems", auth_level=func.AuthLevel.FUNCTION)
def fetchGTMRPlainItems(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json(f"dbo.Retail_GTMR_Plain_Items")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )


@app.route(
    route="fetchNSPBadgeData",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchNSPBadgeData(
    req: func.HttpRequest
) -> func.HttpResponse:

    prefix = req.params.get("prefix")

    logging.info(f"Fetching badge data for prefix: {prefix}")

    if not prefix:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Prefix is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        result = fetch_sproc_data_json(
            f"dbo.retail_getBadgesByPrefix @Prefix='{prefix}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(
    route="fetchNSPRangePlanData",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchNSPRangePlanData(
    req: func.HttpRequest
) -> func.HttpResponse:

    prefix = req.params.get("prefix")

    logging.info(f"Fetching range plan data for prefix: {prefix}")

    if not prefix:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Prefix is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        result = fetch_sproc_data_json(
            f"dbo.retail_getRangePlanBaseDataByPrefix @Prefix='{prefix}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(
    route="fetchEDCODataBySage",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchEDCODataBySage(
    req: func.HttpRequest
) -> func.HttpResponse:

    sageAccNo = req.params.get("sageAccNo")

    logging.info(f"Fetching EDCO data for sage account number: {sageAccNo}")

    if not sageAccNo:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Sage Account Number is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        result = fetch_sproc_data_json(
            f"dbo.[retail_fetchEdcoDataBySage] @sageAccNo='{sageAccNo}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(
    route="fetchSchoolStoreStockData",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchSchoolStoreStockData(
    req: func.HttpRequest
) -> func.HttpResponse:

    thirdPartyID = req.params.get("thirdPartyID")

    logging.info(f"Fetching stock data for thirdPartyID: {thirdPartyID}")

    if not thirdPartyID:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Third Party ID is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        result = fetch_sproc_data_json(
            f"dbo.retail_schooloverview_fetchStoreAvailability @thirdPartyID='{thirdPartyID}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(
    route="fetchSchoolOpenOrderData",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchSchoolOpenOrderData(
    req: func.HttpRequest
) -> func.HttpResponse:

    thirdPartyID = req.params.get("thirdPartyID")

    logging.info(f"Fetching open order data for thirdPartyID: {thirdPartyID}")

    if not thirdPartyID:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Third Party ID is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        result = fetch_sproc_data_json(
            f"dbo.retail_schooloverview_fetchOpenOrders @thirdPartyID='{thirdPartyID}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(    route="fetchSchoolPurchaseOrderData",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchSchoolPurchaseOrderData(
    req: func.HttpRequest
) -> func.HttpResponse:

    thirdPartyID = req.params.get("thirdPartyID")

    logging.info(f"Fetching purchase order data for thirdPartyID: {thirdPartyID}")

    if not thirdPartyID:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Third Party ID is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        result = fetch_sproc_data_json(
            f"dbo.retail_fetchSchoolPurchaseOrders_byTPID @thirdPartyID='{thirdPartyID}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(    route="fetchSupplierConfirmationOrderList",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchSupplierConfirmationOrderList(
    req: func.HttpRequest
) -> func.HttpResponse:


    logging.info(f"Fetching supplier confirmation list")

    try:

        result = fetch_sproc_data_json(
            f"dbo.Retail_supplierConfirmation_getReferencesToCheck"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )



@app.route(
    route="fetchSchoolDCStockData",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchSchoolDCStockData(
    req: func.HttpRequest
) -> func.HttpResponse:

    thirdPartyID = req.params.get("thirdPartyID")

    logging.info(f"Fetching stock data for thirdPartyID: {thirdPartyID}")

    if not thirdPartyID:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Third Party ID is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        result = fetch_sproc_data_json(
            f"dbo.retail_schooloverview_fetchDCAvailability @thirdPartyID='{thirdPartyID}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )



@app.route(
    route="NSP_Create_New_NSP",
    auth_level=func.AuthLevel.FUNCTION
)
def NSP_Create_New_NSP(req: func.HttpRequest) -> func.HttpResponse:

    try:

        result = execute_sproc(
            "dbo.Retail_NSP_Create_New_NSP"
        )

        return func.HttpResponse(
            json.dumps(
                {
                    "success": True,
                    "data": result[0] if result else None
                },
                default=str
            ),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception("NSP creation failed")

        return func.HttpResponse(
            json.dumps(
                {
                    "success": False,
                    "error": str(ex)
                }
            ),
            mimetype="application/json",
            status_code=500
        )

def execute_sproc(
    sproc_name: str,
    params: tuple = None
):
    """
    Execute a stored procedure and return any result set.

    Example:
        execute_sproc("dbo.Retail_NSP_Create_New_NSP")
        execute_sproc("dbo.MySproc", ("ABC", 123))
    """

    conn = get_datalake_connection()

    try:
        cursor = conn.cursor()

        if params:
            placeholders = ",".join(["?"] * len(params))
            sql = f"EXEC {sproc_name} {placeholders}"
            cursor.execute(sql, params)
        else:
            cursor.execute(f"EXEC {sproc_name}")

        results = []

        if cursor.description:
            columns = [col[0] for col in cursor.description]

            for row in cursor.fetchall():
                results.append(
                    dict(zip(columns, row))
                )

        conn.commit()

        return results

    except Exception:
        logging.exception(f"Failed executing {sproc_name}")
        raise

    finally:
        conn.close()

@app.route(route="NSP_fetch_options", auth_level=func.AuthLevel.FUNCTION)
def NSP_fetch_options(req: func.HttpRequest) -> func.HttpResponse:

    try:
        result = fetch_view_data_json(f"dbo.Retail_NSP_options")

        return func.HttpResponse(
            json.dumps(result, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        return func.HttpResponse(
            "Internal server error",
            status_code=500
        )

@app.route(route="NSP_Upload_School_Info", auth_level=func.AuthLevel.FUNCTION)
def NSP_Upload_School_Info(req: func.HttpRequest) -> func.HttpResponse:
    try:

        payload = req.get_json()

        logging.info(
            json.dumps(payload, indent=2)
        )

        nsp_reference = payload.get(
            "nspSheetCode"
        )

        if not nsp_reference:

            return func.HttpResponse(
                json.dumps({
                    "success": False,
                    "error":
                        "Missing nspSheetCode"
                }),
                mimetype="application/json",
                status_code=400
            )

        json_dump = json.dumps(payload)

        update_nsp_json_dump(
            nsp_reference,
            json_dump
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "message":
                    f"NSP {nsp_reference} updated"
            }),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(
            "NSP Upload Failed"
        )

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "error": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(route="PowerApps_Upload_FeedBack", auth_level=func.AuthLevel.FUNCTION)
def PowerApps_Upload_FeedBack(req: func.HttpRequest) -> func.HttpResponse:

    logging.warning(
        "PowerApps Feedback Upload Triggered"
    )

    try:

        logging.warning(
            "Attempting req.get_json()"
        )

        payload = req.get_json()

        logging.warning(
            "JSON successfully loaded"
        )

        PowerAppReference = payload.get("PowerAppReference")

        if not PowerAppReference:

            return func.HttpResponse(
                json.dumps({
                    "success": False,
                    "error":
                        "Missing PowerAppReference"
                }),
                mimetype="application/json",
                status_code=400
            )

        json_dump = json.dumps(payload)

        powerapp_feedback_json_dump(
            PowerAppReference,
            json_dump
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "message":
                    f"PowerApp {PowerAppReference} updated"
            }),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(
            "PowerApps Feedback Upload Failed"
        )

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "error": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

def powerapp_feedback_json_dump(
        PowerAppReference: str,
        json_payload: str
):

    logging.warning(
        "Opening SQL connection"
    )
    
    conn = get_datalake_connection()

    cursor = conn.cursor()

    logging.warning(
        "Running stored procedure"
    )

    cursor.execute(
        """
        EXEC dbo.PowerApps_Feedback_Insert
            @App=?,
            @Json_Dump=?
        """,
        PowerAppReference,
        json_payload
    )

    logging.warning(
        "Stored procedure completed"
    )

    conn.commit()

    conn.close()
    
def fetch_view_data_json(view_name: str):

    conn = get_datalake_connection()
    cursor = conn.cursor()

    cursor.execute(f"SELECT * FROM {view_name}")

    columns = [col[0] for col in cursor.description]

    try:

        rows = cursor.fetchall()

        data = [
            dict(zip(columns, row))
            for row in rows
        ]

        result = {
            "data": data
        }

    except Exception as e:

        logging.exception("Error fetching data from view")

        result = {
            "data": [],
            "error": str(e)
        }

    conn.close()

    return result


@app.route(route="email_ingest", auth_level=func.AuthLevel.FUNCTION)
def email_ingest(req: func.HttpRequest):

    data = req.get_json()

    logging.info(f"Subject: {data['subject']}")
    logging.info(f"From: {data['sender']}")

    for attachment in data.get("attachments", []):
        filename = attachment["fileName"]

        content = base64.b64decode(
            attachment["contentBase64"]
        )

        with open(f"/tmp/{filename}", "wb") as f:
            f.write(content)

    return func.HttpResponse(
        json.dumps({"success": True}),
        mimetype="application/json"
    )



@app.route(route="email_ingest_ai", auth_level=func.AuthLevel.FUNCTION)
def email_ingest_ai(req: func.HttpRequest) -> func.HttpResponse:

    try:

        # Parse payload
        data = req.get_json()

        subject = data.get("subject", "")
        sender = data.get("sender", "")
        body = data.get("body", "")
        attachments = data.get("attachments", [])

        logging.info(f"Subject: {subject}")
        logging.info(f"Sender : {sender}")
        logging.info(f"Attachments: {len(attachments)}")

        # Save attachments
        saved_files = []

        attachment_text = []

        for attachment in attachments:

            logging.warning(
                f"Attachment Keys: {list(attachment.keys())}"
            )

            filename = attachment.get("fileName")
            file_content = attachment.get("contentBase64")

            logging.warning(
                f"Filename: {filename}"
            )

            if not filename or not file_content:
                continue

            file_bytes = base64.b64decode(file_content)

            file_path = os.path.join(tempfile.gettempdir(), filename)

            with open(file_path, "wb") as f:
                f.write(file_bytes)

            # Extract content
            try:

                if filename.lower().endswith(".txt"):
                    attachment_text.append(
                        {
                            "FileName": filename,
                            "Content": file_bytes.decode("utf-8", errors="ignore")
                        }
                    )

                elif filename.lower().endswith(".pdf"):

                    reader = PdfReader(file_path)

                    pdf_text = "\n".join(
                        page.extract_text() or ""
                        for page in reader.pages
                    )

                    attachment_text.append(
                        {
                            "FileName": filename,
                            "Content": pdf_text
                        }
                    )

            except Exception as ex:

                logging.warning(
                    f"Could not parse attachment {filename}: {str(ex)}"
                )

        logging.info(attachment_text)

        # Azure OpenAI / Foundry Client
        client = AzureOpenAI(
            api_key=os.environ["AZURE_OPENAI_KEY"],
            api_version="2024-10-21",
            azure_endpoint=os.environ["AZURE_OPENAI_ENDPOINT"]
        )

        ai_response = client.chat.completions.create(
            model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
            messages=[
                {
                    "role": "system",
                    "content": """
                    You are an email processing assistant.

                    Return VALID JSON ONLY.

                    Extract:

                    {
                        "intent": "",
                        "customer_name": "",
                        "business_name": "",
                        "SQL_search_business_name": "",
                        "delivery_address": "",
                        invoice_address": "",
                        "school_name": "",
                        "order_numbers": [],
                        "Products_To_Order": [{
                            CustomerProductCode: "",
                            CustomerProductDescription: "",
                            CustomerProductSize: "",
                            CustomerProductQty: 0,
                            OurProductCode: "",
                            OurProductDescription: "",
                            OurProductColour: "",
                        }
                        ],
                        "action_required": "",
                        "priority": "",
                        "summary": ""
                    }

                    OurProductCode, OurProductDescription, OurProductColour may not be present on the order.
                    for the sql_search_business_name, create a minimal string of just one word to maximise search likelihood and remove any special characters or punctuation.

                    Priority must be:
                    Low, Medium, High or Critical.
                    """
                                    },
                                    {
                                        "role": "user",
                                        "content": f"""
                    EMAIL DETAILS

                    From:
                    {sender}

                    Subject:
                    {subject}

                    Body:
                    {body}

                    ATTACHMENT CONTENTS
                    {json.dumps(attachment_text)}

                    """
                }
            ]
        )

        ai_result = ai_response.choices[0].message.content

        try:
            parsed_result = json.loads(ai_result)
        except Exception:
            parsed_result = {
                "raw_response": ai_result
            }

        customer_name = parsed_result.get("business_name")
        customer_sql_name = parsed_result.get("SQL_search_business_name")
        delivery_address = parsed_result.get("delivery_address")
        invoice_address = parsed_result.get("invoice_address")

        likeness_score = 95

        logging.info(f"{parsed_result}")

        customer_search_data = fetch_sproc_data_json(
           f"dbo.breakneck_customers @customer='{customer_sql_name}', @Likeness={likeness_score}"
        )
        logging.info(f"Extracted customer name: {customer_sql_name}")

        customer_search_data = fetch_sproc_data_json(
            f"dbo.breakneck_customers @customer='{customer_sql_name}', @Likeness={likeness_score}"
        )

        logging.info(f"Customer search result: {customer_search_data}")

        ai_response = client.chat.completions.create(
            model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
            messages=[
                {
                    "role": "system",
                    "content": f"""
                    You are an email processing assistant.

                    Return VALID JSON ONLY.

                    Identify the most likely customer from the previous order data.

                    Return:

                    {{
                        "Selected_Business_ID": "",
                        "selected_Business_Name": "",
                        "selected_business_invoice_address": ""
                    }}

                    Email data:
                    {json.dumps(parsed_result)}

                    Previous order data:
                    {json.dumps(customer_search_data)}
                    """
                }
            ]
        )

        ai_result_2 = ai_response.choices[0].message.content

        try:
            parsed_result_2 = json.loads(ai_result_2)
        except Exception:
            parsed_result_2 = {
                "raw_response": ai_result_2
            }

        logging.info(f"AI result 2: {parsed_result_2}")



        selected_business_id = parsed_result_2.get("Selected_Business_ID")
        selected_business_name = parsed_result_2.get("selected_Business_Name")


        Special_instructions_data = fetch_sproc_data_json(
            f"dbo.breakneck_SpecialInstructions @Customer='{selected_business_id}'"
        )

        ai_response = client.chat.completions.create(
                    model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
                    messages=[
                        {
                            "role": "system",
                            "content": f"""
                            You are an order matching assistant.
                            match the products 
                            Return VALID JSON ONLY.
        
                            Do not return markdown.
                            Do not return explanations.
                            Do not return code fences.
                            Do not return text before or after the JSON.
        
                            Use ONLY this structure:
        
                            {{
                                "products": [
                                    {{
                                        "product": "PRODUCT_CODE",
                                        "colour_code": "COLOUR_CODE",
                                        "quantity": 1,
                                        "confidence": 0
                                    }}
                                ]
                            }}
        
                            Rules:
        
                            - the likely match is based on the product description and colour in the email.
                            - product output must be taken from the previous product data.
                            - colour_code output must be taken from the previous product data.
                            - quantity must be an integer.
                            - If quantity is not stated in the email use 1.
                            - Return only products that are confidently matched.
                            - Do not invent product codes.
                            - Do not invent colour codes.
                            - All products must come from the supplied product data.
                            - confidence must be a number between 0 and 100, based on how confident you are that the product is a match.
        
                            Email data:
                            {json.dumps(parsed_result)}
        
                            Previous product data:
                            {json.dumps(product_search_data)}
                            """
                        }
                    ]
                )


        product_search_data = fetch_sproc_data_json(
            f"dbo.breakneck_products_2 @customer_code='{selected_business_id}'"
        )


        logging.info(f"Product search result: {product_search_data}")
        logging.info(f"Special instructions result: {Special_instructions_data}")



        ai_response = client.chat.completions.create(
            model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
            messages=[
                {
                    "role": "system",
                    "content": f"""
                    You are an order matching assistant.
                    match the products 
                    Return VALID JSON ONLY.

                    Do not return markdown.
                    Do not return explanations.
                    Do not return code fences.
                    Do not return text before or after the JSON.

                    Use ONLY this structure:

                    {{
                        "products": [
                            {{
                                "product": "PRODUCT_CODE",
                                "colour_code": "COLOUR_CODE",
                                "quantity": 1,
                                "confidence": 0
                            }}
                        ]
                    }}

                    Rules:

                    - the likely match is based on the product description and colour in the email.
                    - product output must be taken from the previous product data.
                    - colour_code output must be taken from the previous product data.
                    - quantity must be an integer.
                    - If quantity is not stated in the email use 1.
                    - Return only products that are confidently matched.
                    - Do not invent product codes.
                    - Do not invent colour codes.
                    - All products must come from the supplied product data.
                    - confidence must be a number between 0 and 100, based on how confident you are that the product is a match.

                    Email data:
                    {json.dumps(parsed_result)}

                    Previous product data:
                    {json.dumps(product_search_data)}
                    """
                }
            ]
        )

        ai_response_3 = ai_response.choices[0].message.content

        try:
            parsed_result_3 = json.loads(ai_response_3)
        except Exception:
            parsed_result_3 = {
                "raw_response": ai_response_3
            }

        logging.info(f"AI result 3: {parsed_result_3}")

        product_size_data = fetch_sproc_data_json_explicit(
            "EXEC dbo.[breakneck_product_sizes_3] @items=?",
            [json.dumps(parsed_result_3)]
        )

        ai_response = client.chat.completions.create(
            model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
            messages=[
                {
                        "role": "system",
                            "content": f"""
                        You are an email processing assistant.

                        Return VALID JSON ONLY.

                        Do not return markdown.
                        Do not return explanations.
                        Do not return code fences.
                        Do not return any text outside the JSON object.

                        Return a JSON object with the following structure:

                        {{
                            "email_data": {{}},
                            "customer_data": {{}},
                            "products": [
                                {{
                                    "product": "",
                                    "description": "",
                                    "colour_code": "",
                                    "colour": "",
                                    "size": ""
                                    "quantity": 0
                                }}
                            ]
                        }}

                        Instructions:

                        1. Populate email_data from the supplied Email data.
                        2. Populate customer_data from the selected customer information.
                        3. Populate products from the Selected Products data.
                        4. match the sizes from the email data to the product size data
                        5. Only use products and sizes that exist in the supplied data.
                        6. Do not invent values.
                        7. Return valid JSON only.

                        Email data:
                        {json.dumps(parsed_result)}

                        Selected customer:
                        {json.dumps(parsed_result_2)}

                        Selected Products:
                        {json.dumps(parsed_result_3)}

                        Product size data:
                        {json.dumps(product_size_data)}
                        """
                }
            ]
        )

        ai_response_4 = ai_response.choices[0].message.content

        try:
            parsed_result_4 = json.loads(ai_response_4)
        except Exception:
            parsed_result_4 = {
                "raw_response": ai_response_4
            }    

        logging.info(f"AI result 4: {parsed_result_4}")

        return func.HttpResponse(
            json.dumps(
                {
                    "success": True,
                    "email": {
                        "sender": sender,
                        "subject": subject,
                        "attachment_count": len(saved_files)
                    },
                    "attachments": saved_files,
                    "ai_result": parsed_result
                },
                default=str
            ),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception("Email processing failed")

        return func.HttpResponse(
            json.dumps(
                {
                    "success": False,
                    "error": str(ex),
                    "error_type": type(ex).__name__
                }
            ),
            mimetype="application/json",
            status_code=500
        )

def fetch_sproc_data_json(sproc_name: str):

    conn = get_datalake_connection()
    cursor = conn.cursor()

    cursor.execute(f"EXEC {sproc_name}")

    columns = [col[0] for col in cursor.description]

    try:

        rows = cursor.fetchall()

        conn.commit()

        data = [
            dict(zip(columns, row))
            for row in rows
        ]

        result = {
            "data": data
        }

    except Exception as e:

        logging.exception("Error fetching data from sproc")

        result = {
            "data": [],
            "error": str(e)
        }

    conn.close()

    return result

def fetch_sproc_data_json_explicit(
    sql: str,
    params: list = None
):

    conn = get_datalake_connection()
    cursor = conn.cursor()

    if params:
        cursor.execute(sql, params)
    else:
        cursor.execute(sql)

    columns = [col[0] for col in cursor.description]

    try:

        rows = cursor.fetchall()

        data = [
            dict(zip(columns, row))
            for row in rows
        ]

        result = {
            "data": data
        }

    except Exception as e:

        logging.exception("Error fetching data from sproc")

        result = {
            "data": [],
            "error": str(e)
        }

    conn.close()

    return result

def update_nsp_json_dump(
        nsp_reference: str,
        json_payload: str
):
    
    conn = get_datalake_connection()

    cursor = conn.cursor()

    cursor.execute(
        """
        EXEC dbo.Retail_NSP_Update_Master_with_Json_Dump
            @NSP_Reference=?,
            @Json_Dump=?
        """,
        nsp_reference,
        json_payload
    )

    conn.commit()

    conn.close()

def ExecuteStoredProcedure(
        sproc_name: str,
        params: list
):
    
    conn = get_datalake_connection()

    cursor = conn.cursor()

    placeholders = ",".join(["?"] * len(params))

    cursor.execute(
        f"EXEC {sproc_name} {placeholders}",
        params
    )

    conn.commit()

    conn.close()

@app.route(route="Supplier_confirmation_email_reader", auth_level=func.AuthLevel.FUNCTION)
def Supplier_confirmation_email_reader(req: func.HttpRequest) -> func.HttpResponse:

    try:

        # Parse payload
        data = req.get_json()

        subject = data.get("subject", "")
        sender = data.get("sender", "")
        body = data.get("body", "")
        attachments = data.get("attachments", [])

        logging.info(f"Subject: {subject}")
        logging.info(f"Sender : {sender}")
        logging.info(f"Attachments: {len(attachments)}")

        saved_files = save_email_attachments_to_blob(
            attachments=attachments,
            sender=sender
        )

        logging.warning(f"Saved files: {saved_files}")

        confirmation_reference_data = fetch_sproc_data_json("dbo.retail_GetNextSupplierConfirmationExtractionReference")
        confirmation_reference = str(
            confirmation_reference_data["data"][0]["extracted_records_reference"]
        )

        save_supplier_confirmation_file_attachments_in_datalake(saved_files, confirmation_reference)

        prompt_data = fetch_sproc_data_json(
            "dbo.Retail_AI_Prompts_GetActivePrompt @PromptCode='RetailSupplierConfirmation_Prompt_1'"
        )

        logging.warning(f"prompt_data: {prompt_data}")

        AI_Prompt_1 = prompt_data["data"][0]["PromptText"] if prompt_data["data"] else ""
        # confirmation_reference = confirmation_reference_data

        logging.warning(f"AI Prompt 1: {AI_Prompt_1}")
        

        # Save attachments
        saved_files = []

        attachment_text = []

        for attachment in attachments:

            filename = attachment.get("fileName")
            content_base64 = attachment.get("contentBase64")

            if not filename or not content_base64:
                continue

            file_bytes = base64.b64decode(content_base64)

            file_path = os.path.join(tempfile.gettempdir(), filename)

            with open(file_path, "wb") as f:
                f.write(file_bytes)

            # Extract content
            try:

                if filename.lower().endswith(".txt"):
                    attachment_text.append(
                        {
                            "FileName": filename,
                            "Content": file_bytes.decode("utf-8", errors="ignore")
                        }
                    )

                elif filename.lower().endswith(".pdf"):

                    reader = PdfReader(file_path)

                    pdf_text = "\n".join(
                        page.extract_text() or ""
                        for page in reader.pages
                    )

                    attachment_text.append(
                        {
                            "FileName": filename,
                            "Content": pdf_text
                        }
                    )
                if filename.lower().endswith(".zip"):

                    logging.warning(f"Processing ZIP file: {filename}")

                    timestamp = datetime.now(timezone.utc).strftime(
                        "%Y%m%d_%H%M%S"
                    )

                    zip_path = os.path.join(
                        tempfile.gettempdir(),
                        f"{timestamp}_{filename}"
                    )

                    with open(zip_path, "wb") as f:
                        f.write(file_bytes)

                    extract_folder = os.path.join(
                        tempfile.gettempdir(),
                        f"extract_{timestamp}_1"
                    )

                    os.makedirs(extract_folder, exist_ok=True)

                    with zipfile.ZipFile(zip_path, "r") as zip_ref:
                        zip_ref.extractall(extract_folder)

                    for root, dirs, files in os.walk(extract_folder):

                        for extracted_file in files:

                            extracted_path = os.path.join(
                                root,
                                extracted_file
                            )

                            extracted_ext = os.path.splitext(
                                extracted_file
                            )[1].lower()

                            logging.info(
                                f"Extracted from ZIP: {extracted_file}"
                            )

                            with open(extracted_path, "rb") as f:
                                extracted_bytes = f.read()

                            text_content = extract_text_from_file(
                                extracted_path,
                                extracted_file
                            )

                            if text_content:

                                attachment_text.append(
                                    {
                                        "FileName": extracted_file,
                                        "Content": text_content
                                    }
                                )
                    continue

            except Exception as ex:

                logging.warning(
                    f"Could not parse attachment {filename}: {str(ex)}"
                )

        logging.info(attachment_text)

        # Azure OpenAI / Foundry Client
        client = AzureOpenAI(
            api_key=os.environ["AZURE_OPENAI_KEY"],
            api_version="2024-10-21",
            azure_endpoint=os.environ["AZURE_OPENAI_ENDPOINT"]
        )

        ai_response = client.chat.completions.create(
            model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
            messages=[
                {
                    "role": "system",
                    "content": f"""

                    prompt: {AI_Prompt_1}
                    
                    From:
                    {sender}

                    Subject:
                    {subject}

                    Body:
                    {body}

                    ATTACHMENT CONTENTS:
                    {json.dumps(attachment_text)}

                    """

                }
            ]
        )

        ai_result = ai_response.choices[0].message.content

        try:
            parsed_result = json.loads(ai_result)
        except Exception:
            parsed_result = {
                "raw_response": ai_result
            }

        purchase_orders = parsed_result.get("purchase_order", [])

        if isinstance(purchase_orders, str):
            purchase_orders = [purchase_orders]

        purchase_orders = [
            str(po).strip().upper()
            for po in purchase_orders
            if po
        ]

        purchase_orders = list(dict.fromkeys(purchase_orders))

        purchase_orders = purchase_orders[:30]

        logging.info(f"{purchase_orders}")
        likeness_score = 95

        logging.info(f"{parsed_result}")

        PO_search_data = {
            "data": []
        }

        for po in purchase_orders:

            logging.info(
                f"Fetching PO data for {po}"
            )

            result = fetch_sproc_data_json(
                f"dbo.[breakneck_retail_purchase_orders] @purchase_order='{po}'"
            )

            logging.info(
                f"PO data for {po}: {result}"
            )

            if result and result.get("data"):
                PO_search_data["data"].extend(
                    result["data"]
                )

        seen = set()

        logging.info(
            f"Purchase Orders Found: {purchase_orders}"
        )

        logging.info(
            f"Merged PO rows: {len(PO_search_data['data'])}"
        )

        logging.info(f"Purchase order search result: {PO_search_data}")

        prompt_data = fetch_sproc_data_json(
            "dbo.Retail_AI_Prompts_GetActivePrompt @PromptCode='RetailSupplierConfirmation_Prompt_2'"
        )

        logging.warning(f"prompt_data: {prompt_data}")

        AI_Prompt_2 = prompt_data["data"][0]["PromptText"] if prompt_data["data"] else ""
        # confirmation_reference = confirmation_reference_data

        logging.warning(f"AI Prompt 2: {AI_Prompt_2}")
        save_supplier_confirmation_file_attachments_in_datalake(saved_files, confirmation_reference)

        ai_response = client.chat.completions.create(
            model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
            messages=[
                {
                    "role": "system",
                    "content": f"""

                    Prompt: 
                    {AI_Prompt_2}

                    Email data:
                    {json.dumps(parsed_result)}

                    Previous order data:
                    {json.dumps(PO_search_data, default=lambda o: o.isoformat())}

                    ATTACHMENT CONTENTS:
                    {json.dumps(attachment_text)}
                    """
                }
            ]
        )

        ai_result_2 = ai_response.choices[0].message.content

        try:
            parsed_result_2 = json.loads(ai_result_2)
        except Exception:
            parsed_result_2 = {
                "raw_response": ai_result_2
            }

        logging.info(f"AI result 2: {parsed_result_2}")

        save_supplier_confirmation_extractions(
            parsed_result_2,
           confirmation_reference
        )

        reader_id = insert_supplier_confirmation_reader(
            extracted_records_reference=str(confirmation_reference),
            sender=sender,
            subject=subject,
            body=body,
            attachment_count=len(attachments),
            ai_response_1=json.dumps(parsed_result, default=str),
            ai_response_2=json.dumps(parsed_result_2, default=str),
            contains_exceptions=False,
            manual_confirmation=False
        )

        logging.info(
            f"Supplier confirmation reader record created: {reader_id}"
        )


        logging.info(f"extracted matches: {parsed_result_2}")

        return func.HttpResponse(
            json.dumps(
                {
                    "success": True,
                    "email": {
                        "sender": sender,
                        "subject": subject,
                        "attachment_count": len(saved_files)
                    },
                    "attachments": saved_files,
                    "ai_result": parsed_result_2
                },
                default=str
            ),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception("Email processing failed")

        return func.HttpResponse(
            json.dumps(
                {
                    "success": False,
                    "error": str(ex),
                    "error_type": type(ex).__name__
                }
            ),
            mimetype="application/json",
            status_code=500
        )

def extract_text_from_file(
    file_path,
    file_name
):

    ext = os.path.splitext(
        file_name
    )[1].lower()

    if ext == ".pdf":

        reader = PdfReader(file_path)

        return "\n".join(
            page.extract_text() or ""
            for page in reader.pages
        )

    elif ext == ".txt":

        with open(
            file_path,
            "r",
            encoding="utf-8",
            errors="ignore"
        ) as f:

            return f.read()

    elif ext == ".csv":

        with open(
            file_path,
            "r",
            encoding="utf-8",
            errors="ignore"
        ) as f:

            return f.read()

    return None

def upload_file_to_blob(buffer: BytesIO, filename: str, sender: str = None):

    """
    Upload attachment to Azure Blob Storage.
    Returns blob metadata for SQL storage.
    """



    connection_string = get_secret("bannerreportblobsecret")
    container_name = "supplier-confirmations"

    blob_service_client = BlobServiceClient.from_connection_string(
        connection_string
    )

    logging.info(f"Uploading attachment to {filename}")

    blob_client = blob_service_client.get_blob_client(
        container=container_name,
        blob=filename
    )

    buffer.seek(0)

    logging.info(
        f"Uploading attachment to {filename}"
    )

    content_type = "application/octet-stream"

    if filename.lower().endswith(".pdf"):
        content_type = "application/pdf"
    elif filename.lower().endswith(".png"):
        content_type = "image/png"
    elif filename.lower().endswith(".jpg"):
        content_type = "image/jpeg"
    elif filename.lower().endswith(".jpeg"):
        content_type = "image/jpeg"

    blob_client.upload_blob(
        buffer,
        overwrite=True,
        content_settings=ContentSettings(
            content_type=content_type
        )
    )

    account_name = blob_service_client.account_name

    connection_string_parts = dict(
        item.split("=", 1)
        for item in connection_string.split(";")
        if "=" in item
    )

    account_key = connection_string_parts.get("AccountKey")

    sas_token = generate_blob_sas(
        account_name=account_name,
        container_name=container_name,
        blob_name=filename,
        account_key=account_key,
        permission=BlobSasPermissions(read=True),
        expiry=datetime.now(timezone.utc) + timedelta(days=1)
    )

    sas_url = (
        f"https://{account_name}.blob.core.windows.net/"
        f"{container_name}/{filename}?{sas_token}"
    )

    return {
        "ContainerName": container_name,
        "BlobPath": filename,
        "FileName": filename,
        "SAS_URL": sas_url
    }


def save_email_attachments_to_blob(
    attachments: list,
    sender: str
) -> list:

    logging.warning("Saving Emails to Blob Storage")

    uploaded_files = []

    for index, attachment in enumerate(attachments, start=1):

        try:

            filename = attachment.get("fileName")

            if not filename:
                continue

            file_content = attachment.get("contentBase64")

            if not file_content:
                continue

            file_bytes = base64.b64decode(file_content)

            file_extension = os.path.splitext(
                filename
            )[1].lower()

            timestamp = datetime.now(
                timezone.utc
            ).strftime("%Y%m%d_%H%M%S")

            #
            # ZIP PROCESSING
            #
            if file_extension == ".zip":

                logging.warning(
                    f"Processing ZIP: {filename}"
                )

                zip_path = os.path.join(
                    tempfile.gettempdir(),
                    f"{timestamp}_{filename}"
                )

                with open(zip_path, "wb") as f:
                    f.write(file_bytes)

                extract_folder = os.path.join(
                    tempfile.gettempdir(),
                    f"extract_{uuid.uuid4().hex}"
                )

                os.makedirs(
                    extract_folder,
                    exist_ok=True
                )

                with zipfile.ZipFile(
                    zip_path,
                    "r"
                ) as zip_ref:

                    zip_ref.extractall(
                        extract_folder
                    )

                for root, dirs, files in os.walk(
                    extract_folder
                ):

                    for extracted_file in files:

                        extracted_path = os.path.join(
                            root,
                            extracted_file
                        )

                        with open(
                            extracted_path,
                            "rb"
                        ) as f:

                            extracted_bytes = f.read()

                        extracted_ext = os.path.splitext(
                            extracted_file
                        )[1].lower()

                        upload_bytes = extracted_bytes
                        upload_ext = extracted_ext

                        #
                        # PDF -> PNG
                        #
                        if extracted_ext == ".pdf":

                            try:

                                upload_bytes = (
                                    convert_pdf_to_png(
                                        extracted_bytes,
                                        extracted_file
                                    )
                                )

                                upload_ext = ".png"

                            except Exception:

                                logging.exception(
                                    f"PDF conversion failed: "
                                    f"{extracted_file}"
                                )

                                continue

                        blob_filename = (
                            f"{timestamp}_zip_"
                            f"{uuid.uuid4().hex[:8]}"
                            f"{upload_ext}"
                        )

                        blob_result = upload_file_to_blob(
                            buffer=BytesIO(
                                upload_bytes
                            ),
                            filename=blob_filename,
                            sender=sender
                        )

                        blob_result[
                            "OriginalFileName"
                        ] = extracted_file

                        uploaded_files.append(
                            blob_result
                        )

                continue

            #
            # STANDARD ATTACHMENT
            #
            upload_bytes = file_bytes
            upload_ext = file_extension

            if file_extension == ".pdf":

                logging.warning(
                    f"Converting PDF: {filename}"
                )

                upload_bytes = convert_pdf_to_png(
                    file_bytes,
                    filename
                )

                upload_ext = ".png"

            blob_filename = (
                f"{timestamp}_attachment_"
                f"{index}"
                f"{upload_ext}"
            )

            blob_result = upload_file_to_blob(
                buffer=BytesIO(upload_bytes),
                filename=blob_filename,
                sender=sender
            )

            blob_result[
                "OriginalFileName"
            ] = filename

            uploaded_files.append(
                blob_result
            )

            logging.info(
                f"Uploaded: {filename}"
            )

        except Exception:

            logging.exception(
                f"Failed attachment: {filename}"
            )

    logging.warning(
        f"Returning uploaded files: "
        f"{json.dumps(uploaded_files, default=str)}"
    )

    return uploaded_files


def insert_supplier_confirmation_reader(
    extracted_records_reference: str,
    sender: str,
    subject: str,
    body: str,
    attachment_count: int,
    ai_response_1: str,
    ai_response_2: str,
    contains_exceptions: bool = False,
    manual_confirmation: bool = False
):

    conn = get_datalake_connection()

    cursor = conn.cursor()

    cursor.execute(
        """
        EXEC dbo.retail_InsertSupplierConfirmationReader
            @AI_response_1=?,
            @AI_response_2=?,
            @extracted_records_reference=?,
            @contains_exceptions=?,
            @manual_confirmation=?,
            @email_sender=?,
            @email_subject=?,
            @email_attachments=?
        """,
        ai_response_1,
        ai_response_2,
        extracted_records_reference,
        contains_exceptions,
        manual_confirmation,
        sender,
        subject,
        attachment_count
    )

    row = cursor.fetchone()

    conn.commit()
    conn.close()

    return row[0] if row else None

def save_supplier_confirmation_file_attachments_in_datalake(
    attachments,
    extracted_records_reference
):
    logging.warning("save supplier confirmation file attachments in datalake")
    logging.warning(attachments)
    """
    Inserts attachment records into
    dbo.retail_supplierConfirmationExtractionsAttachments

    attachments example:
    [
        {
            "ContainerName": "supplier-confirmations",
            "BlobPath": "20261125_080622_attachment_1.pdf",
            "FileName": "20261125_080622_attachment_1.pdf",
            "SAS_URL": "https://example.com/attachment_1.pdf"
        },
        {
            "ContainerName": "supplier-confirmations",
            "BlobPath": "20261125_080622_attachment_2.png",
            "FileName": "20261125_080622_attachment_2.png",
            "SAS_URL": "https://example.com/attachment_2.png"
        }
    ]
    """

    conn = get_datalake_connection()

    cursor = conn.cursor()

    insert_sql = """
        INSERT INTO dbo.retail_supplierConfirmationExtractionsAttachments
        (
            FileName,
            ContainerName,
            BlobPath,
            SAS_URL,
            CreatedDate,
            extracted_records_reference
        )
        VALUES (?, ?, ?, ?, ?, ?)
    """

    created_date = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")

    logging.warning(f"Saving attachments {attachments} attachment records")

    for attachment in attachments:
        cursor.execute(
            insert_sql,
            attachment["FileName"],
            attachment["ContainerName"],
            attachment["BlobPath"],
            attachment["SAS_URL"],
            created_date,
            str(extracted_records_reference)
        )

    conn.commit()

    logging.info(
        f"Saved {len(attachments)} attachment records "
        f"for extraction reference {extracted_records_reference}"
    )

def save_supplier_confirmation_extractions(
    extraction_rows,
    extracted_records_reference
):
    """
    Saves extracted supplier confirmation rows into
    dbo.retail_supplierConfirmationExtractions

    extraction_rows example:
    [
        {
            "PO_reference": "D1513844",
            "Original_Retail_item": "AAAW0904971",
            "original_retail_colour": "MINA",
            "original_retail_size": "C34",
            "original_retail_quantity": 12,
            "original_retail_due_date": "2026-11-30",
            "extracted_supplier_product": "Argoed pullover",
            "extracted_supplier_colour": "",
            "extracted_supplier_size": "34",
            "extracted_supplier_cost": "",
            "extracted_supplier_due_date": "2027-01-22"
        }
    ]
    """

    if isinstance(extraction_rows, dict):

        if "records" in extraction_rows:
            extraction_rows = extraction_rows["records"]
        else:
            extraction_rows = [extraction_rows]

    if not isinstance(extraction_rows, list):
        raise ValueError(
            f"Expected list of rows, received {type(extraction_rows)}"
        )

    conn = get_datalake_connection()
    cursor = conn.cursor()

    insert_sql = """
        INSERT INTO dbo.retail_supplierConfirmationExtractions
        (
            extracted_records_reference,
            PO_reference,
            Original_Retail_item,
            original_retail_colour,
            original_retail_size,
            original_retail_quantity,
            original_retail_due_date,
            supplier_confirmed_quantity,
            supplier_confirmed_due_date,
            extracted_supplier_product,
            extracted_supplier_colour,
            extracted_supplier_size,
            extracted_supplier_cost,
            supplier_order_reference
        )
        VALUES
        (
            ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
        )
    """

    for row in extraction_rows:

        cursor.execute(
            insert_sql,
            str(extracted_records_reference),
            row.get("PO_reference"),
            row.get("Original_Retail_item"),
            row.get("original_retail_colour"),
            row.get("original_retail_size"),
            row.get("original_retail_quantity"),
            row.get("original_retail_due_date"),
            row.get("original_retail_quantity"),  # supplier_confirmed_quantity
            row.get("extracted_supplier_due_date"),  # supplier_confirmed_due_date
            row.get("extracted_supplier_product"),
            row.get("extracted_supplier_colour"),
            row.get("extracted_supplier_size"),
            row.get("extracted_supplier_cost"),
            row.get("supplier_order_Reference")
        )

    conn.commit() 

    logging.info(
        f"Saved {len(extraction_rows)} supplier confirmation rows "
        f"for extraction reference {extracted_records_reference}"
    )

@app.route(
    route="fetchSupplierConfirmationLineData",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchSupplierConfirmationLineData(
    req: func.HttpRequest
) -> func.HttpResponse:

    extraction_reference = req.params.get("extraction_reference")

    logging.info(f"Fetching supplier confirmation line data for extraction reference: {extraction_reference}")

    if not extraction_reference:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Extraction reference is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        result = fetch_sproc_data_json(
            f"dbo.Retail_SupplierConfirmation_getRowDataByReference @extracted_records_reference='{extraction_reference}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": result
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(
    route="fetchSupplierConfirmationattachments",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchSupplierConfirmationattachments(
    req: func.HttpRequest
) -> func.HttpResponse:

    extraction_reference = req.params.get("extraction_reference")

    logging.info(f"Fetching supplier confirmation attachments for extraction reference: {extraction_reference}")

    if not extraction_reference:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Extraction reference is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        attachments = fetch_sproc_data_json(
            f"dbo.retail_supplierConfirmaton_GetAttachmentsByReference @extraction_reference='{extraction_reference}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": attachments
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

@app.route(
    route="fetchSupplierConfirmationMainData",
    auth_level=func.AuthLevel.FUNCTION
)
def fetchSupplierConfirmationMainData(
    req: func.HttpRequest
) -> func.HttpResponse:

    extraction_reference = req.params.get("extraction_reference")

    logging.info(f"Fetching supplier confirmation main data for extraction reference: {extraction_reference}")

    if not extraction_reference:
        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Extraction reference is required"
            }),
            mimetype="application/json",
            status_code=400
        )

    try:

        main_data = fetch_sproc_data_json(
            f"dbo.retail_supplierConfirmations_getMainDataByReference @extracted_records_reference='{extraction_reference}'"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "data": main_data
            }, default=str),
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception(ex)

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

def convert_pdf_to_png(
    pdf_bytes: bytes,
    filename: str
):
    """
    Converts page 1 of a PDF into a PNG.

    Returns:
    PNG bytes
    """

    pdf_document = fitz.open(
        stream=pdf_bytes,
        filetype="pdf"
    )

    page = pdf_document.load_page(0)

    pix = page.get_pixmap(
        matrix=fitz.Matrix(2, 2)
    )

    png_bytes = pix.tobytes("png")

    pdf_document.close()

    return png_bytes

@app.route(
    route="GenerateNSPPdf",
    auth_level=func.AuthLevel.FUNCTION
)
def GenerateNSPPdf(
    req: func.HttpRequest
) -> func.HttpResponse:

    try:

        nsp_code = req.params.get("nsp")

        if not nsp_code:

            return func.HttpResponse(
                "Missing nsp parameter",
                status_code=400
            )

        result = fetch_sproc_data_json(
            f"dbo.Retail_NSP_LoadExistingRecord @NSP='{nsp_code}'"
        )

        if not result.get("data"):

            return func.HttpResponse(
                "NSP not found",
                status_code=404
            )

        row = result["data"][0]

        form_data = json.loads(
            row["Json_Dump"]
        )

        pdf_bytes = build_nsp_pdf(
            form_data
        )

        return func.HttpResponse(
            body=pdf_bytes,
            mimetype="application/pdf",
            headers={
                "Content-Disposition":
                    f'attachment; filename="NSP_{nsp_code}.pdf"'
            },
            status_code=200
        )

    except Exception:

        logging.exception(
            "GenerateNSPPdf failed"
        )

        return func.HttpResponse(
            "Failed to generate PDF",
            status_code=500
        )

def build_nsp_pdf(form_data: dict) -> bytes:

    buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        buffer,
        title=form_data.get("nspSheetCode", "NSP"),
        leftMargin=15 * mm,
        rightMargin=15 * mm,
        topMargin=15 * mm,
        bottomMargin=15 * mm
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "TitleStyle",
        parent=styles["Title"],
        alignment=TA_CENTER,
        fontSize=24,
        textColor=colors.HexColor("#572C85"),
        spaceAfter=20
    )

    section_style = ParagraphStyle(
        "SectionStyle",
        parent=styles["Heading1"],
        fontSize=14,
        textColor=colors.HexColor("#572C85"),
        spaceBefore=10,
        spaceAfter=10
    )

    subsection_style = ParagraphStyle(
        "SubSectionStyle",
        parent=styles["Heading2"],
        textColor=colors.HexColor("#572C85")
    )

    elements = []

    def safe(value):
        if value is None:
            return ""
        return str(value)

    def table_block(rows, col_widths=None):

        table = Table(
            rows,
            colWidths=col_widths
        )

        table.setStyle(
            TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),

                ("BACKGROUND",
                 (0, 0),
                 (0, -1),
                 colors.HexColor("#F3F4F6")),

                ("FONTNAME",
                 (0, 0),
                 (0, -1),
                 "Helvetica-Bold"),

                ("VALIGN",
                 (0, 0),
                 (-1, -1),
                 "MIDDLE"),

                ("ROWBACKGROUNDS",
                 (0, 0),
                 (-1, -1),
                 [colors.white,
                  colors.HexColor("#FAFAFA")]),
            ])
        )

        return table

    nsp_ref = safe(
        form_data.get("nspSheetCode")
    )

    products = form_data.get(
        "selectedProducts"
    ) or []

    stores = form_data.get(
        "selectedStoreDetails"
    ) or []

    #
    # COVER PAGE
    #

    elements.append(
        Paragraph(
            "NEW SCHOOL PRODUCT REQUEST",
            title_style
        )
    )

    elements.append(
        Paragraph(
            f"NSP Reference: {nsp_ref}",
            styles["Heading2"]
        )
    )

    elements.append(
        Spacer(1, 20)
    )

    elements.append(
        Paragraph(
            "School Summary",
            section_style
        )
    )

    elements.append(
        table_block([
            ["School",
             safe(form_data.get("schoolFullName"))],

            ["URN",
             safe(form_data.get("schoolURN"))],

            ["School Type",
             safe(form_data.get("schoolType"))],

            ["Supply Type",
             safe(form_data.get("supplyType"))],

            ["Contract Type",
             safe(form_data.get("contractType"))],

            ["Requested Go Live",
             safe(form_data.get("requestedGoLive"))]
        ],
        [160, 300])
    )

    elements.append(
        Spacer(1, 15)
    )

    elements.append(
        Paragraph(
            "Key Statistics",
            section_style
        )
    )

    elements.append(
        table_block([
            ["Total Pupils",
             safe(form_data.get("totalPupils"))],

            ["Boys %",
             safe(form_data.get("expectedGenderBoys"))],

            ["Girls %",
             safe(form_data.get("expectedGenderGirls"))],

            ["School Years",
             ", ".join(
                 form_data.get("schoolYears") or []
             )],

            ["Store Count",
             str(len(stores))],

            ["Product Count",
             str(len(products))]
        ],
        [130, 350])
    )


    #
    # STORES
    #

    elements.append(
        Paragraph(
            "Selected Stores",
            section_style
        )
    )

    if stores:

        store_rows = [
            ["Store Code", "Store Name"]
        ]

        for store in stores:

            store_rows.append([
                safe(store.get("Store")),
                safe(store.get("Name"))
            ])

        stores_table = Table(
            store_rows,
            colWidths=[100, 350]
        )

        stores_table.setStyle(
            TableStyle([
                ("GRID",
                 (0, 0),
                 (-1, -1),
                 0.5,
                 colors.grey),

                ("BACKGROUND",
                 (0, 0),
                 (-1, 0),
                 colors.HexColor("#572C85")),

                ("TEXTCOLOR",
                 (0, 0),
                 (-1, 0),
                 colors.white),

                ("FONTNAME",
                 (0, 0),
                 (-1, 0),
                 "Helvetica-Bold")
            ])
        )

        elements.append(stores_table)

    else:

        elements.append(
            Paragraph(
                "No stores selected.",
                styles["BodyText"]
            )
        )

    #
    # PRODUCTS
    #

    for index, product in enumerate(products, 1):

        elements.append(
            Paragraph(
                f"Product {index}",
                section_style
            )
        )

        elements.append(
            Paragraph(
                safe(
                    product.get("productDescription")
                ),
                subsection_style
            )
        )

        elements.append(
            Spacer(1, 8)
        )

        elements.append(
            Paragraph(
                "Product Details",
                styles["Heading3"]
            )
        )

        elements.append(
            table_block([
                ["Product Code",
                 safe(product.get("product"))],

                ["Colour",
                 safe(product.get("colour"))],

                ["Product Group",
                 safe(product.get("productGroup"))],

                ["Gender",
                 safe(product.get("gender"))],

                ["Years",
                 ", ".join(
                     product.get("years") or []
                 )],

                ["NSP Type",
                 safe(product.get("typeOfNSP"))],

                ["Previous Product",
                 safe(product.get("previousProductCode"))]
            ],
            [130, 350])
        )

        elements.append(
            Spacer(1, 10)
        )

        elements.append(
            Paragraph(
                "Embellishment Details",
                styles["Heading3"]
            )
        )

        elements.append(
            table_block([
                ["Badge Code",
                 safe(product.get("badgeCode"))],

                ["Badge Description",
                 safe(product.get("badgeDescription"))],

                ["Supplier",
                 safe(product.get("badgeSupplier"))],

                ["Stitch Count",
                 safe(product.get("badgeStitchCount"))]
            ],
            [130, 350])
        )

        elements.append(
            Spacer(1, 10)
        )

        elements.append(
            Paragraph(
                "Commercial Information",
                styles["Heading3"]
            )
        )

        elements.append(
            table_block([
                ["RRP",
                 f"£{safe(product.get('rrp'))}"],

                ["Lead Time",
                 f"{safe(product.get('leadTimeDays'))} Days"],

                ["Expected Ready Date",
                 safe(product.get("expectedCompletionDate"))],

                ["Go Live Status",
                 safe(product.get("goLiveStatus"))]
            ],
            [130, 350])
        )


    #
    # NOTES PAGE
    #

    elements.append(
        Paragraph(
            "Additional Notes",
            section_style
        )
    )

    elements.append(
        Paragraph(
            "Notes For Merchandising",
            styles["Heading2"]
        )
    )

    elements.append(
        table_block([
            [
                "",
                safe(
                    form_data.get(
                        "notesForMerchandising"
                    )
                )
            ]
        ],
        [20, 460])
    )

    elements.append(
        Spacer(1, 20)
    )

    elements.append(
        Paragraph(
            "Notes For CAM",
            styles["Heading2"]
        )
    )

    elements.append(
        table_block([
            [
                "",
                safe(
                    form_data.get(
                        "notesForCAM"
                    )
                )
            ]
        ],
        [20, 460])
    )

    doc.build(elements)

    pdf_bytes = buffer.getvalue()

    buffer.close()

    return pdf_bytes

@app.route(
    route="GenerateNSPExcel",
    auth_level=func.AuthLevel.FUNCTION
)
def GenerateNSPExcel(
    req: func.HttpRequest
) -> func.HttpResponse:

    try:

        nsp_code = req.params.get("nsp")

        if not nsp_code:
            return func.HttpResponse(
                "Missing nsp parameter",
                status_code=400
            )

        result = fetch_sproc_data_json(
            f"dbo.Retail_NSP_LoadExistingRecord @NSP='{nsp_code}'"
        )

        if not result.get("data"):
            return func.HttpResponse(
                "NSP not found",
                status_code=404
            )

        row = result["data"][0]

        form_data = json.loads(
            row["Json_Dump"]
        )

        excel_bytes = build_nsp_excel(
            form_data
        )

        return func.HttpResponse(
            body=excel_bytes,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition":
                    f'attachment; filename="NSP_{nsp_code}.xlsx"'
            },
            status_code=200
        )

    except Exception:

        logging.exception(
            "GenerateNSPExcel failed"
        )

        return func.HttpResponse(
            "Failed to generate Excel",
            status_code=500
        )

def build_nsp_excel(
    form_data: dict
) -> bytes:

    output = io.BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        #
        # SUMMARY
        #

        summary_df = pd.DataFrame([
            {
                "NSP Reference":
                    form_data.get("nspSheetCode"),

                "School":
                    form_data.get("schoolFullName"),

                "URN":
                    form_data.get("schoolURN"),

                "School Type":
                    form_data.get("schoolType"),

                "Supply Type":
                    form_data.get("supplyType"),

                "Contract Type":
                    form_data.get("contractType"),

                "Region":
                    form_data.get("selectedRegion"),

                "Requested Go Live":
                    form_data.get("requestedGoLive"),

                "Total Pupils":
                    form_data.get("totalPupils"),

                "Boys %":
                    form_data.get("expectedGenderBoys"),

                "Girls %":
                    form_data.get("expectedGenderGirls"),

                "School Years":
                    ", ".join(
                        form_data.get("schoolYears") or []
                    )
            }
        ])

        summary_df.to_excel(
            writer,
            sheet_name="Summary",
            index=False
        )

        #
        # STORES
        #

        stores_df = pd.DataFrame(
            form_data.get(
                "selectedStoreDetails",
                []
            )
        )

        stores_df.to_excel(
            writer,
            sheet_name="Stores",
            index=False
        )

        #
        # PRODUCTS
        #

        products = (
            form_data.get(
                "selectedProducts",
                []
            )
        )

        product_rows = []

        for product in products:

            product_rows.append({

                "Product Group":
                    product.get("productGroup"),

                "Product Code":
                    product.get("product"),

                "Description":
                    product.get("productDescription"),

                "Colour":
                    product.get("colour"),

                "Gender":
                    product.get("gender"),

                "NSP Type":
                    product.get("typeOfNSP"),

                "Previous Product":
                    product.get("previousProductCode"),

                "Badge Code":
                    product.get("badgeCode"),

                "Badge Description":
                    product.get("badgeDescription"),

                "Badge Supplier":
                    product.get("badgeSupplier"),

                "Badge Stitch Count":
                    product.get("badgeStitchCount"),

                "RRP":
                    product.get("rrp"),

                "Lead Time Days":
                    product.get("leadTimeDays"),

                "Expected Completion":
                    product.get("expectedCompletionDate"),

                "Go Live Status":
                    product.get("goLiveStatus"),

                "Years":
                    ", ".join(
                        product.get("years", [])
                    ),

                "Samples":
                    product.get("samples"),

                "Route":
                    product.get("route"),

                "Compulsory":
                    product.get("compulsory"),

                "Conveyor":
                    product.get("conveyorItem"),

                "Take Back Orders":
                    product.get("takeBackOrders")
            })

        products_df = pd.DataFrame(
            product_rows
        )

        products_df.to_excel(
            writer,
            sheet_name="Products",
            index=False
        )

        #
        # PRODUCT YEARS
        #

        years_rows = []

        for product in products:

            for year in product.get(
                "years",
                []
            ):

                years_rows.append({

                    "Product Code":
                        product.get("product"),

                    "Description":
                        product.get(
                            "productDescription"
                        ),

                    "Year":
                        year
                })

        pd.DataFrame(
            years_rows
        ).to_excel(
            writer,
            sheet_name="ProductYears",
            index=False
        )

        #
        # NOTES
        #

        notes_df = pd.DataFrame([
            {

                "Notes For Merchandising":
                    form_data.get(
                        "notesForMerchandising"
                    ),

                "Notes For CAM":
                    form_data.get(
                        "notesForCAM"
                    )
            }
        ])

        notes_df.to_excel(
            writer,
            sheet_name="Notes",
            index=False
        )

        #
        # RAW JSON
        #

        pd.DataFrame([
            {
                "Json":
                json.dumps(
                    form_data,
                    indent=2
                )
            }
        ]).to_excel(
            writer,
            sheet_name="RawJson",
            index=False
        )

        #
        # AUTO WIDTH
        #

        workbook = writer.book

        for sheet in workbook.worksheets:

            for column in sheet.columns:

                max_length = 0

                column_letter = (
                    column[0].column_letter
                )

                for cell in column:

                    try:

                        value = str(
                            cell.value
                        )

                        if len(value) > max_length:

                            max_length = len(
                                value
                            )

                    except:

                        pass

                sheet.column_dimensions[
                    column_letter
                ].width = min(
                    max_length + 2,
                    50
                )

    output.seek(0)

    return output.getvalue()


ALLOWED_LOOKUPS = {
    "Tier",
    "Ranged",
    "SizeGroup",
    "LogoType",
    "EmbType",
    "SupplyType"
}

ALLOWED_ACTIONS = {
    "save",
    "deactivate"
}

def fetch_sproc_data_json_params(sproc_name: str,params: tuple = ()):
    conn = get_datalake_connection()
    try:
        cursor = conn.cursor()
        sql = f"EXEC {sproc_name}"
        logging.info(f"SQL = {sql}")
        logging.info(f"PARAMS = {params}")
        cursor.execute(sql, params)
        while cursor.description is None:
            if not cursor.nextset():
                break
        if cursor.description is None:
            return {"data": []}
        columns = [col[0] for col in cursor.description]
        rows = cursor.fetchall()
        data = [
            dict(zip(columns, row))
            for row in rows
        ]
        return {
            "data": data
        }
    except Exception as e:
        logging.exception("Error fetching data from sproc")
        return {
            "data": [],
            "error": str(e)
        }
    finally:
        conn.close()

def execute_sproc_params(sproc_name: str, params: tuple = ()):
    conn = get_datalake_connection()
    try:
        cursor = conn.cursor()
        sql = f"EXEC {sproc_name}"
        logging.info(f"SQL = {sql}")
        logging.info(f"PARAMS = {params}")
        cursor.execute(sql, params)
        row = None
        while True:
            if cursor.description is not None:
                try:
                    row = cursor.fetchone()
                except:
                    row = None
                break
            if not cursor.nextset():
                break
        conn.commit()
        return row
    finally:
        conn.close()

ALLOWED_LOOKUPS = {
    "Tier",
    "Ranged",
    "SizeGroup",
    "LogoType",
    "EmbType",
    "ValueType"
}

ALLOWED_ACTIONS = {
    "save",
    "deactivate"
}

@app.route(route="Retail_GTMR_Lookup", methods=["GET", "POST"])
def retail_gtmr_lookup(req: func.HttpRequest) -> func.HttpResponse:
    try:
        ########################################################
        # GET RECORDS
        ########################################################
        if req.method == "GET":
            lookup_type = req.params.get("lookupType")
            if lookup_type not in ALLOWED_LOOKUPS:
                return func.HttpResponse(
                    json.dumps({
                        "success": False,
                        "message": "Invalid lookupType"
                    }),
                    mimetype="application/json",
                    status_code=400
                )
            result = fetch_sproc_data_json_params(
                "dbo.Retail_GTMR_GetLookup @LookupType=?",
                (
                    lookup_type,
                )
            )
            return func.HttpResponse(
                json.dumps({
                    "success": True,
                    "lookupType": lookup_type,
                    "records": result["data"]
                }, default=str),
                mimetype="application/json",
                status_code=200
            )
        ########################################################
        # POST
        ########################################################
        try:
            body = req.get_json()
        except ValueError:
            return func.HttpResponse(
                json.dumps({
                    "success": False,
                    "message": "Invalid JSON"
                }),
                mimetype="application/json",
                status_code=400
            )
        
        action = body.get("action")
        lookup_type = body.get("lookupType")

        if action not in ALLOWED_ACTIONS:
            return func.HttpResponse(
                json.dumps({
                    "success": False,
                    "message": "Invalid action"
                }),
                mimetype="application/json",
                status_code=400
            )
        
        if lookup_type not in ALLOWED_LOOKUPS:
            return func.HttpResponse(
                json.dumps({
                    "success": False,
                    "message": "Invalid lookupType"
                }),
                mimetype="application/json",
                status_code=400
            )

        ########################################################
        # SAVE
        ########################################################

        if action == "save":
            record_id = body.get("id")
            description = str(
                body.get("description", "")
            ).strip()
            sort_order = body.get(
                "sortOrder",
                1
            )
            active = body.get(
                "active",
                True
            )
            if not description:
                return func.HttpResponse(
                    json.dumps({
                        "success": False,
                        "message": "Description is required"
                    }),
                    mimetype="application/json",
                    status_code=400
                )
            if len(description) > 100:
                return func.HttpResponse(
                    json.dumps({
                        "success": False,
                        "message": "Description exceeds 100 characters"
                    }),
                    mimetype="application/json",
                    status_code=400
                )
            try:
                sort_order = int(sort_order)
            except:
                return func.HttpResponse(
                    json.dumps({
                        "success": False,
                        "message": "SortOrder must be numeric"
                    }),
                    mimetype="application/json",
                    status_code=400
                )

            result = execute_sproc_params(
                """
                dbo.Retail_GTMR_SaveLookup
                    @LookupType=?,
                    @ID=?,
                    @Description=?,
                    @SortOrder=?,
                    @Active=?
                """,
                (
                    lookup_type,
                    record_id,
                    description,
                    sort_order,
                    active
                )
            )
            new_id = None
            if result:
                new_id = int(result[0])
            return func.HttpResponse(
                json.dumps({
                    "success": True,
                    "message": "Record saved",
                    "id": new_id
                }),
                mimetype="application/json",
                status_code=200
            )
        ########################################################
        # DEACTIVATE
        ########################################################

        if action == "deactivate":
            record_id = body.get("id")
            if not record_id:
                return func.HttpResponse(
                    json.dumps({
                        "success": False,
                        "message": "ID is required"
                    }),
                    mimetype="application/json",
                    status_code=400
                )
            execute_sproc_params(
                """
                dbo.Retail_GTMR_DeactivateLookup
                    @LookupType=?,
                    @ID=?
                """,
                (
                    lookup_type,
                    record_id
                )
            )
            return func.HttpResponse(
                json.dumps({
                    "success": True,
                    "message": "Record deactivated"
                }),
                mimetype="application/json",
                status_code=200
            )

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "message": "Unknown request"
            }),
            mimetype="application/json",
            status_code=400
        )

    except Exception as ex:

        logging.exception(
            "Retail_GTMR_Lookup failure"
        )

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "error": str(ex)
            }),
            mimetype="application/json",
            status_code=500
        )

def fetch_sproc_data_json_V2(sproc_name: str):

    conn = None
    cursor = None

    try:
        conn = get_datalake_connection()
        cursor = conn.cursor()

        logging.warning(f"Executing stored procedure: {sproc_name}")

        cursor.execute(f"EXEC {sproc_name}")

        data = []

        # Find the first result set containing columns
        while True:

            if cursor.description is not None:

                columns = [
                    col[0]
                    for col in cursor.description
                ]

                rows = cursor.fetchall()

                data = [
                    dict(zip(columns, row))
                    for row in rows
                ]

                break

            # Move to the next SQL result set
            if not cursor.nextset():
                break

        conn.commit()

        logging.warning(
            f"Stored procedure completed: {sproc_name}"
        )

        return {
            "success": True,
            "data": data
        }

    except Exception as e:

        logging.exception(
            f"Error executing stored procedure: {sproc_name}"
        )

        if conn:
            conn.rollback()

        return {
            "success": False,
            "data": [],
            "error": str(e)
        }

    finally:

        if cursor:
            cursor.close()

        if conn:
            conn.close()



@app.route(
    route="Retail_trigger_POBatchProcess",
    auth_level=func.AuthLevel.FUNCTION
)
def Retail_trigger_POBatchProcess(req: func.HttpRequest) -> func.HttpResponse:

    logging.warning("Starting Purchase Order Batch Process")

    sprocs = [
        "dbo.Retail_PO_ValidateStaging",
        "dbo.Retail_PO_UpdateRequestedForDateConv",
        "dbo.Retail_PO_GenerateReferences",
        "dbo.Retail_PO_CalculateCapacityPlan_Batch",
        "dbo.Retail_PO_GeneratePrimaUpload"
    ]

    results = []

    try:

        for sproc in sprocs:

            logging.warning(f"Running: {sproc}")

            result = fetch_sproc_data_json_V2(sproc)

            results.append({
                "StoredProcedure": sproc,
                "Result": result
            })

            if not result.get("success"):

                logging.error(
                    f"Batch stopped. Failed procedure: {sproc}"
                )

                return func.HttpResponse(
                    json.dumps({
                        "success": False,
                        "failed_procedure": sproc,
                        "results": results
                    }, default=str),
                    status_code=500,
                    mimetype="application/json"
                )

        logging.warning(
            "Purchase Order Batch Process completed successfully"
        )

        return func.HttpResponse(
            json.dumps({
                "success": True,
                "message": "All stored procedures completed",
                "results": results
            }, default=str),
            status_code=200,
            mimetype="application/json"
        )

    except Exception as e:

        logging.exception("Purchase Order Batch Process failed")

        return func.HttpResponse(
            json.dumps({
                "success": False,
                "error": str(e)
            }),
            status_code=500,
            mimetype="application/json"
        )
    
@app.route(route="retail_GeneratePrimaPOCSVFiles", auth_level=func.AuthLevel.FUNCTION)
def retail_GeneratePrimaPOCSVFiles(req: func.HttpRequest) -> func.HttpResponse:
    try:

       ## trigger_sproc("dbo.Retail_PO_RunBatchProcess")

        result = fetch_sproc_data_json(
            "dbo.Retail_PO_GetPendingPrimaUploads"
        )
        rows = result.get("data", [])
        if not rows:
            return func.HttpResponse(
                "No files to generate",
                status_code=200
            )
        df = pd.DataFrame(rows)
        connection_string = get_secret("bannerreportblobsecret")
        blob_service_client = (BlobServiceClient.from_connection_string(connection_string))
        container_name = "retail-purchase-orders"
        generated_files = []

        for po_reference, group in df.groupby("POReference"):
            output_rows = []
            for _, row in group.iterrows():
                csv_row = [""] * 30  # A through AD
                # A
                csv_row[0] = "I"
                # B
                csv_row[1] = "F"
                # C
                csv_row[2] = row["POReference"]
                # D
                csv_row[3] = "A"
                # E
                csv_row[4] = "No"
                # F
                csv_row[5] = row["Supplier"]
                # L
                csv_row[11] = row["Warehouse"]
                # M
                csv_row[12] = "100"
                # S
                # S - Capacity Planned Date
                raw_date = row["CapacityPlannedDate"]

                if pd.notna(raw_date) and str(raw_date).strip():
                    parsed_date = pd.to_datetime(
                        raw_date,
                        dayfirst=True,
                        errors="raise"
                    )

                    csv_row[18] = parsed_date.strftime("%d/%m/%Y")
                else:
                    csv_row[18] = ""

                logging.info(
                    "CapacityPlannedDate sample: %s | Type: %s",
                    df["CapacityPlannedDate"].iloc[0],
                    type(df["CapacityPlannedDate"].iloc[0])
                )
                # W
                csv_row[22] = row["ProductCode"]
                # Y
                csv_row[24] = row["ProductColour"]
                # Z
                csv_row[25] = row["ProductSize"]
                # AC
                csv_row[28] = row["TotalQuantity"]
                # AD
                csv_row[29] = row["Price"]

                output_rows.append(csv_row)
            output_df = pd.DataFrame(output_rows)
            csv_buffer = io.StringIO()
            output_df.to_csv(
                csv_buffer,
                index=False,
                header=False
            )
            blob_name = f"PO_upload_{po_reference}.csv"
            blob_client = ( blob_service_client.get_blob_client(
                    container=container_name,
                    blob=blob_name
                )
            )
            blob_client.upload_blob(
                csv_buffer.getvalue(),
                overwrite=True
            )
            generated_files.append(blob_name)
        return func.HttpResponse(
            json.dumps(
                {
                    "files_generated": generated_files
                }
            ),
            mimetype="application/json",
            status_code=200
        )

    except Exception:
        logging.exception(
            "GeneratePrimaCSVFiles failed"
        )
        return func.HttpResponse(
            "Failed to generate CSV files",
            status_code=500
        )

@app.route(route="Retail_MatchBannerOrderData", auth_level=func.AuthLevel.FUNCTION)
def Retail_MatchBannerOrderData(req: func.HttpRequest) -> func.HttpResponse:

    try:

        T_Order_data = fetch_view_data_json("dbo.SupplierConfirmation_BanToMonk")

        logging.info(T_Order_data)

        orders = T_Order_data["data"]

        # Group order lines by order number
        grouped_orders = defaultdict(list)

        for row in orders:
            grouped_orders[row["Order_Number"]].append(row)

        # Process each unique order
        for order_number, order_lines in grouped_orders.items():

            customer_reference = order_lines[0]["Customer_Reference"]
            supplier_order_reference = order_lines[0]["Order_Number"]

            logging.info(f"Processing Order: {order_number}")
            logging.info(f"Customer Reference: {customer_reference}")

            
            prompt_data = fetch_sproc_data_json(
                "dbo.Retail_AI_Prompts_GetActivePrompt @PromptCode='RetailWholesalePOSOMatch_Prompt_1'"
            )

            AI_Prompt_1 = prompt_data["data"][0]["PromptText"] if prompt_data["data"] else ""
            
            logging.warning(f"AI Prompt 1: {AI_Prompt_1}")
            
            # Azure OpenAI / Foundry Client
            client = AzureOpenAI(
                api_key=os.environ["AZURE_OPENAI_KEY"],
                api_version="2024-10-21",
                azure_endpoint=os.environ["AZURE_OPENAI_ENDPOINT"]
            )

            ai_response = client.chat.completions.create(
                model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
                messages=[
                    {
                        "role": "system",
                        "content": f"""

                        prompt: {AI_Prompt_1}
                        Order data:
                        {json.dumps(order_lines, default=lambda o: o.isoformat())}

                        supplier_order_reference: {supplier_order_reference}

                        """

                    }
                ]
            )

            ai_result = ai_response.choices[0].message.content

            try:
                parsed_result = json.loads(ai_result)
            except Exception:
                parsed_result = {
                    "raw_response": ai_result
                }

            purchase_orders = parsed_result.get("purchase_order", [])

            if isinstance(purchase_orders, str):
                purchase_orders = [purchase_orders]

            purchase_orders = [
                str(po).strip().upper()
                for po in purchase_orders
                if po
            ]

            purchase_orders = list(dict.fromkeys(purchase_orders))

            purchase_orders = purchase_orders[:30]

            logging.info(f"Purchase Orders: {purchase_orders}")
            likeness_score = 95

            logging.info(f"{parsed_result}")

            PO_search_data = {
                "data": []
            }

            for po in purchase_orders:

                logging.info(
                    f"Fetching PO data for {po}"
                )

                result = fetch_sproc_data_json(
                    f"dbo.[breakneck_retail_purchase_orders] @purchase_order='{po}'"
                )

                logging.info(
                    f"PO data for {po}: {result}"
                )

                if result and result.get("data"):
                    PO_search_data["data"].extend(
                        result["data"]
                    )

            seen = set()

            logging.info(
                f"Purchase Orders Found: {purchase_orders}"
            )

            logging.info(
                f"Merged PO rows: {len(PO_search_data['data'])}"
            )

            logging.info(f"Purchase order search result: {PO_search_data}")

            prompt_data = fetch_sproc_data_json(
                "dbo.Retail_AI_Prompts_GetActivePrompt @PromptCode='RetailWholesalePOSOMatch_Prompt_2'"
            )

            logging.warning(f"prompt_data: {prompt_data}")

            AI_Prompt_2 = prompt_data["data"][0]["PromptText"] if prompt_data["data"] else ""
            # confirmation_reference = confirmation_reference_data

            logging.warning(f"AI Prompt 2: {AI_Prompt_2}")

            ai_response = client.chat.completions.create(
                model=os.environ["AZURE_OPENAI_DEPLOYMENT"],
                messages=[
                    {
                        "role": "system",
                        "content": f"""

                        Prompt: 
                        {AI_Prompt_2}

                        Supplier Order Data:
                        {json.dumps(order_lines, default=lambda o: o.isoformat())}

                        Order order data:
                        {json.dumps(PO_search_data, default=lambda o: o.isoformat())}

                        """
                    }
                ]
            )

            ai_result_2 = ai_response.choices[0].message.content

            try:
                parsed_result_2 = json.loads(ai_result_2)
            except Exception:
                parsed_result_2 = {
                    "raw_response": ai_result_2
                }

            logging.info(f"AI result 2: {parsed_result_2}")

            save_supplier_confirmation_extractions(
                parsed_result_2,
               1
            )


        return func.HttpResponse(
            mimetype="application/json",
            status_code=200
        )

    except Exception as ex:

        logging.exception("Email processing failed")

        return func.HttpResponse(
            json.dumps(
                {
                    "success": False,
                    "error": str(ex),
                    "error_type": type(ex).__name__
                }
            ),
            mimetype="application/json",
            status_code=500
        )