import zipfile
import io
import base64
import time
import argparse
import getpass
from xml.sax.saxutils import escape

import openpyxl
from lxml import etree
import requests
from requests_pkcs12 import Pkcs12Adapter

ENDPOINT_PROD = "https://sifen.set.gov.py/de/ws/consultas/consulta"
ENDPOINT_TEST = "https://sifen-test.set.gov.py/de/ws/consultas/consulta"

SIFEN_NS = "http://ekuatia.set.gov.py/sifen/xsd"
SOAP_NS  = "http://schemas.xmlsoap.org/soap/envelope/"

MAX_UNCOMPRESSED_BYTES = 10 * 1024 * 1024  # 10 MB


def build_soap(cdc: str) -> bytes:
    envelope = f"""<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope xmlns:soapenv="{SOAP_NS}" xmlns:xsd="{SIFEN_NS}">
  <soapenv:Header/>
  <soapenv:Body>
    <xsd:rConsDteRequest>
      <xsd:dId>{escape(cdc)}</xsd:dId>
    </xsd:rConsDteRequest>
  </soapenv:Body>
</soapenv:Envelope>"""
    return envelope.encode("utf-8")


def parse_de_xml(xml_bytes: bytes) -> dict:
    try:
        root = etree.fromstring(xml_bytes)
    except etree.XMLSyntaxError:
        return {"status": "ERROR_PARSE", "associated_docs": ""}

    ns = {"xsd": SIFEN_NS}

    def find_text(path):
        el = root.find(path, namespaces=ns)
        return el.text.strip() if el is not None and el.text else ""

    status = find_text(".//xsd:dEstDE") or find_text(".//xsd:gEstDE") or find_text(".//xsd:dDescEstDE") or "UNKNOWN"

    docs = []
    for doc in root.findall(".//xsd:gDocAso", namespaces=ns):
        doc_type = doc.findtext("xsd:dTipDocAso", namespaces=ns, default="")
        doc_num  = doc.findtext("xsd:dNroDocAso", namespaces=ns, default="")
        doc_cdc  = doc.findtext("xsd:dCdcXml",    namespaces=ns, default="")
        docs.append(f"{doc_type} {doc_num} ({doc_cdc})".strip())

    return {
        "status": status,
        "associated_docs": " | ".join(docs) if docs else "None",
    }


def safe_unzip(zip_data: bytes) -> bytes:
    with zipfile.ZipFile(io.BytesIO(zip_data)) as zf:
        info = zf.infolist()
        if not info:
            raise ValueError("Empty ZIP file")
        total_size = sum(entry.file_size for entry in info)
        if total_size > MAX_UNCOMPRESSED_BYTES:
            raise ValueError(f"ZIP expands to {total_size} bytes, exceeds limit of {MAX_UNCOMPRESSED_BYTES}")
        return zf.read(info[0].filename)


def query_cdc(cdc: str, endpoint: str, p12_path: str, p12_password: str) -> dict:
    session = requests.Session()
    session.mount("https://", Pkcs12Adapter(pkcs12_filename=p12_path, pkcs12_password=p12_password))

    try:
        resp = session.post(
            endpoint,
            data=build_soap(cdc),
            headers={"Content-Type": "text/xml; charset=utf-8"},
            timeout=30,
            verify=True,
        )
        resp.raise_for_status()
    except requests.RequestException as e:
        return {"status": f"HTTP_ERROR: {e}", "associated_docs": ""}

    try:
        soap_root = etree.fromstring(resp.content)
    except etree.XMLSyntaxError:
        return {"status": "SOAP_PARSE_ERROR", "associated_docs": ""}

    body = soap_root.find(f"{{{SOAP_NS}}}Body")
    if body is None:
        return {"status": "NO_BODY", "associated_docs": ""}

    zip_el = body.find(f".//{{{SIFEN_NS}}}rConsDte")
    if zip_el is not None and zip_el.text:
        try:
            zip_data = base64.b64decode(zip_el.text)
            xml_bytes = safe_unzip(zip_data)
        except (ValueError, zipfile.BadZipFile) as e:
            return {"status": f"ZIP_ERROR: {e}", "associated_docs": ""}
        return parse_de_xml(xml_bytes)

    msg_el = body.find(f".//{{{SIFEN_NS}}}dMsgRes")
    msg = msg_el.text.strip() if msg_el is not None and msg_el.text else "NO_RESPONSE"
    return {"status": msg, "associated_docs": ""}


def process_excel(excel_path: str, p12_path: str, p12_password: str, environment: str, delay: float):
    endpoint = ENDPOINT_TEST if environment == "test" else ENDPOINT_PROD

    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    ws["B1"] = "Status"
    ws["C1"] = "Associated Documents"

    cdcs = [str(ws.cell(row=i, column=1).value).strip()
            for i in range(2, ws.max_row + 1)
            if ws.cell(row=i, column=1).value]

    print(f"CDCs to query: {len(cdcs)}")
    print(f"Environment: {environment} -> {endpoint}\n")

    for i, cdc in enumerate(cdcs, start=2):
        # Skip already processed rows
        if ws.cell(row=i, column=2).value:
            print(f"[{i-1}/{len(cdcs)}] {cdc[:20]}... skipped (already processed)")
            continue

        print(f"[{i-1}/{len(cdcs)}] {cdc[:20]}...", end=" ")
        result = query_cdc(cdc, endpoint, p12_path, p12_password)
        ws.cell(row=i, column=2).value = result["status"]
        ws.cell(row=i, column=3).value = result["associated_docs"]
        print(f"-> {result['status']}")

        if i % 50 == 0:
            wb.save(excel_path)
            print(f"  [Partial save at row {i}]")

        time.sleep(delay)

    wb.save(excel_path)
    print(f"\nDone. Results saved to {excel_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Bulk CDC query against SIFEN (SET Paraguay)")
    parser.add_argument("excel", help="Path to Excel file with CDCs in column A")
    parser.add_argument("p12",   help="Path to .p12 certificate")
    parser.add_argument("--environment", choices=["production", "test"], default="production")
    parser.add_argument("--delay", type=float, default=0.5,
                        help="Seconds between requests (default: 0.5)")
    args = parser.parse_args()

    password = getpass.getpass("Certificate password: ")
    process_excel(args.excel, args.p12, password, args.environment, args.delay)
