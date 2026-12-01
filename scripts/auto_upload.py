"""
Daily Azure cost auto-upload for InsightX.

Fetches yesterday's cost data from Azure Cost Management API,
writes it as an Excel file (same format as manual export),
and POSTs it to the InsightX /upload endpoint.

Requirements:
    pip install azure-identity requests openpyxl

Environment variables (put in .env or set in your scheduler):
    AZURE_TENANT_ID       - Azure AD tenant ID
    AZURE_CLIENT_ID       - App registration client ID
    AZURE_CLIENT_SECRET   - App registration client secret
    AZURE_SUBSCRIPTION_ID - Subscription to query
    INSIGHTX_URL          - Base URL of InsightX app, e.g. https://your-app.vercel.app
    INSIGHTX_API_KEY      - (optional) if you add auth later

Usage:
    python scripts/auto_upload.py                  # yesterday
    python scripts/auto_upload.py 2026-11-30       # specific date
"""

import os
import sys
import io
import json
import requests
import openpyxl
from datetime import date, timedelta
from dotenv import load_dotenv

load_dotenv()

TENANT_ID       = os.environ['AZURE_TENANT_ID']
CLIENT_ID       = os.environ['AZURE_CLIENT_ID']
CLIENT_SECRET   = os.environ['AZURE_CLIENT_SECRET']
SUBSCRIPTION_ID = os.environ['AZURE_SUBSCRIPTION_ID']
INSIGHTX_URL    = os.environ['INSIGHTX_URL'].rstrip('/')


def get_access_token() -> str:
    url = f'https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token'
    resp = requests.post(url, data={
        'grant_type':    'client_credentials',
        'client_id':     CLIENT_ID,
        'client_secret': CLIENT_SECRET,
        'scope':         'https://management.azure.com/.default',
    })
    resp.raise_for_status()
    return resp.json()['access_token']


def fetch_costs(token: str, target_date: date) -> list[dict]:
    """Call Azure Cost Management query API for a single day."""
    date_str = target_date.isoformat()
    url = (
        f'https://management.azure.com/subscriptions/{SUBSCRIPTION_ID}'
        f'/providers/Microsoft.CostManagement/query'
        f'?api-version=2023-11-01'
    )
    body = {
        'type': 'Usage',
        'timeframe': 'Custom',
        'timePeriod': {'from': date_str + 'T00:00:00Z', 'to': date_str + 'T23:59:59Z'},
        'dataset': {
            'granularity': 'Daily',
            'aggregation': {
                'totalCost':    {'name': 'Cost',    'function': 'Sum'},
                'totalCostUSD': {'name': 'CostUSD', 'function': 'Sum'},
            },
            'grouping': [
                {'type': 'Dimension', 'name': 'ResourceId'},
                {'type': 'Dimension', 'name': 'ResourceType'},
                {'type': 'Dimension', 'name': 'ResourceGroupName'},
                {'type': 'Dimension', 'name': 'ServiceName'},
                {'type': 'Dimension', 'name': 'Meter'},
            ],
        },
    }
    headers = {'Authorization': f'Bearer {token}', 'Content-Type': 'application/json'}
    resp = requests.post(url, headers=headers, json=body)
    resp.raise_for_status()
    data = resp.json()

    cols = [c['name'] for c in data['properties']['columns']]
    rows = []
    for r in data['properties']['rows']:
        row = dict(zip(cols, r))
        rows.append({
            'UsageDate':         date_str,
            'ResourceId':        row.get('ResourceId', ''),
            'ResourceType':      row.get('ResourceType', ''),
            'ResourceLocation':  '',
            'ResourceGroupName': row.get('ResourceGroupName', ''),
            'ServiceName':       row.get('ServiceName', ''),
            'Meter':             row.get('Meter', ''),
            'CostUSD':           float(row.get('CostUSD', 0) or 0),
            'Cost':              float(row.get('Cost', 0) or 0),
            'Currency':          'INR',
        })
    return rows


def build_excel(rows: list[dict]) -> bytes:
    wb = openpyxl.Workbook()
    # Summary sheet (blank — app only reads Data sheet)
    ws_summary = wb.active
    ws_summary.title = 'Summary'
    # Data sheet
    ws = wb.create_sheet('Data')
    headers = ['UsageDate', 'ResourceId', 'ResourceType', 'ResourceLocation',
               'ResourceGroupName', 'ServiceName', 'Meter', 'CostUSD', 'Cost', 'Currency']
    ws.append(headers)
    for r in rows:
        ws.append([r[h] for h in headers])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def upload_to_insightx(excel_bytes: bytes, target_date: date):
    filename = f'AzureCost_{target_date.isoformat()}.xlsx'
    url = f'{INSIGHTX_URL}/upload'
    resp = requests.post(
        url,
        files={'file': (filename, excel_bytes,
                        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')},
    )
    resp.raise_for_status()
    result = resp.json()
    print(f'Upload response: {json.dumps(result, indent=2)}')

    # If there are unclassified resources, print them so they can be reviewed
    manual = result.get('manual', [])
    if manual:
        print(f'\n⚠  {len(manual)} resource(s) need manual classification.')
        for m in manual[:10]:
            print(f'  - {m.get("resource")} ({m.get("resource_type")})')

    # Auto-commit if everything was classified (no manual items)
    if not manual:
        commit_url = f'{INSIGHTX_URL}/commit'
        cr = requests.post(commit_url, json=result.get('rows', []))
        cr.raise_for_status()
        print('✓ Committed to database automatically.')
    else:
        print('Manual classification required — log in to InsightX to complete.')


def main():
    target_date = date.fromisoformat(sys.argv[1]) if len(sys.argv) > 1 else date.today() - timedelta(days=1)
    print(f'Fetching Azure costs for {target_date} …')

    token = get_access_token()
    rows  = fetch_costs(token, target_date)
    print(f'  {len(rows)} resource rows retrieved.')

    if not rows:
        print('No cost data found for this date — skipping upload.')
        return

    excel_bytes = build_excel(rows)
    print(f'  Excel built ({len(excel_bytes):,} bytes). Uploading …')
    upload_to_insightx(excel_bytes, target_date)


if __name__ == '__main__':
    main()
