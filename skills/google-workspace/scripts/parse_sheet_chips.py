import json
import os
from googleapiclient.discovery import build
from google.oauth2.credentials import Credentials

def get_service():
    creds_path = os.path.expanduser("~/.hermes/credentials/google-workspace-oauth.json")
    with open(creds_path, 'r') as f:
        info = json.load(f)
    creds = Credentials.from_authorized_user_info(info)
    return build('sheets', 'v4', credentials=creds)

def extract_chips(spreadsheet_id, range_name):
    """
    Extracts Drive URIs from cells containing Smart Chips (Rich Links).
    Standard sheets.read misses these; requires includeGridData=True.
    """
    service = get_service()
    result = service.spreadsheets().get(
        spreadsheetId=spreadsheet_id,
        ranges=[range_name],
        includeGridData=True
    ).execute()
    
    sheet = result.get('sheets', [])[0]
    data = sheet.get('data', [])[0]
    row_data = data.get('rowData', [])
    
    output = []
    for row in row_data:
        values = row.get('values', [])
        if not values:
            output.append(None)
            continue
        
        cell = values[0]
        uri = None
        
        # Check chipRuns (modern Smart Chips)
        chip_runs = cell.get('chipRuns', [])
        for run in chip_runs:
            uri = run.get('chip', {}).get('richLinkProperties', {}).get('uri')
            if uri: break
            
        # Fallback to textFormatRuns (standard hyperlinks)
        if not uri:
            text_runs = cell.get('textFormatRuns', [])
            for run in text_runs:
                uri = run.get('format', {}).get('link', {}).get('uri')
                if uri: break
                
        # Final fallback to cell-level hyperlink
        if not uri:
            uri = cell.get('hyperlink')
            
        output.append({
            'value': cell.get('formattedValue'),
            'uri': uri
        })
    return output

if __name__ == "__main__":
    # Example usage
    import sys
    if len(sys.argv) < 3:
        print("Usage: python parse_sheet_chips.py <spreadsheet_id> <range>")
        sys.exit(1)
    print(json.dumps(extract_chips(sys.argv[1], sys.argv[2]), indent=2))
