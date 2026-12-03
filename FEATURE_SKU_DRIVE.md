# SKU to PDF (Drive) Feature Documentation

## Overview

The **SKU to PDF (Drive)** feature is a browser-compatible SKU automation tool that allows users to:
1. Upload and parse order files (Amazon, Meesho, Flipkart)
2. Sync SKUs to Google Sheets
3. Fetch PDFs from Google Drive based on non-stock SKUs
4. Manage and preview PDF thumbnails interactively
5. Download merged PDFs, print, or export to Google Drive

This feature complements the existing "SKU To New3 Automation" (Electron-only) tab and works entirely in the browser without requiring desktop app features.

## Key Features

### 1. Order File Upload & Parsing
- **Supported formats**: `.xlsx`, `.xls`, `.csv`, `.txt`
- **Platform detection**: Automatically detects file type based on filename patterns:
  - **Meesho**: Files containing `orders_` and a date pattern (e.g., `orders_2024-01-15.xlsx`)
  - **Flipkart**: Files containing `order-csv`
  - **Amazon**: Text files with 10+ digit filenames (e.g., `1234567890.txt`)
- **SKU extraction**: Searches for SKU columns using case-insensitive matching:
  - `sku`, `product id`, `item code`, `seller sku`, `order item sku`
- **Meesho filtering**: Filters rows where "Reason for Credit Entry" is `PENDING` or `HOLD`
- **Combining logic**: Combines SKUs in order: Meesho → Flipkart → Amazon

### 2. Google Sheets Integration
- **Write to ORDERS sheet**: Clears `ORDERS!A2:A` and writes combined SKUs
- **Fetch from STOCK ANALYSIS**: Reads `STOCK ANALYSIS!C:D` pivot table after waiting for recalculation
- **Filtering**: Automatically filters out:
  - Blank SKU rows
  - "Grand Total" row
  - Non-positive quantities (≤ 0)
- **Load from Sheet Only**: Option to fetch current STOCK ANALYSIS data without uploading new files

### 3. Google Drive PDF Management
- **Default test folder ID**: `1LcyWvc48OMt1AdNXNsNiQ_O9yjD1DdGU` (configurable and persisted in localStorage)
- **Recursive search**: Searches PDFs in the folder and all subfolders
- **SKU matching**: Matches SKUs to PDF filenames (case-insensitive, whitespace normalized, strips `jb-` prefix)
- **Quantity expansion**: Expands matched SKUs into `<sku>_1.pdf`, `<sku>_2.pdf`, ..., `<sku>_N.pdf`
- **Missing SKU reporting**: Prominently displays SKUs not found in the Drive folder

### 4. Interactive PDF Thumbnails
- **Front-page rendering**: Uses PDF.js to render visible thumbnails of the first page
- **In-memory caching**: Each unique PDF is downloaded and cached once (e.g., 43 copies of `jb-hr40` download once)
- **Two view modes**:
  - **Expanded view**: Shows every PDF copy individually with actions (delete, duplicate)
  - **Grouped view**: Groups by SKU with quantity controls (+/− buttons)
- **Interactive controls**:
  - Delete individual copies
  - Duplicate copies
  - Adjust quantity
  - Reorder (future enhancement)
  - Manual add from Drive folder (future enhancement)

### 5. Actions
- **Download Merged PDF**: Uses pdf-lib to merge all PDFs into a single file
- **Download ZIP**: Download individual PDFs as a ZIP archive (coming soon)
- **Print**: Print the entire queue (coming soon)
- **Export to Drive**: Copy expanded PDFs to a configurable Google Drive output folder with naming `<sku>_<index>.pdf`
  - Trashes existing files in the output folder before copying (never permanent delete)

## Apps Script Backend

### New Endpoints

#### `writeOrdersAndGetStockAnalysis`
- **Action**: Writes SKUs to ORDERS sheet and returns non-stock SKUs from STOCK ANALYSIS
- **Parameters**:
  - `skus` (array): SKUs to write to ORDERS!A2:A
  - `waitTimeSeconds` (number, optional): Wait time for pivot recalculation (default: 3)
- **Response**:
  ```json
  {
    "success": true,
    "message": "Orders written and stock analysis retrieved",
    "skusWritten": 150,
    "nonStockSkus": [
      { "sku": "jb-hr40", "quantity": 43 },
      { "sku": "jb-hr41", "quantity": 2 }
    ]
  }
  ```

#### `listDriveTestPdfs`
- **Action**: Lists all PDF files in a Google Drive folder (recursively)
- **Parameters**:
  - `folderId` (string): Google Drive folder ID (default: `1LcyWvc48OMt1AdNXNsNiQ_O9yjD1DdGU`)
- **Response**:
  ```json
  {
    "success": true,
    "message": "PDFs listed successfully",
    "files": [
      {
        "id": "1ABC...",
        "name": "jb-hr40.pdf",
        "skuKey": "jb-hr40",
        "size": 125000,
        "mimeType": "application/pdf",
        "webViewLink": "https://drive.google.com/..."
      }
    ],
    "count": 50
  }
  ```

#### `getDrivePdfBase64`
- **Action**: Fetches a PDF from Google Drive and returns it as base64
- **Parameters**:
  - `fileId` (string): Google Drive file ID
- **Response**:
  ```json
  {
    "success": true,
    "message": "PDF fetched successfully",
    "base64": "JVBERi0xLjQKJeLj...",
    "fileName": "jb-hr40.pdf",
    "size": 125000
  }
  ```
- **Size guard**: Rejects files larger than 10MB

#### `syncDriveOutputFolder` (optional)
- **Action**: Copies expanded PDFs to a Drive output folder
- **Parameters**:
  - `outputFolderId` (string): Google Drive output folder ID
  - `expandedPdfs` (array): Array of `{ sku, copyIndex, sourceFileId }`
- **Response**:
  ```json
  {
    "success": true,
    "message": "Output folder synced successfully",
    "trashedCount": 50,
    "copiedCount": 100
  }
  ```

## Deployment Notes

### Apps Script Setup
1. Open `google-apps-script.js` in this repository
2. Copy the entire contents
3. Open your Google Apps Script editor (Extensions → Apps Script in your Google Sheet)
4. **Replace** the existing code with the new code (preserves all existing functionality)
5. Save the script
6. Deploy as Web App:
   - Click **Deploy → New deployment**
   - Select "Web app" type
   - Set "Execute as" to **"Me"**
   - Set "Who has access" to **"Anyone"**
   - Click **Deploy**
7. **Authorize permissions** when prompted (the script needs DriveApp access for the new features)
8. Copy the Web App URL and save it in the website's Google Sheets configuration

### Existing Functionality Preserved
- ✅ All existing endpoints unchanged (`deductStock`, `savePriorityLabels`, etc.)
- ✅ All existing triggers and automation preserved
- ✅ Exact SKU match logic untouched
- ✅ Daily Parchi blank-rows fix maintained
- ✅ Last 30 days data dates + 30-day prune working
- ✅ FBF Order processing intact

### New Permissions Required
- **DriveApp**: Required to list and fetch PDFs from Google Drive
- **SpreadsheetApp**: Already granted (no change)

## Testing

### Run Tests
```bash
npm test                 # Run all tests
npm run test:stock-match # Run existing stock match tests
npm run test:sku-drive   # Run new SKU Drive parser tests
```

### Test Coverage
- File type identification (Meesho, Flipkart, Amazon)
- SKU column detection (case-insensitive)
- Meesho filtering logic
- STOCK ANALYSIS parsing and filtering
- SKU normalization and matching

## Browser Compatibility

This feature works in all modern browsers:
- ✅ Chrome/Edge (recommended)
- ✅ Firefox
- ✅ Safari
- ✅ Mobile browsers

**Libraries used:**
- **PDF.js** (3.11.174): PDF rendering and thumbnail generation
- **pdf-lib** (1.17.1): PDF merging and manipulation
- **xlsx** (0.18.5): Excel/CSV file parsing

## Differences from Electron-only SKU Automation

| Feature | SKU To New3 (Electron) | SKU to PDF (Drive) (Browser) |
|---------|------------------------|------------------------------|
| Platform | Windows desktop only | Any browser |
| File access | Local filesystem | Upload from browser |
| PDF source | Local folder | Google Drive |
| Configuration | Stored locally (password-protected) | Stored in localStorage |
| Service account | Local JSON key | Not required |
| Output | Local folder | Drive folder (optional) |
| Preview | None | Interactive thumbnails |

## Future Enhancements

- 📋 ZIP download of individual PDFs
- 🖨️ Direct printing from browser
- 🔄 Reorder PDF cards
- ➕ Manually add PDFs from Drive folder
- 🔍 Preview full PDF (not just first page)
- 🔄 Rotate/remove pages in PDF viewer
- 🗑️ Trash files from Drive output folder (management UI)

## Troubleshooting

### "ORDERS sheet not found"
- Ensure your Google Sheet has a tab named exactly "ORDERS"

### "STOCK ANALYSIS sheet not found"
- Ensure your Google Sheet has a tab named exactly "STOCK ANALYSIS"
- Verify that it has a pivot table in columns C and D

### "No SKU column found"
- Check that your order files have at least one of the supported SKU column names
- Column names are matched case-insensitively

### "Failed to list Drive PDFs"
- Verify the Drive folder ID is correct
- Ensure the Apps Script has been authorized with DriveApp permissions
- Check that the folder is accessible to the service account or user

### PDFs not matching SKUs
- SKU matching is case-insensitive and whitespace-normalized
- The `jb-` prefix is stripped during matching
- Ensure PDF filenames match the SKU pattern (e.g., `jb-hr40.pdf` matches SKU `jb-hr40` or `HR40`)

## Support

For issues or questions:
1. Check the console for error messages (F12 → Console)
2. Verify Google Sheets configuration
3. Test with a small sample of files first
4. Review the Apps Script execution logs (Apps Script editor → Executions)
