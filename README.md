# Yitran Inventory Management System

<div align="center">

**A professional, browser-based inventory and installation dashboard for Yitran NIC, DCU, and SEAL hardware.**

[Live Demo](https://trek2terminal.github.io/Yitran-inventory-dashboard/)

[Overview](#overview) · [Features](#key-features) · [Technology Stack](#technology-stack) · [Getting Started](#getting-started) · [Workbook Format](#excel-workbook-format) · [How It Works](#application-workflow) · [Problem and Solution](#problem-and-solution)

</div>

---

## Overview

The Yitran Inventory Management System converts an inventory Excel workbook into a clear, management-ready dashboard for tracking:

- **NIC** — Network Interface Cards
- **DCU** — Data Concentrator Units
- **SEAL** — Polycarbonate meter seals

The application analyzes received, installed/deployed, and available quantities independently for every stock lot. It provides operational summaries, visual analytics, stock alerts, filtering, sorting, CSV export, PDF reporting, and responsive light/dark themes.

The project is implemented as one self-contained `index.html` file. Workbooks are processed locally in the user's browser and are not uploaded to an application server.

---

## Key Features

### Operations and Inventory Management

- Dedicated summaries for NIC, DCU, and SEAL inventory
- Aggregated received, installed, and available quantities
- Stock utilization and remaining-stock percentages
- Planning buffers calculated at 10% of total received quantities
- Restock-health indicators and replenishment alerts
- Stock-lot, status, and text search filters
- Sortable inventory tables
- Configurable pagination with 10, 25, 50, or all rows
- Data-quality warnings for duplicate lots, invalid values, negative quantities, and utilization exceeding receipt

### Interactive Analytics

- Received versus installed versus available grouped charts
- Installation-progress charts
- Available-stock charts
- Doughnut charts for utilization and stock balance
- Bar and doughnut views for operations summary
- Automatic chart resizing based on the number of stock lots
- Animated chart transitions with reduced-motion support
- Theme-aware chart colors

### Reporting

- Export filtered NIC, DCU, or SEAL details to CSV
- Generate a management PDF for the selected material
- Export the current inventory view as a PDF
- Include inventory totals, charts, and report metadata
- Generate reports entirely in the browser

### User Experience

- Drag-and-drop and file-browser Excel upload
- Guided onboarding for first-time use
- Refresh confirmation before replacing dashboard data
- Loading and processing progress indicators
- Success, warning, and error notifications
- Responsive desktop, tablet, and mobile layouts
- Persistent light/dark theme selection
- Accessible labels and keyboard file-upload support
- Graceful chart fallback when Chart.js cannot load

---

## Technology Stack

| Area | Technology | Purpose |
|---|---|---|
| Structure | HTML5 | Application markup and semantic dashboard sections |
| Styling | CSS3 | Responsive layout, themes, animations, components, and print/export presentation |
| Application Logic | Vanilla JavaScript (ES6+) | Workbook parsing, calculations, filtering, navigation, and rendering |
| Excel Import | SheetJS / XLSX 0.18.5 | Reads `.xlsx` and `.xls` files in the browser |
| Charts | Chart.js 4.4.4 | Bar, grouped-bar, and doughnut visualizations |
| PDF Export | jsPDF 2.5.1 | Generates downloadable management reports |
| PDF/DOM Support | html2canvas 1.4.1 | Available export support for browser rendering |
| Typography | Google Fonts: DM Sans and Space Grotesk | Dashboard text and display typography |
| Icons | Inline SVG | Lightweight, theme-independent interface icons |
| Storage | Browser `localStorage` | Persists the selected light/dark theme |

### Libraries and CDN Requirements

The application loads external libraries from CDNs:

- [SheetJS CDN](https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js)
- [Chart.js CDN](https://cdn.jsdelivr.net/npm/chart.js@4.4.4/dist/chart.umd.min.js)
- [html2canvas CDN](https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js)
- [jsPDF CDN](https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js)
- [Google Fonts](https://fonts.googleapis.com)

An internet connection is required for first-time CDN and font loading. Workbook processing itself does not require a backend or database.

---

## Project Structure

```text
Yitran-inventory-dashboard/
├── index.html          # Complete application: markup, styles, and JavaScript
├── assets/
│   ├── dcu.png         # DCU product illustration
│   ├── nic.png         # NIC product illustration
│   └── seal.png        # Meter-seal product illustration
└── README.md           # Project documentation
```

This is a single-file application. There is no build system, package manifest, server framework, database, or compilation step.

---

## Getting Started

### Prerequisites

- A modern browser:
  - Google Chrome
  - Microsoft Edge
  - Mozilla Firefox
  - Safari
- Internet access for CDN-hosted libraries and fonts
- An Excel workbook using the required Yitran inventory layout

### Run Locally

#### Option 1: Open the file directly

1. Download or clone the repository.
2. Open `index.html` in a browser.
3. Select or drag an inventory workbook into the upload area.

> Opening through a local server is recommended for the most reliable browser behavior.

#### Option 2: Serve with Python

From the project directory:

```powershell
py -m http.server 8000
```

Open:

```text
http://localhost:8000
```

#### Option 3: Serve with Node.js

If Node.js is installed:

```powershell
npx serve .
```

Open the local URL printed in the terminal.

#### Option 4: VS Code Live Server

1. Open the project folder in VS Code.
2. Install a Live Server extension.
3. Right-click `index.html`.
4. Select **Open with Live Server**.

### Deploy

Because the project is fully static, it can be hosted on:

- GitHub Pages
- Netlify
- Vercel
- Azure Static Web Apps
- IIS or Apache
- Any static web server

Deploy the project root while preserving the `assets` directory and `index.html` location.

---

## Excel Workbook Format

### File Requirements

| Requirement | Accepted Value |
|---|---|
| File types | `.xlsx`, `.xls` |
| Maximum file size | 25 MB |
| Required worksheet | `Inventory Summary` |
| Required inventory sections | NIC, DCU, and SEAL |

The worksheet name is matched without regard to case.

### Required Section Layout

The parser uses fixed column ranges:

| Inventory Item | Stock Name Column | Received Column | Utilized Column | Remaining Column |
|---|---:|---:|---:|---:|
| NIC | A | B | C | D |
| DCU | F | G | H | I |
| SEAL | K | L | M | N |

The row containing the section headers must use these normalized headers:

```text
Stock
Received
Utilized
Remaining
```

Header matching ignores capitalization, underscores, hyphens, periods, spaces, and selected punctuation.

### Example Layout

```text
A: Stock        | B: Received | C: Utilized | D: Remaining
NIC Lot 01      | 500         | 320         | 180
NIC Lot 02      | 300         | 300         | 0

F: Stock        | G: Received | H: Utilized | I: Remaining
DCU Lot 01      | 400         | 250         | 150

K: Stock        | L: Received | M: Utilized | N: Remaining
SEAL Lot 01     | 1000        | 420         | 580
```

Only numeric values are accepted for Received and Utilized. Values may contain decimal points or commas as thousands separators.

The Remaining value in the workbook is recalculated by the application:

```text
Remaining = Received - Utilized
```

The application uses received and utilized values as the source of truth, rather than relying on a pre-calculated remaining column.

---

## Calculation Rules

### Inventory Totals

For a material or a filtered set of rows:

```text
Total received = Sum of received quantities
Total utilized = Sum of utilized quantities
Available stock = Total received - Total utilized
```

### Utilization Percentage

```text
Utilization % = (Utilized / Received) × 100
```

If Received equals zero, utilization is reported as zero to prevent division by zero.

### Remaining Percentage

```text
Remaining % = (Remaining / Received) × 100
```

### Planning Buffer

The planning buffer is calculated as 10% of the total received quantity, rounded to the nearest whole unit:

```text
Planning buffer = Round(Total received × 0.10)
Minimum planning buffer = 1 unit
```

### Stock Status

| Condition | Status |
|---|---|
| Received and utilized both equal zero | No stock available |
| Remaining is zero or less | Installation complete |
| Remaining percentage is greater than 50% | Installation pending |
| Remaining percentage is greater than 20%, but no more than 50% | Installation in progress |
| Remaining percentage is 20% or less | Replenishment due |

An inventory row is also marked as a data issue if it has:

- Utilized greater than Received
- A negative Received quantity
- A negative Utilized quantity
- An invalid Received or Utilized value

---

## Application Workflow

```mermaid
flowchart TD
    A[Upload XLSX or XLS file] --> B[Validate file type and size]
    B --> C[Read Inventory Summary worksheet]
    C --> D[Parse NIC, DCU, and SEAL sections]
    D --> E[Validate quantities and stock names]
    E --> F[Calculate totals and stock status]
    F --> G[Render summaries and charts]
    G --> H[Filter, sort, search, or export]
```

### Processing Model

1. The selected file is checked for a supported extension and 25 MB size limit.
2. The workbook is loaded in memory using XLSX.
3. The `Inventory Summary` worksheet is converted to a row-and-column array.
4. NIC, DCU, and SEAL sections are parsed from their fixed column ranges.
5. Numeric values and stock names are normalized.
6. Stock totals, status values, percentages, and data-quality issues are calculated.
7. The dashboard, charts, alerts, table, and operations view are rendered.
8. CSV and PDF exports are generated locally from the active data.

---

## Dashboard Views

### Operations Summary

The operations view presents:

- Hardware inventory cards
- Total allocated, installed/deployed, and available stock
- Planning buffers and restock status
- Inventory-versus-deployment bars
- Stock availability views
- Deployment-rate views
- Latest movement-style summaries
- Available inventory summaries

### Detailed View

The detailed view provides:

- NIC, DCU, and SEAL overview cards
- Material-specific tabs
- Received, installed, available, and utilization KPIs
- Stock-lot, status, and search filters
- Sorting and pagination
- Stock attention alerts
- Management insights
- Detailed stock tables
- CSV and PDF export controls

---

## Problem and Solution

### Problems Addressed

| Challenge | Solution |
|---|---|
| Inventory data was dispersed across a manual Excel workflow | Consolidates relevant data into a common visual dashboard |
| Received, deployed, and remaining quantities were difficult to compare quickly | Calculates and presents all three values consistently |
| Replenishment risks were easy to overlook | Generates low-stock, complete-stock, and restock alerts |
| It was difficult to review NIC, DCU, and SEAL inventory independently | Provides separate material summaries and filters |
| Reports had to be prepared manually | Supports local CSV and PDF exports |
| Sensitive inventory data could require server infrastructure | Keeps workbook processing entirely inside the browser |
| Standard spreadsheet views are not optimized for management decisions | Adds KPIs, charts, status signals, and management insights |
| Dashboard access required a software installation | Runs directly as a static web application |
| Workbook errors could produce silent incorrect totals | Detects invalid, negative, duplicate, and inconsistent entries |

### Privacy and Data Handling

- The workbook is not uploaded to a server.
- Parsed inventory data exists only in the active browser session.
- Data is cleared when the dashboard is cleared or the page is refreshed.
- Only the selected theme preference is saved in `localStorage`.
- No inventory-specific data is intentionally stored in browser storage.

---

## Error Handling

The application validates:

- Workbook availability
- Required worksheet name
- Required section headers
- File extension
- Maximum file size
- Numeric input values
- Duplicate stock lots
- Negative quantities
- Utilized quantities exceeding received quantities
- Missing or empty inventory rows
- Missing chart or PDF libraries

Users receive:

- Upload and loading progress
- A clear success notification after processing
- Workbook-structure error messages
- Row-level data-quality warnings
- Visible chart fallbacks
- PDF and CSV export notifications

---

## Browser Compatibility

Tested or designed for current evergreen browsers with support for:

- CSS Grid and Flexbox
- CSS custom properties
- `localStorage`
- `FileReader`
- `Blob` and `URL.createObjectURL`
- Canvas
- ECMAScript 6+

Internet access is needed for CDN assets. If hosted on an intranet, the CDN URLs and Google Fonts can be replaced or vendored into the project.

---

## Troubleshooting

### Required sheet was not found

Confirm that the workbook contains a sheet named `Inventory Summary`.

### NIC, DCU, or SEAL headers could not be found

Confirm the header names are in the expected column groups:

```text
NIC:  A:D
DCU:  F:I
SEAL: K:N
```

### No valid stock records were found

Check that:

- Stock names are populated
- Received or utilized values are present
- Placeholder values such as `Add New Stock Here`, `-`, or `N/A` are not used as real inventory names
- Numeric values do not contain unsupported characters

### Charts do not load

Check the internet connection or CDN availability. Reload the page after restoring network access.

### PDF export is unavailable

Confirm that jsPDF loaded successfully and wait for charts to finish rendering before exporting.

### File exceeds 25 MB

Remove unnecessary formatting or sheets and reduce the workbook to the required inventory data.

### Workbook is not opening after deployment

Verify that the worksheet name and column layout match the parser contract and that browser scripts are allowed by the hosting environment.

---

## Development

The application is self-contained in `index.html`.

The JavaScript exposes a small local test hook:

```javascript
window.YitranDashboard
```

Available helpers include:

- `state`
- `parseWorkbook`
- `getStatus`
- `summarize`
- `filteredRows`
- `setTab`
- `renderAll`
- `downloadPdf`

These hooks are intended for local testing and do not alter normal application behavior.

To debug:

1. Open browser developer tools.
2. Open the **Console** tab.
3. Upload or reload a workbook.
4. Review parsing, runtime, and promise errors.

---

## Roadmap

Potential future enhancements include:

- Persistent inventory storage in a database
- User authentication and role-based access
- Multi-workbook comparison
- Historical inventory snapshots
- Scheduled workbook imports
- Server-side audit logging
- REST or GraphQL API integration
- Automated unit and browser tests
- Offline asset bundling
- Configurable column mappings
- Multi-location inventory support
- Exportable Excel reports

---

## Security Considerations

- Keep inventory workbooks private and avoid public hosting of sensitive files.
- Use HTTPS in production.
- Add server-side authentication when deployed in a restricted organizational environment.
- Validate uploaded files again if server-side processing is introduced.
- Vendor CDN dependencies if external network access is restricted or supply-chain control is required.

---

## Contributing

1. Fork the repository.
2. Create a focused feature or fix branch.
3. Update `index.html` and this README when behavior changes.
4. Test workbook imports, filtering, exports, themes, and responsive layouts.
5. Submit a pull request with:
   - A clear summary
   - Testing evidence
   - Browser details
   - Screenshots for UI changes

---

## License

No license file is currently included in this repository. Review the repository owner or organization before using, modifying, distributing, or commercializing this project.

---

## Repository

**GitHub:** [trek2terminal/Yitran-inventory-dashboard](https://github.com/trek2terminal/Yitran-inventory-dashboard)
