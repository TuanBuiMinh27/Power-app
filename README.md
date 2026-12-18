# Plant 2 - PDCA Board

A responsive PDCA dashboard based on the `ISCE 2026_Plant 2 PDCA BOARD.xlsx` workbook.

## Features

- Dashboard with Master Plan, progress, and open action KPIs
- Hierarchical Master Plan with main targets, linked sub-targets, dates, status, and PIC
- 90-day weekly plan/actual tracker for sub-targets, filterable by pillar, year, month, and ISO week
- Monthly scorecard view by pillar
- Gap Analysis and Action Plan cards
- Home portal with URC Microsoft 365 sign-in and navigation to Pillar Team, Plant Needs, and Our Vision
- Editable SharePoint-backed Pillar Team, Plant Needs, and Vision content
- Shared SharePoint persistence for Master Plan, Action Plan, KPI, and Monthly Scorecard
- Responsive desktop and mobile layout
- Uses the signed-in Microsoft 365 identity provided by the Power Apps host; access is controlled by sharing the app with authorized users

The app uses Microsoft 365 identity from the Power Apps host. All application data is stored in SharePoint.

SharePoint lists are on `https://urcivn.sharepoint.com/sites/PLANT2PORTAL`:

- `P2_MasterTasks`
- `P2_ActionItems`
- `P2_Scorecard` — `PlantNeedId`, `Year`, `Month`, `Strategy`, `KPIName`, `Target`, `Value`, `Unit`
- `P2_ScoreRows`
- `P2_PillarTeams` — `Pillar`, `Name`, `BusinessLeadership`, `Responsibilities`, `DesiredLevel`, `QualificationStatus`
- `P2_PlantNeeds` — `Year`, `Strategy`, `IscTarget`, `Sl1Target`
- `P2_Vision` — `Text`, `SortOrder`

App users need permission to read, add, edit, and delete items in these lists. Code Apps still require the appropriate Power Apps use rights; moving records to SharePoint does not by itself change the app's licensing requirements.

## Run locally

```bash
npm install
npm run dev
```

Open the URL printed by Vite (normally `http://localhost:5173`).

## Production build

```bash
npm run build
npm run preview
```

The deployable static build is generated in `dist/`.
