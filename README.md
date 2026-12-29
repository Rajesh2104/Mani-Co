# SheetVault — Multi-User Excel Sheet Manager & Version Control

A collaborative web application for managing Excel spreadsheets (`.xlsx` / `.csv`) with **multi-user ID & password authentication**, **per-cell edit timestamps**, **visual edit highlighting**, and **complete immutable version history** accessible at any time.

## Features

- **Multi-User ID & Password Login**
  - Secure `scrypt` password hashing and HTTP-only session cookies stored in SQLite (`node:sqlite`).
  - Role-based access control: `admin` (manage users, delete workbooks, edit), `editor` (upload, edit, save/restore versions), `viewer` (read-only access & export).
  - Admin **User Management** dialog to create new User IDs & passwords, assign roles, reset passwords, or disable accounts.
- **Excel Management & Formula Support**
  - Upload existing `.xlsx` or `.csv` files (multi-sheet workbooks preserved) or create new spreadsheets from templates.
  - Interactive grid with keyboard navigation, column resizing, row/column insert & delete, multi-cell copy/paste from Excel, sheet tabs, and live formula evaluation (`SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `IF`, `ROUND`, `ABS`, `CONCAT`, arithmetic).
- **Edit Timestamps & Visual Change Highlighting**
  - Records exact edit timestamps (`editedAt`), author (`editedBy`), and old → new values for every cell edit.
  - Highlights **Modified** (amber), **Added** (emerald), **Deleted/Cleared** (rose with previous value hint), and **Unsaved Draft** (sky blue) cells right inside the grid, with hover tooltips and a jump-to-cell Audit Log.
- **Anytime Version Access, Comparison & Restore**
  - Every save creates an immutable version (`v1`, `v2`, `v3`, …).
  - View any historical version at any time, compare any two versions (`v1` vs `v4`, etc.), inspect a cell's full cross-version timeline, non-destructively restore older versions, and export any version to `.xlsx` (either **Clean** or **Highlighted with Excel fills & cell notes**).

## Default Demo Accounts

| User ID | Password | Role | Name |
| --- | --- | --- | --- |
| `admin` | `admin123` | Admin | System Admin |
| `user1` | `pass123` | Editor | Priya Sharma |
| `user2` | `pass123` | Editor | Rahul Verma |
| `viewer` | `pass123` | Viewer | Audit Viewer |

## Running Locally

```powershell
npm.cmd install
npm.cmd run build
npm.cmd start
```

Then open **http://localhost:3000** in your browser.

For development with Vite hot-reload:
- Terminal 1: `npm.cmd run dev:server`
- Terminal 2: `npm.cmd run dev:client` (opens on `http://localhost:5173`)

## Running Tests

```powershell
npm.cmd test
```
