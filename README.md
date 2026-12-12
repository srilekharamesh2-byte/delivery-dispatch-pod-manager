# Delivery Dispatch & Proof-of-Delivery Manager

A complete, beginner-friendly college project built with **Python**, **Streamlit**, **SQLite**, **Pandas**, **NumPy**, **Matplotlib**, and **Excel (`openpyxl`)**.

It simulates a real-world last-mile logistics operations portal where dispatchers manage customers, delivery zones, orders, riders, fair workload-based rider assignments, live delivery tracking with Proof-of-Delivery (POD), and analytical Excel reports.

---

## Key Features

1. **Dashboard**
   - Live KPI cards: Total Orders, Delivered Orders, Pending Orders, Failed Orders, Total Riders, Available Riders.
   - Matplotlib charts: Order Status Distribution, Daily Delivery Performance Trend, Orders by Zone, and Rider Workload vs Deliveries.
2. **Customer Management**
   - Add, search, update, and safely delete customers (`customer_id`, `name`, `phone`, `address`, `zone_id`).
   - Import and export customers using Excel (`.xlsx`) with a downloadable template.
3. **Zone Management**
   - Create delivery zones (`zone_id`, `zone_name`, `description`).
   - Assign or reassign customers and orders to delivery zones.
4. **Order Management**
   - Automatically generates unique Order IDs (`ORD-YYYYMMDD-XXXX`).
   - Select customer (auto-fills address & default zone), set order date and expected delivery time, update orders, or delete pending orders.
   - Import and export orders using Excel (`.xlsx`).
5. **Rider Management**
   - Register riders (`rider_id`, `name`, `phone`, `availability`), toggle `Available` / `Unavailable`, and monitor active workload and delivery counts.
6. **Fair Workload-Based Rider Assignment**
   - Automatically selects the fairest `Available` rider based on lowest active workload, lowest lifetime assignments, and oldest last-assigned timestamp.
   - Strictly blocks assigning orders to `Unavailable` riders.
   - Supports single-order auto-assign, batch auto-assign for all pending orders, and manual assignment.
7. **Delivery Tracking & Proof-of-Delivery (POD)**
   - Visual status pipeline: `Assigned` → `Pickup` → `In Transit` → `Delivered` / `Failed`.
   - Records delivery attempt notes, Proof-of-Delivery reference (required for `Delivered`), delivery date/time, and full tracking timeline history.
8. **Reports & Excel Export**
   - Delayed Orders analysis (delivered late + currently overdue), Rider Workload report, Daily Delivery Summary, and Successful vs Failed Deliveries with Matplotlib charts.
   - One-click multi-sheet Excel (`.xlsx`) workbook download plus individual report downloads.

---

## Project Structure

```text
delivery-dispatch-pod-manager/
├── .streamlit/
│   └── config.toml          # Blue & white Streamlit theme configuration
├── app.py                   # Complete Streamlit frontend application
├── database.py              # SQLite schema, CRUD, validation, fair dispatch & analytics
├── requirements.txt         # Python dependencies
├── README.md                # Setup & usage guide
└── delivery_manager.db      # Auto-created SQLite database with sample demo data
```

---

## Database Schema (SQLite)

- **`zones`**: `zone_id` (PK), `zone_name` (UNIQUE), `description`, `created_at`
- **`customers`**: `customer_id` (PK), `name`, `phone` (UNIQUE), `address`, `zone_id` (FK → `zones`), `created_at`
- **`riders`**: `rider_id` (PK), `name`, `phone` (UNIQUE), `availability`, `created_at`
- **`orders`**: `order_id` (PK), `customer_id` (FK → `customers`), `zone_id` (FK → `zones`), `delivery_address`, `order_date`, `expected_delivery_time`, `status`, `created_at`, `updated_at`
- **`delivery_assignments`**: `assignment_id` (PK), `order_id` (FK → `orders`, UNIQUE), `rider_id` (FK → `riders`), `assigned_at`, `pickup_time`, `in_transit_time`, `delivery_status`, `attempt_notes`, `pod_reference`, `delivered_at`, `updated_at`
- **`delivery_tracking_history`**: `history_id` (PK), `order_id` (FK → `orders`), `rider_id` (FK → `riders`), `status`, `notes`, `pod_reference`, `event_time`

---

## How to Install and Run on Windows 11 (Beginner Guide)

### Step 1: Install Python (if you don't already have it)
1. Go to [https://www.python.org/downloads/windows/](https://www.python.org/downloads/windows/) and download the latest **Python 3.11 or 3.12** installer for Windows.
2. Run the installer.
3. **Important:** On the first installer screen, check the box **"Add python.exe to PATH"**, then click **Install Now**.

### Step 2: Open Terminal in the Project Folder
1. Open the project folder in File Explorer:
   `delivery-dispatch-pod-manager`
2. Click the address bar at the top of File Explorer, type `cmd` (or `powershell`), and press **Enter**.

### Step 3: Create a Virtual Environment (Recommended)
Run these two commands one by one:
```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```
*(If PowerShell says script execution is disabled, run `.\venv\Scripts\activate.bat` in Command Prompt `cmd` instead.)*

### Step 4: Install Required Libraries
```powershell
pip install -r requirements.txt
```

### Step 5: Run the Application
```powershell
streamlit run app.py
```
Your default web browser will automatically open the application at `http://localhost:8501`.

> **Note:** On the first run, the app automatically creates `delivery_manager.db` and loads sample demonstration data (zones, customers, riders, and orders across all delivery stages) so you can explore and demonstrate every feature immediately. You can also reset sample data anytime from the sidebar under **Demo Data Controls**.

### Troubleshooting on Windows 11
- **If you see `ImportError: DLL load failed ... An Application Control policy has blocked this file` with `pandas`:** Windows 11 Smart App Control occasionally blocks newly released Python 3.15 `.pyd` wheels. Installing **Python 3.12** from [python.org](https://www.python.org/downloads/windows/) and recreating the `venv` with Python 3.12 resolves this cleanly.
