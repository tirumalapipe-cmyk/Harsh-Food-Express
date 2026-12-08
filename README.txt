HARSH FOOD EXPRESS - UPDATED APPLICATION

Files:
- app.py: replacement Flask application
- requirements.txt: Python dependencies
- schema.sql: migration notes only; do not run manually

Deployment:
1. Back up your Supabase database.
2. Replace the existing GitHub app.py with this updated app.py.
3. Replace requirements.txt with the supplied requirements.txt.
4. Keep your existing Render environment variables:
   SECRET_KEY, ADMIN_USERNAME, ADMIN_PASSWORD, DATABASE_URL
5. Commit and push to GitHub; allow Render to deploy.

Features:
- Admin can create/manage client logins, edit company names/usernames and reset passwords.
- Each company has one login and selects its sub-unit for each order.
- Admin can add, edit, activate, deactivate and delete sub-units. A sub-unit with existing orders cannot be permanently deleted; deactivate it to preserve history.
- Admin can add, edit, activate, deactivate and delete custom items for an individual client. A custom item with existing order quantities cannot be permanently deleted; deactivate it to preserve report history.
- Admin can set Non-Veg availability weekdays separately for each client.
- The Non-Veg quantity field appears for the client only on configured weekdays.
- The server validates the weekday; clients cannot submit Non-Veg on an unapproved day.
- Individual Client Report lets Admin select one client (or all clients) and a date range.
- Clients can view/download only their own report.
- Individual Excel reports include Breakfast, Lunch, Dinner, Supper, Non-Veg,
  each custom item as a separate column using its configured item name, company,
  sub-unit, date and remarks.
- Daily consolidated dashboard and Excel export include Non-Veg and custom item totals.
- Remember Me supports sessions up to 30 days.
- Client passwords can only be reset by Admin.

After deployment:
1. Login as Admin.
2. Open Add / Manage Clients.
3. Choose Sub-units / Custom Items for a client.
4. Select the weekdays under Non-Veg Availability and click Save Non-Veg Days.
5. Use Individual Client Reports from the Admin dashboard to select a client and date range.

Database:
- The app creates new tables automatically.
- On PostgreSQL it adds missing sub_unit_id, non_veg_days and non_veg_qty columns.
- Existing records are retained. Do not delete/recreate Supabase tables.
- Test with one client and a test date after deployment.
