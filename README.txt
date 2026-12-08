HARSH FOOD EXPRESS - UPDATED APPLICATION

Files:
- app.py: replacement Flask application
- schema.sql: database migration notes
- requirements.txt: Python dependencies

Deployment:
1. Back up the Supabase database before changing the running app.
2. Replace the existing GitHub app.py with this app.py.
3. Replace requirements.txt with the supplied requirements.txt (or merge dependencies).
4. Keep your existing Render environment variables:
   SECRET_KEY
   ADMIN_USERNAME
   ADMIN_PASSWORD
   DATABASE_URL
5. Commit and push to GitHub; allow Render to deploy.

Database:
- The app creates new tables automatically.
- For PostgreSQL, it adds daily_order.sub_unit_id if missing and drops the old
  uq_client_order_date constraint so multiple sub-units can order on the same date.
- Existing client and order rows are retained.
- Do not manually delete or recreate your Supabase tables.

After deployment:
1. Login as Admin.
2. Open Manage Clients.
3. Edit / Reset Password lets Admin change an existing company name, username,
   and optionally reset its password (leave password blank to keep it).
4. Sub-units / Custom Items lets Admin add sub-units and custom items for that client.
5. The company uses one login and selects a sub-unit when placing each order.

Remember Me:
- Checked: session cookie lasts up to 30 days.
- Unchecked: session cookie ends when the browser session ends.

Client passwords:
- Clients cannot change their passwords.
- Only Admin can reset client passwords.

Important:
- Test first after deployment with one existing client and a test date.
- Existing historical orders will display with sub-unit as "-".
