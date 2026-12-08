# Harsh Food Express – Quantity Order Management

## Features
- No food-item menu, item names, rates, or prices.
- Quantity-only entry for Breakfast, Lunch, Dinner, and Supper.
- Client-specific usernames and passwords.
- Clients can submit one daily order and later add quantities to that same date.
- Additional quantities are stored as separate audit entries; original quantities are preserved.
- Clients can see only their own orders.
- Admin dashboard consolidates every client's quantities by date.
- Only Admin can edit or delete submitted daily orders.
- Admin can create and deactivate client accounts.
- Excel consolidated report download.

## Run locally
1. Install Python 3.11 or later.
2. Open a terminal in this folder.
3. Run: `pip install -r requirements.txt`
4. Set environment variables:
   - `SECRET_KEY` = a long random secret
   - `ADMIN_USERNAME` = admin login name
   - `ADMIN_PASSWORD` = strong initial admin password (minimum 8 characters)
   - `DATABASE_URL` = PostgreSQL connection URL (or omit for local SQLite testing)
5. Run: `python app.py`
6. Open `http://127.0.0.1:5000`

The first startup creates the database tables and the Admin account if one does not already exist.

## Render deployment
- Build command: `pip install -r requirements.txt`
- Start command: `gunicorn app:app`
- Add environment variables `SECRET_KEY`, `ADMIN_USERNAME`, `ADMIN_PASSWORD`, and `DATABASE_URL`.
- Use a managed PostgreSQL database (for example, Supabase PostgreSQL) and put its connection string in `DATABASE_URL`.
- Use the database provider's connection-pooler URL if direct database connections are blocked.
- Never share the Admin password or database connection string.

## Important workflow
- A client submits the first daily quantity order.
- If more quantity is needed later, the client clicks **Add Qty** on that date and selects the meal category and extra quantity.
- The dashboard and Excel report show original quantity plus all additional quantities.
- Client accounts cannot edit or delete orders.
- Admin can edit or delete a complete daily order. Deleting an order also deletes its additional-quantity history.

## Notes
- This is a first working version. Before public launch, configure HTTPS, a strong `SECRET_KEY`, strong passwords, regular database backups, and review the app's security and operational requirements.

