SQL DATABASE – bbc
=================

Database type : MySQL / MariaDB
Database name : bbc

FILES
  database/schema.sql   creates the tables (run it once)
  database/queries.sql  handy SELECT / INSERT examples

ADMIN ACCOUNTS
  1 admin account(s) added in Web Maker (Site settings > Add admin) are INSERTed at the end of the users table part of schema.sql.
  They are created automatically when you run the script. Log in with the e-mail and password typed in the editor.

TABLES MADE FROM YOUR FORMS
  form_contact_us   <- form "Contact us"  (your_name, your_email, message, new_field)

LOGIN TABLES
  users, admin_codes, reset_requests  (the helper server stores login users here – no Excel files are used)
  The admin secret code for the Admin register page is created on first start and printed in the server window (table admin_codes).

1. CREATE THE TABLES
   MySQL Workbench: File > Open SQL Script > database/schema.sql > lightning icon.
   or terminal:  mysql -u root -p < database/schema.sql

2. SAVE FORM ANSWERS AND LOGIN USERS INTO MYSQL
   a. Open Local server/db.env and type your MySQL user / password (DB_NAME is already set).
   b. Install Node.js, then double-click Local server/start-server.bat (Windows) or Local server/start-server.command (Mac/Linux).
      The first start runs "npm install" for the mysql2 driver automatically.
   c. Open http://localhost:5050 – every form answer becomes a new row in its table and every registered user a row in users.

Keep db.env private – never upload it to a public host.
