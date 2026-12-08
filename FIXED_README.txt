SARMS FIXED VERSION

What was fixed:
- Clean modern blue UI (one CSS file, no accumulated patches)
- Teacher login flow and role routing
- Teacher dashboard + 4 courses
- Reports template and route
- Attendance save button is no longer sticky
- Save success toast
- Real student notifications from MySQL (no localStorage fake badge)
- Bell opens a real Notifications page
- Unread badge reads from notifications.is_read
- Student dashboard layout fixed
- Admin dashboard charts fixed without invalid Jinja-in-CSS warnings

How to use:
1) Keep your existing .env file. Do NOT replace it.
2) Replace app.py, templates/, static/ with the files from this fixed folder.
3) You do NOT need to rebuild the database. The app will automatically add notifications.is_read if it is missing.
4) Stop the server with Ctrl+C, then run: python app.py
5) In the browser press Ctrl+F5.

Demo accounts expected in the database:
Teacher: T10001 / 123456
Student: 202600001 / 123456
Admin: A10001 / 123456

If teacher login still fails, run database/rebuild.sql once in MySQL Workbench. Warning: rebuild.sql resets demo data.
