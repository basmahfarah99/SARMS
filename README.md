# SARMS - Smart Attendance & Risk Monitoring System

A Flask + MySQL prototype based on the project design.

## 1) Install requirements

```bash
python -m venv venv
```

Windows:
```bash
venv\Scripts\activate
```

macOS/Linux:
```bash
source venv/bin/activate
```

Then:
```bash
pip install -r requirements.txt
```

## 2) Create MySQL database

Open MySQL Workbench and run:

1. `database/schema.sql`
2. `database/seed.sql`

## 3) Configure environment

Copy `.env.example` to `.env` and update your MySQL password.

Example:
```env
FLASK_SECRET_KEY=my-secret
DB_HOST=localhost
DB_PORT=3306
DB_USER=root
DB_PASSWORD=YOUR_PASSWORD
DB_NAME=sarms
```

## 4) Run

```bash
python app.py
```

Open:
`http://127.0.0.1:5000`

## Demo accounts

- Teacher: `teacher@uoh.demo` / `123456`
- Student: `student1@uoh.demo` / `123456`
- Admin: `admin@uoh.demo` / `123456`

## Logic used

- Present = 0 absence
- Absent = 1 absence
- Late = 1/3 absence
- 3 Late = 1 full absence
- Less than 15% = Normal
- 15% to less than 25% = Warning
- 25% or more = Debarred

All sample names and student IDs are fictional / anonymized.
