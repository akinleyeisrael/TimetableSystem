# Babcock University Time Table System

A Java desktop application for building a university timetable from courses, venues and lecturers. It uses a Swing GUI, checks for scheduling clashes, and exports the timetable to Excel (.xlsx) and PDF.To check the code, go to the master branch.

## Features
- Add and manage **lecturers**, **venues** (with capacity) and **courses** (each linked to a lecturer)
- Schedule classes by course, venue, day, start time and duration
- **Clash detection:** rejects a class if the venue, lecturer or course is already booked at that time
- Timetable grid view, Monday to Friday, 7:00 to 18:00 in one-hour slots
- **Export to Excel (.xlsx)** with a Babcock-style header, merged title rows and a bordered grid
- **Export to PDF** as a landscape A4 page
- Editable department and semester text
- "Load Sample Data" button for quick testing

## Tech stack
- Java 17+
- Swing (GUI)
- Apache POI 5.2.5 (Excel export)
- OpenPDF 1.3.30 (PDF export)
- Maven

## Project structure
```
timetable/
├── pom.xml
└── src/
    └── TimetableSystem.java
```

## Getting started

### Requirements
- JDK 17 or newer
- Maven (or an IDE with Maven support, such as VS Code or NetBeans)

### Run
```bash
git clone https://github.com/<your-username>/<repo-name>.git
cd <repo-name>
mvn compile exec:java
```

Or open the folder in VS Code or NetBeans and run `TimetableSystem`.

## How to use
1. **Lecturers:** add the lecturers.
2. **Venues:** add the venues and their capacity.
3. **Courses:** add each course code and title, and choose its lecturer.
4. **Schedule:** pick a course, venue, day, start time and hours, then click *Add to Time Table*.
5. **Time Table:** view the grid, then click *Export to Excel* or *Export to PDF*.

## Customising the template
Edit the constants at the top of `TimetableSystem.java`:
```java
static final String UNIVERSITY = "BABCOCK UNIVERSITY";
static final String[] DAYS = {"Monday", "Tuesday", "Wednesday", "Thursday", "Friday"};
static final int FIRST_HOUR = 7;   // first slot starts at 7:00
static final int SLOTS = 11;       // 7:00 - 18:00
```

## Limitations
- Data is kept in memory only and is lost when the program closes.

## Author
Akinola, Department of Computer Science, Babcock University
