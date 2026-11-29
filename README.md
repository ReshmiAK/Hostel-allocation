# Hostel Allocation Tool

A browser-based tool for hostel offices to allocate students to rooms and cots from an Excel sheet. Everything runs locally in the browser: no server, no database, and no student data is uploaded anywhere.

## Features

- Define any number of hostels, each with one or more room types (number of rooms and persons per room).
- Live capacity totals per room type and a grand total across all hostels.
- Upload a student list as an `.xlsx` file.
- Random allocation, shuffled within each year of study.
- Students from different years never share a room.
- Results table with hostel, roll number, name, room type, room number, cot number and year, colour-coded per room and per year.
- A separate table lists any students left unallocated when capacity runs out.

## Getting started

No installation or build step is needed.

1. Clone the repo, or download it as a ZIP:
   ```bash
   git clone https://github.com/ReshmiAK/Hostel-allocation-.git
   ```
2. Open `index.html` in a modern browser (Chrome, Edge, Firefox).
3. An internet connection is needed on first load, because the [SheetJS](https://sheetjs.com/) library is loaded from a CDN to read Excel files.

## How to use

1. **Hostel details**
   - Enter the number of hostels and click **Generate fields**.
   - For each hostel, enter its name and the number of room types, then click **Generate Types**.
   - For each room type, enter the number of rooms and persons per room. The total capacity is calculated automatically.
2. **Student details**
   - Click the file input and choose your `.xlsx` file (see the format below).
3. Click **Allocate & Print Result**. The allocation appears in the table below, with any unallocated students listed separately.
4. Click **Clear** to remove the current results.

## Excel file format

The first sheet of the workbook is read. The first row must be a header row with these columns (names are case-insensitive, and the order does not matter):

| Column | Accepted header names |
|---|---|
| Roll number | `Roll No`, `RollNo`, `Roll Number`, `Roll` |
| Student name | `Student Name`, `Name`, `Student` |
| Year of study | `Year`, `Yr`, `Year of Study`, `Study Year` |

Example:

| Roll No | Student Name | Year |
|---|---|---|
| 1054 | GOVARTHANI T S | 2 |
| 1055 | JAYASRI C | 3 |

[`MOCK_DATA.xlsx`](MOCK_DATA.xlsx) is a sample file with 350 mock students that you can use to try the tool.

## How allocation works

1. Students are grouped by year and shuffled randomly within each group.
2. Hostels and room types are processed in the order you entered them.
3. Each room is filled with students of a single year. When a year runs out, the next year starts in the following room.
4. Any students who do not fit are shown in the unallocated table.

## Project structure

```
index.html      Page layout
script.js       Hostel form logic, Excel parsing and allocation
style.css       Styling
MOCK_DATA.xlsx  Sample student data
```

## Tech stack

HTML, CSS and vanilla JavaScript, with [SheetJS (xlsx 0.18.5)](https://www.npmjs.com/package/xlsx) for reading Excel files.

## Privacy note

Student data stays in your browser. Do not commit real student lists to this repository. `MOCK_DATA.xlsx` contains mock data only.
