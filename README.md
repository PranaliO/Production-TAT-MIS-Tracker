# Production-TAT-MIS-Tracker
Project Overview
An Excel-based Management Information System (MIS) tracker designed to monitor daily production, job completion, turnaround time (TAT), delivery performance and quality metrics across four clients.

The project uses 120 fictional sample job records to demonstrate how Excel formulas, data validation, conditional formatting and charts can transform operational data into actionable business reports.
Business Objectives
- Track job status, received dates, due dates and completion dates.
- Monitor turnaround time and identify delayed jobs.
- Measure production volume and recorded errors.
- Analyze client-wise delivery performance.
- Simplify operational reporting through automated calculations and visual summaries.
Tools and Skills Used
Tool / Feature	Application
Microsoft Excel	Data management and MIS reporting
IF	Turnaround time and on-time delivery classification
COUNTIFS	Client-wise job counts and completion counts
SUMIFS	Client-wise pages and errors
AVERAGEIFS	Average turnaround time
Data Validation	Client and status dropdown lists
Conditional Formatting	Highlighting late jobs
Filters	Reviewing operational records
Excel Charts	Client-wise production visualization
Workbook Structure
Worksheet	Description
Job_Data	Main dataset containing 120 sample jobs across four clients
Client_Master	Client details and dropdown values
Client_Summary	Client-wise production, quality and delivery metrics
Dashboard	Visual representation of key performance indicators
Dataset Description
Column	Description
Job ID	Unique job identifier
Client	Client associated with the job
Received Date	Date the job was received
Due Date	Expected completion date
Completion Date	Actual completion date
Pages	Number of pages recorded for the job
Errors	Number of recorded errors
Status	Current job status
TAT Days	Calendar days between receipt and completion
Delivery Status	On Time or Late for completed jobs
Key Performance Indicators (KPIs)
KPI	Calculation
Total Jobs	Count of all recorded jobs
Completed Jobs	Count of jobs marked Completed
Total Pages	Sum of recorded pages
Total Errors	Sum of recorded errors
On-Time Delivery %	On-time completed jobs / total completed jobs × 100
Average TAT	Average turnaround days for completed jobs
Excel Formula Examples
The following illustrative formulas assume columns A–J follow the dataset order above, data occupies rows 2–121, and cell A2 in Client_Summary contains the client name. Adjust references to match the actual workbook.

Turnaround Time (I2)
=IF(AND(H2="Completed",ISNUMBER(C2),ISNUMBER(E2)),E2-C2,"")
Delivery Status (J2)
=IF(AND(H2="Completed",ISNUMBER(D2),ISNUMBER(E2)),IF(E2<=D2,"On Time","Late"),"")
Client-wise Total Jobs
=COUNTIFS(Job_Data!$B$2:$B$121,A2)
Client-wise Completed Jobs
=COUNTIFS(Job_Data!$B$2:$B$121,A2,Job_Data!$H$2:$H$121,"Completed")
Client-wise Total Pages
=SUMIFS(Job_Data!$F$2:$F$121,Job_Data!$B$2:$B$121,A2)
Client-wise Total Errors
=SUMIFS(Job_Data!$G$2:$G$121,Job_Data!$B$2:$B$121,A2)
On-Time Delivery Percentage (format the result as Percentage)
=IFERROR(COUNTIFS(Job_Data!$B$2:$B$121,A2,Job_Data!$H$2:$H$121,"Completed",Job_Data!$J$2:$J$121,"On Time")/COUNTIFS(Job_Data!$B$2:$B$121,A2,Job_Data!$H$2:$H$121,"Completed"),0)
Average Turnaround Time
=IFERROR(AVERAGEIFS(Job_Data!$I$2:$I$121,Job_Data!$B$2:$B$121,A2,Job_Data!$H$2:$H$121,"Completed"),"")
Dashboard and Screenshots
The dashboard summarizes production and delivery performance and includes a chart comparing pages by client.
Production Dashboard

Client-wise Summary

Job Data Tracker

Project Workflow
1. Record job details in the Job_Data worksheet.
2. Select client and status using validated dropdown lists.
3. Calculate turnaround time and delivery status using formulas.
4. Highlight delayed jobs using conditional formatting.
5. Aggregate client-wise metrics using Excel functions.
6. Review production and delivery performance through the dashboard.
Repository Structure
Production-TAT-MIS-Tracker/
├── Production_TAT_Tracker.xlsx
├── Screenshots/
│   ├── Job_Data.png
│   ├── Client_Summary.png
│   └── Dashboard.png
└── README.md
How to Use
1. Download [Production_TAT_Tracker.xlsx](Production_TAT_Tracker.xlsx).
2. Open the workbook in Microsoft Excel.
3. Review or update the sample records in Job_Data.
4. Use the dropdown lists and filters to manage and review records.
5. Check Client_Summary and Dashboard for calculated performance metrics.
6. If adding records beyond the existing dataset, extend formula ranges, validation rules and chart sources as needed.
Business Value
This tracker demonstrates how Excel can support operational teams by reducing manual calculations, identifying delivery delays, monitoring production and quality, and providing client-wise performance visibility for management reporting.
Future Enhancements
- Add PivotTables and interactive slicers.
- Automate data imports using Power Query.
- Introduce error-rate and SLA compliance trends.
- Develop an interactive Power BI dashboard.
