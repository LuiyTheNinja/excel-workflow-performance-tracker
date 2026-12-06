# Excel Operations Daily Throughput Tracker

An Office Scripts automation solution for Microsoft Excel Online that logs operational throughput metrics, maintains historical records, and automatically calculates daily production totals using intelligent baseline tracking.

This project was developed to automate daily reporting workflows, eliminate manual calculations, and provide reliable operational metrics for workforce performance tracking.

---

# Overview

Many operational teams perform morning and afternoon reporting snapshots to track completed work throughout the day.

This script automates that process by:

- Capturing the current completed count from a dashboard
- Logging each execution to a historical worksheet
- Recording timestamped Morning and Afternoon snapshots
- Calculating "Completed Today" values automatically
- Updating dashboard KPIs in real time
- Preserving historical reporting data for auditing and trend analysis

---

# Key Features

## Automated Snapshot Logging

Every execution creates a new record containing:

- Date
- Snapshot Type
- Current Completed Count
- Calculated Completed Today Value

Example:

```text
Date        Snapshot Type        Completed Count     Completed Today
7/23/2026   Morning (0833)       66
7/23/2026   Afternoon (1638)     78                  12
```

---

## Intelligent Baseline Selection

The script uses a tiered baseline strategy to ensure calculations remain accurate.

### Priority 1: Same-Day Morning Snapshot

If a Morning snapshot exists for the current date:

```text
Completed Today =
Current Afternoon Count
minus
Today's Morning Count
```

Example:

```text
Morning Count = 66

Afternoon Count = 78

Completed Today = 12
```

---

### Priority 2: Previous Day Afternoon Snapshot

If a Morning snapshot does not exist for the current day:

```text
Completed Today =
Current Count
minus
Previous Day Afternoon Count
```

Only Afternoon snapshots logged at:

```text
16:20 (1620)
or later
```

are considered valid baseline records.

Example:

```text
7/23 Afternoon (1638) = 78

7/24 Afternoon (1200) = 80

Completed Today = 2
```

This prevents inaccurate calculations from using incomplete prior-day values.

---

## Historical Log Preservation

The automation never overwrites existing records.

The script:

- Finds the next available row
- Appends a new entry
- Preserves historical records
- Supports long-term operational trend analysis

---

## Dynamic Dashboard Integration

The calculated daily completion total is automatically written to:

```excel
Dash!B10
```

This enables dashboard widgets, KPI reports, conditional formatting, and performance summaries to update automatically.

---

# Business Logic Flow

## Step 1

Create a timestamped snapshot.

Examples:

```text
Morning (0845)

Afternoon (1415)
```

---

## Step 2

Log:

- Date
- Snapshot Type
- Completed Count

into the logging worksheet.

---

## Step 3

If the run occurs before noon:

```text
Log data only
Exit script
```

---

## Step 4

If the run occurs after noon:

Search for the most recent Morning entry on the same date.

---

## Step 5

If no Morning entry exists:

Search for the previous date's Afternoon entry.

The entry must be:

```text
1620 or later
```

to qualify as a valid baseline.

---

## Step 6

Calculate:

```text
Completed Today =
Current Count
minus
Baseline Count
```

---

## Step 7

Write the result to:

```text
Column E
```

and

```text
Dashboard B10
```

---

### Baseline Calculation Decision Tree

```mermaid
flowchart TD
    A[Script Triggered] --> B[Append Timestamped Snapshot to Script Tab]
    B --> C{Time >= 12:00 PM?}
    C -- No (Morning) --> D[Log Snapshot Only & Exit]
    C -- Yes (Afternoon) --> E{Morning Snapshot Exists Today?}
    E -- Yes --> F[Baseline = Today's Morning Count]
    E -- No --> G[Find Most Recent Prior Afternoon >= 16:20]
    G --> H[Baseline = Prior Valid Afternoon Count]
    F --> I[Completed Today = Current Count - Baseline]
    H --> I
    I --> J[Write Result to Column E & Dash!B10]

---

# Worksheet Structure

## Dashboard Worksheet

Worksheet Name:

```text
Dash
```

### Used Cells

| Cell | Purpose |
|--------|--------|
| B8 | Current Completed Count |
| B10 | Completed Today Output |

---

## Script Worksheet

Worksheet Name:

```text
Script
```

### Column Structure

| Column | Purpose |
|---------|---------|
| A | Date |
| B | Snapshot Type |
| C | Completed Count |
| D | Formatting / Separator |
| E | Completed Today |

---

# Example Log

```text
Date        Snapshot Type        Completed Count     Completed Today

7/22/2026   Morning (1043)       55
7/22/2026   Afternoon (2000)     66                  11

7/23/2026   Morning (0833)       66
7/23/2026   Afternoon (1638)     78                  12

7/24/2026   Afternoon (1200)     80                  2
```

---

# Reliability Features

The script includes protections against:

- Missing Morning snapshots
- Incorrect prior-day comparisons
- Historical record overwrites
- Multiple Afternoon runs
- Blank rows
- Formatting-only rows
- Invalid baseline calculations
- Dashboard reporting inconsistencies

---

# Technologies Used

- Microsoft 365
- Excel Online
- Office Scripts
- TypeScript
- Operational Reporting Automation
- KPI Tracking
- Business Process Automation

---

# Use Cases

This solution can be used for:

- Service Desk Operations
- Incident Management
- Ticket Processing
- Operations Centers
- Workforce Management
- Production Reporting
- Contact Center Analytics
- Performance Dashboards
- Daily KPI Tracking
- Enterprise Reporting Workflows

---

# Skills Demonstrated

## Automation

- Office Scripts Development
- Excel Automation
- Process Automation
- Operational Reporting

## Development

- TypeScript
- Data Validation
- Business Logic Design
- Workflow Engineering

## Analytics

- KPI Measurement
- Production Tracking
- Operational Metrics
- Trend Analysis

## Microsoft 365

- Excel Online
- Microsoft 365 Automation
- Dashboard Integration
- Business Productivity Solutions

---

# Project Goals

The primary goals of this project were:

- Eliminate manual reporting calculations
- Improve operational reporting accuracy
- Reduce reporting time
- Maintain historical performance records
- Support data-driven decision making
- Create a scalable reporting workflow inside Microsoft 365

---

# Future Enhancements

Potential future improvements include:

- Weekly trend calculations
- Monthly summary reporting
- Automated chart generation
- Power BI integration
- Email reporting automation
- Microsoft Teams notifications
- SLA tracking metrics
- Historical performance dashboards

---

# Author

**James Cooper**

Operational Support Professional specializing in:

- Microsoft 365 Automation
- Workflow Optimization
- Reporting Automation
- Operational Analytics
- Process Improvement
- Infrastructure and Cybersecurity Career Development

---

# License

MIT License

Copyright (c) 2026 James Cooper

Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software.
