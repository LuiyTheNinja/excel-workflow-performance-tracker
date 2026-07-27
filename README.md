# Excel Workflow Performance Tracker

An Office Scripts automation for Excel Online that logs operational throughput metrics, maintains a historical activity log, and automatically calculates "Completed Today" totals using intelligent baseline selection logic.

## Overview

This script was designed for operational reporting environments where users capture periodic snapshots of completed work throughout the day.

Each execution:

- Records the current date
- Records the snapshot type (Morning or Afternoon)
- Records the current completed count
- Calculates daily progress
- Updates dashboard metrics automatically
- Preserves a historical audit trail

The solution was built to eliminate manual calculations and provide consistent reporting across multiple daily runs.

---

## Features

### Automated Snapshot Logging

Each execution creates a new record containing:

| Column | Purpose |
|----------|----------|
| A | Date |
| B | Snapshot Type |
| C | Completed Count |
| D | Separator / Formatting |
| E | Completed Today |

Example:

| Date | Snapshot Type | Completed Count | Completed Today |
|--------|--------|--------|--------|
| 7/23/2026 | Morning (0833) | 66 | |
| 7/23/2026 | Afternoon (1638) | 78 | 12 |

---

### Intelligent Baseline Selection

The script uses a tiered decision process:

#### Preferred Method

If a Morning snapshot exists for the current date:

Current Afternoon Count
minus
Same-Day Morning Count

Example:

Morning = 66

Afternoon = 78

Completed Today = 12

---

#### Fallback Method

If no Morning snapshot exists:

Current Count
minus
Previous Day Afternoon Count

ONLY when the previous afternoon snapshot occurred at 16:20 (1620) or later.

Example:

7/23 Afternoon (1638) = 78

7/24 Afternoon (1200) = 80

Completed Today = 2

---

### Historical Log Retention

No existing data is overwritten.

The script automatically:

- Locates the next available row
- Appends new records
- Preserves historical reporting data
- Maintains trend analysis capability

---

### Dashboard Integration

Current daily completion metrics are written directly to:

```excel
Dash!B10
