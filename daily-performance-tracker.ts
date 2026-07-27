function main(workbook: ExcelScript.Workbook) {

  const dashboard = workbook.getWorksheet("Dash");
  const log = workbook.getWorksheet("Script");

  // Current completed count from dashboard
  const completedCount = Number(
    dashboard.getRange("B8").getValue()
  );

  const now = new Date();
  const hour = now.getHours();

  const currentDate = now.toLocaleDateString("en-US");

  const timeStamp =
    now.getHours().toString().padStart(2, "0") +
    now.getMinutes().toString().padStart(2, "0");

  const snapshotType =
    hour < 12
      ? `Morning (${timeStamp})`
      : `Afternoon (${timeStamp})`;

  // ==================================================
  // FIND NEXT AVAILABLE LOG ROW
  // Uses Column A only for maximum reliability
  // ==================================================

  let nextRow = 1; // Row 2 (headers assumed on row 1)

  const usedRange = log.getUsedRange();

  if (usedRange) {

    const rowCount = usedRange.getRowCount();

    for (let row = rowCount - 1; row >= 1; row--) {

      const value = log.getCell(row, 0).getValue();

      if (
        value !== "" &&
        value !== null
      ) {
        nextRow = row + 1;
        break;
      }
    }
  }

  // ==================================================
  // LOG CURRENT SNAPSHOT
  // ==================================================

  log.getCell(nextRow, 0).setValue(currentDate);
  log.getCell(nextRow, 1).setValue(snapshotType);
  log.getCell(nextRow, 2).setValue(completedCount);

  // ==================================================
  // MORNING RUNS STOP HERE
  // ==================================================

  if (hour < 12) {
    return;
  }

  let baselineCount: number | null = null;

  // ==================================================
  // STEP 1
  // FIND TODAY'S MOST RECENT MORNING ENTRY
  // ==================================================

  for (let row = nextRow - 1; row >= 1; row--) {

    const rowDate = String(
      log.getCell(row, 0).getValue()
    ).trim();

    const rowSnapshot = String(
      log.getCell(row, 1).getValue()
    ).trim();

    if (
      rowDate === currentDate &&
      rowSnapshot.startsWith("Morning")
    ) {

      baselineCount = Number(
        log.getCell(row, 2).getValue()
      );

      break;
    }
  }

  // ==================================================
  // STEP 2
  // IF NO MORNING EXISTS TODAY
  // USE PREVIOUS DATE'S LATEST AFTERNOON >= 1620
  // ==================================================

  if (baselineCount === null) {

    let previousDate: string | null = null;

    // Find most recent previous date

    for (let row = nextRow - 1; row >= 1; row--) {

      const rowDate = String(
        log.getCell(row, 0).getValue()
      ).trim();

      if (
        rowDate !== "" &&
        rowDate !== currentDate
      ) {
        previousDate = rowDate;
        break;
      }
    }

    // Find latest afternoon run on that date
    // that occurred at or after 16:20

    if (previousDate) {

      for (let row = nextRow - 1; row >= 1; row--) {

        const rowDate = String(
          log.getCell(row, 0).getValue()
        ).trim();

        const rowSnapshot = String(
          log.getCell(row, 1).getValue()
        ).trim();

        if (
          rowDate === previousDate &&
          rowSnapshot.startsWith("Afternoon")
        ) {

          const match =
            rowSnapshot.match(/\((\d{4})\)/);

          if (!match) {
            continue;
          }

          const loggedTime = Number(match[1]);

          if (loggedTime >= 1620) {

            baselineCount = Number(
              log.getCell(row, 2).getValue()
            );

            break;
          }
        }
      }
    }
  }

  // ==================================================
  // STEP 3
  // CALCULATE COMPLETED TODAY
  // ==================================================

  if (baselineCount !== null) {

    const completedToday =
      completedCount - baselineCount;

    // Column E
    log.getCell(nextRow, 4).setValue(
      completedToday
    );

    // Dashboard B10
    dashboard.getRange("B10").setValue(
      completedToday
    );

  } else {

    // No valid baseline found

    log.getCell(nextRow, 4).clear();

    // Optional:
    // dashboard.getRange("B10").clear();
  }
}
