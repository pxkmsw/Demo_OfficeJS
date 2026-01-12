import { transformExcelDashboard } from "./excel";

/* global Office */

// Register the add-in commands with the Office host application.
Office.onReady(async () => {
  Office.actions.associate("action", transformExcelDashboard);
});
