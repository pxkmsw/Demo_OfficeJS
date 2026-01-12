/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global console, document, Excel, Office, OfficeExtension */

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("run").onclick = transformExcelDashboard;
  }
});

async function transformExcelDashboard() {
  const statusElement = document.getElementById("status-message");

  try {
    await Excel.run(async (context) => {
      await context.sync();
    });
  } catch (error) {
    console.error("Error during transformation:", error);
    statusElement.textContent = "❌ Error: " + error.message;
    statusElement.style.color = "#9C0006";

    if (error instanceof OfficeExtension.Error) {
      console.error("Debug info:", error.debugInfo);
    }
    throw error;
  }
}

export { transformExcelDashboard };
