// Coastal Comfort Daily Hours: settings
window.APP_CONFIG = {
  // From the app registration in Microsoft Entra (Brad fills these in once)
  clientId: "2097b10a-8900-4b7d-8fdf-c3eec7402cca",
  tenant: "coastalcomfortinc.ca",

  // Brad's OneDrive and the workbook the app writes to
  driveId: "b!BkoO0o_qF0CFx8tbi0GIZoXTMmCP40xIg9JV4q8NmYxfoCnGzyNTSYQRqMeK8ax3",
  filePath: "Coastal Comfort Inc/8. Operations/Hours and Self Perform Tracking.xlsx",

  // Invoice photos: saved as a PDF in this OneDrive folder and emailed here
  invoiceFolder: "Coastal Comfort Inc/8. Operations/App Invoices",
  invoiceFolderUrl: "https://coastalcomfort-my.sharepoint.com/personal/brad_whittle_coastalcomfortinc_ca/Documents/Coastal%20Comfort%20Inc/8.%20Operations/App%20Invoices",
  apEmail: "ap@coastalcomfortinc.ca",

  // Tabs in the workbook
  equipmentSheet: "Equipment",
  people: ["Jeff", "Dan", "Jesse", "Brad", "Cara", "Cheryl"],
  personNotes: {
    Jeff: "Any hours you spend on equipment go to Corp. Pick Corp as the project for those lines."
  },
  peopleGroups: [
    { label: "FIELD", names: ["Jeff", "Dan", "Jesse"] },
    { label: "OFFICE", names: ["Brad", "Cara", "Cheryl"] }
  ],
  machines: [
    { tag: "180P", desc: "Excavator", unit: "Excavator - 20t" },
    { tag: "50P", desc: "Mini excavator", unit: "Mini Excavator" },
    { tag: "Dump", desc: "Dump truck", unit: "Dump" },
    { tag: "Screener", desc: "", unit: "Screener" }
  ],
  defaultProject: "01 - 51 N. Pond Rd - Phase 1",
  projectShort: {
    "01 - 51 N. Pond Rd - Phase 1": "NP Ph1",
    "02 - 51 N. Pond Rd - Phase 2": "NP Ph2",
    "03 - 106 North Pond Road": "106 NP",
    "104 North Pond Road": "104 NP",
    "47 and 49 North Pond Road": "47/49 NP",
    "55 North Pond Road": "55 NP",
    "Corp": "Corp"
  }
};
