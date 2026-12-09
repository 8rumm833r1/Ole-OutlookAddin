// Settings for the Ole add-in. No secrets here: the IDs are public identifiers.
window.OLE_CONFIG = {
  recipient: "ole@notation.design",
  clientId: "2faa676b-434e-48fa-b531-f734caedbd68",
  tenantId: "74053278-1951-40ab-b76e-f3f12f18df9e",

  // "File to project": the address of the Kundendaten folder in SharePoint.
  // A link to the folder. Graph resolves it to the folder (/shares API).
  kundendatenUrl: "https://notationcreativecom.sharepoint.com/:f:/s/GeschftsdatenIwanHnggi/IgAEOocNpWfWTJL1mv5dYsteAcE26hl8kak345QeBcFMu2Q",
  // Folders of a new project, and the folder that gets the mail attachments.
  projectFolders: ["1_Input", "2_WIP", "3_Output", "4_Admin"],
  inputFolder: "1_Input"
};
