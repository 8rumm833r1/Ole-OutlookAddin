// Settings for the Ole add-in. No secrets here: the IDs are public identifiers.
window.OLE_CONFIG = {
  recipient: "ole@notation.design",
  clientId: "2faa676b-434e-48fa-b531-f734caedbd68",
  tenantId: "74053278-1951-40ab-b76e-f3f12f18df9e",

  // "File to project": where the Kundendaten folder is. No sharing link here:
  // this repo is public. The folder must be in the default document library of the site.
  sharepointHost: "notationcreativecom.sharepoint.com",
  sitePath: "/sites/GeschftsdatenIwanHnggi",
  kundendatenPath: "Kundendaten",
  // Folders of a new project, and the folder that gets the mail attachments.
  projectFolders: ["1_Input", "2_WIP", "3_Output", "4_Admin"],
  inputFolder: "1_Input",
  // Function 3: Ole puts files to attach here (path in the site's main library).
  oleOutboxPath: "Ole_Outbox"
};
