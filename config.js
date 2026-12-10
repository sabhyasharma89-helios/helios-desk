/* Helios Desk configuration. Nothing here is secret.
   CLIENT_ID: the "Application (client) ID" of the Microsoft Entra app registration
   for Helios Desk. Leave it empty and the app asks for it on first launch instead. */
window.HD_CONFIG = {
  CLIENT_ID: "",
  AUTHORITY: "https://login.microsoftonline.com/organizations",
  FOLDER: "Helios Tracker App",          // OneDrive folder shared with Claude's jobs
  SCOPES: ["User.Read", "Files.ReadWrite"],
  POLL_SECONDS: 90,                      // refresh while the app is open
  SPEECH_LANG: "en-IN",
  TRACKER_URL: "https://claude.ai/artifact/8WjyfKGcHGrxgU2B4cZvNo"
};
