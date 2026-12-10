// Ask AUM: where things are. Identifiers only, no secrets: a browser app can hold none.
// The page signs in as the person using Outlook and reads only that person's own menu file.
window.ASK_AUM_CONFIG = {
  // The "Ask AUM" app registration (Corporate IT, 18 Nov 2026): single-page app, delegated
  // Files.Read.All and User.Read, admin consent given.
  clientId: "ed9a2ec1-399a-49b6-9aab-31cd32749861",
  tenantId: "2e22875e-57f8-4d6a-b65c-86a416052686",
  scopes: ["Files.Read.All", "User.Read"],

  // The AUM-Users SharePoint site's document library. AUM puts one <email>.json per user there,
  // shared with that user only.
  driveId: "b!gg4OYUJF5km7aD8rnnD916oBzJBy4iBOrPNPaeAU-R1o3VqtsvIbRosMFVhBM3Xh",
  libraryUrl: "https://mittalenergy.sharepoint.com/sites/AUM-Users/Shared%20Documents",

  // A menu may only address questions to a mailbox on one of these domains.
  mailboxDomains: ["mittalinvestments.com"],

  // Sign-in page for an Outlook too old for nested app authentication (opened in an Office dialog).
  fallbackPage: "auth.html",
};
