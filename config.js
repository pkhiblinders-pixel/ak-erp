// Ak's ERP settings. Fill in the three values, then commit.
// clientId and tenantId come from Entra ID > App registrations > (your app) > Overview.
// siteUrl is the SharePoint site that holds the ERP lists.
window.AKERP_CONFIG = {
  clientId: "0db266dd-c68a-4e22-aa6b-e2803da351e4",
  tenantId: "1e8ff736-d0ed-4090-b33e-b9c1bec360d4",
  siteUrl: "https://bhaaje.sharepoint.com/sites/Ak'sERP",
  // Optional: emails that always get the management view, even if they aren't site owners.
  admins: ["akhil@bhaaje.com"]
};
