// Ak's ERP settings. Fill in the three values, then commit.
// clientId and tenantId come from Entra ID > App registrations > (your app) > Overview.
// siteUrl is the SharePoint site that holds the ERP lists.
window.AKERP_CONFIG = {
  clientId: "paste-application-client-id-here",
  tenantId: "paste-directory-tenant-id-here",
  siteUrl: "https://your-company.sharepoint.com/sites/AksERP",
  // Optional: emails that always get the management view, even if they aren't site owners.
  admins: []
};
