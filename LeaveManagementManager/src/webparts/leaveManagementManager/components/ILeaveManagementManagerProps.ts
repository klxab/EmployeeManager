export interface ILeaveManagementProps {
  siteUrl: string;               // e.g., "https://yourtenant.sharepoint.com/sites/yoursite"
  spHttpClient: any;             // SPHttpClient instance from web part
  user: string;                  // Current user name
}
