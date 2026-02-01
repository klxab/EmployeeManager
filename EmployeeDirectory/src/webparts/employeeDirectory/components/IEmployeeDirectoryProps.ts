import { SPHttpClient } from '@microsoft/sp-http';

export interface IEmployeeDirectoryProps {
  siteUrl: string;
  spHttpClient: SPHttpClient;
  userEmail: string;
}