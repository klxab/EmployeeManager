import { SPHttpClient } from '@microsoft/sp-http';

export interface ITaskTrackerProps {
  spHttpClient: SPHttpClient;
  siteUrl: string;
  user: string;
}