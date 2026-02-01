import { SPHttpClient } from '@microsoft/sp-http';

export interface IAnnouncementBoardProps {
  siteUrl: string;
  spHttpClient: SPHttpClient;
  currentUser: string;
}