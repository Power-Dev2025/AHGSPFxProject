
/*
export interface IAboutAHGProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}
  */
 import { SPHttpClient } from '@microsoft/sp-http';

export interface IAboutAHGProps {
  siteUrl: string;
  spHttpClient: SPHttpClient;
}

