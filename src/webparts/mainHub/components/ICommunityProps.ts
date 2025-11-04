
/*
export interface ICommunityProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}
  */
import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface ICommunityProps {
  context: WebPartContext; // SPFx context is required for PnPjs
}



