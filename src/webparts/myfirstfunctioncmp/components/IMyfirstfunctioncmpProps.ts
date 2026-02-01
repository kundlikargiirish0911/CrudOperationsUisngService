import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IMyfirstfunctioncmpProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  SharedContext:WebPartContext;
  SharedSiteUrl:string;
}
