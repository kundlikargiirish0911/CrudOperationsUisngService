import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IAntTabledemoProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  antcontext :WebPartContext;
}
