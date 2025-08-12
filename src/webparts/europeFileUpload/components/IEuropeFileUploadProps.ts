import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IEuropeFileUploadProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  webcontext:WebPartContext
}
