import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface ITaskManagmentAbgProps {
 description?: string;
  isDarkTheme?: boolean;
  environmentMessage?: string;
  hasTeamsContext?: boolean;
  userDisplayName?: string;
  context: WebPartContext;
  currentSPContext?: WebPartContext;
  sharedData?: any;
}
