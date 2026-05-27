import { WebPartContext } from "@microsoft/sp-webpart-base";
export interface IViewAllBroadcastProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  sp: any; 
  context: WebPartContext;
}
