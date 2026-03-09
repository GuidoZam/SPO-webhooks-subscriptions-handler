import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IWebhookSubscriptonHanlderProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  listId: string;
  notificationUrl: string;
}
