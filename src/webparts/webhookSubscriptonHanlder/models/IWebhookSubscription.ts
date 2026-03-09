export interface IWebhookSubscription {
  id?: string;
  clientState?: string;
  expirationDateTime: string;
  notificationUrl: string;
  resource?: string;
  resourceData?: string;
}

export interface IWebhookSubscriptionRequest {
  resource: string;
  notificationUrl: string;
  expirationDateTime: string;
  clientState?: string;
}

export interface IWebhookSubscriptionUpdateRequest {
  expirationDateTime: string;
  notificationUrl?: string;
  clientState?: string;
}