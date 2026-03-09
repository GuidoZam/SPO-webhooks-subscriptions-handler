import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IWebhookSubscription, IWebhookSubscriptionRequest, IWebhookSubscriptionUpdateRequest } from '../models/IWebhookSubscription';

export interface ISharePointList {
  Id: string;
  Title: string;
  BaseType: number;
}

export class WebhookSubscriptionService {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  /**
   * Get all webhook subscriptions for a list
   * @param listId The GUID of the SharePoint list
   * @returns Promise with array of webhook subscriptions
   */
  public async getSubscriptions(listId: string): Promise<IWebhookSubscription[]> {
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists('${listId}')/subscriptions`;
    
    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json'
          }
        }
      );

      if (!response.ok) {
        throw new Error(`HTTP ${response.status}: ${response.statusText}`);
      }

      const data = await response.json();
      return data.value || [];
    } catch (error) {
      console.error('Error getting webhook subscriptions:', error);
      throw error;
    }
  }

  /**
   * Create a new webhook subscription for a list
   * @param listId The GUID of the SharePoint list
   * @param subscription The subscription details
   * @returns Promise with the created subscription
   */
  public async createSubscription(listId: string, subscription: IWebhookSubscriptionRequest): Promise<IWebhookSubscription> {
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists('${listId}')/subscriptions`;
    
    const requestHeaders: any = {};
    requestHeaders['Accept'] = 'application/json';
    requestHeaders['Content-type'] = 'application/json';

    // Include the 'resource' property in the request body as required by SharePoint
    const body = JSON.stringify({
      resource: subscription.resource,
      notificationUrl: subscription.notificationUrl,
      expirationDateTime: subscription.expirationDateTime,
      clientState: subscription.clientState || undefined
    });

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.post(
        endpoint,
        SPHttpClient.configurations.v1,
        {
          headers: requestHeaders,
          body: body
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`HTTP ${response.status}: ${response.statusText} - ${errorText}`);
      }

      const data = await response.json();
      return data;
    } catch (error) {
      console.error('Error creating webhook subscription:', error);
      throw error;
    }
  }

  /**
   * Update an existing webhook subscription
   * @param listId The GUID of the SharePoint list
   * @param subscriptionId The GUID of the subscription
   * @param updates The updates to apply
   * @returns Promise with the updated subscription
   */
  public async updateSubscription(
    listId: string, 
    subscriptionId: string, 
    updates: IWebhookSubscriptionUpdateRequest
  ): Promise<IWebhookSubscription> {
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists('${listId}')/subscriptions('${subscriptionId}')`;
    
    const requestHeaders: Record<string, string> = {};
    requestHeaders.Accept = 'application/json';
    requestHeaders['Content-type'] = 'application/json';
    requestHeaders['X-HTTP-Method'] = 'PATCH';
    requestHeaders['IF-MATCH'] = '*';

    const body = JSON.stringify(updates);

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.post(
        endpoint,
        SPHttpClient.configurations.v1,
        {
          headers: requestHeaders,
          body: body
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`HTTP ${response.status}: ${response.statusText} - ${errorText}`);
      }

      // For PATCH operations, we typically get a 204 No Content response
      // So we'll need to fetch the updated subscription
      if (response.status === 204) {
        return this.getSubscriptionById(listId, subscriptionId);
      }

      const data = await response.json();
      return data;
    } catch (error) {
      console.error('Error updating webhook subscription:', error);
      throw error;
    }
  }

  /**
   * Delete a webhook subscription
   * @param listId The GUID of the SharePoint list
   * @param subscriptionId The GUID of the subscription
   * @returns Promise indicating success
   */
  public async deleteSubscription(listId: string, subscriptionId: string): Promise<void> {
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists('${listId}')/subscriptions('${subscriptionId}')`;
    
    const requestHeaders: Record<string, string> = {};
    requestHeaders.Accept = 'application/json';
    requestHeaders['X-HTTP-Method'] = 'DELETE';
    requestHeaders['IF-MATCH'] = '*';

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.post(
        endpoint,
        SPHttpClient.configurations.v1,
        {
          headers: requestHeaders
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`HTTP ${response.status}: ${response.statusText} - ${errorText}`);
      }
    } catch (error) {
      console.error('Error deleting webhook subscription:', error);
      throw error;
    }
  }

  /**
   * Get a specific webhook subscription by ID
   * @param listId The GUID of the SharePoint list
   * @param subscriptionId The GUID of the subscription
   * @returns Promise with the subscription details
   */
  public async getSubscriptionById(listId: string, subscriptionId: string): Promise<IWebhookSubscription> {
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists('${listId}')/subscriptions('${subscriptionId}')`;
    
    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json'
          }
        }
      );

      if (!response.ok) {
        throw new Error(`HTTP ${response.status}: ${response.statusText}`);
      }

      const data = await response.json();
      return data;
    } catch (error) {
      console.error('Error getting webhook subscription by ID:', error);
      throw error;
    }
  }

  /**
   * Get all SharePoint lists in the current web
   * @returns Promise with array of lists
   */
  public async getLists(): Promise<ISharePointList[]> {
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$select=Id,Title,BaseType&$filter=Hidden eq false and BaseType eq 0`;
    
    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json'
          }
        }
      );

      if (!response.ok) {
        throw new Error(`HTTP ${response.status}: ${response.statusText}`);
      }

      const data = await response.json();
      return data.value || [];
    } catch (error) {
      console.error('Error getting SharePoint lists:', error);
      throw error;
    }
  }
}