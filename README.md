# SharePoint Webhook Subscription Handler

## Summary

A SharePoint Framework (SPFx) web part that provides a comprehensive interface for managing SharePoint list webhook subscriptions. This web part allows users to create, view, update, and delete webhook subscriptions for SharePoint lists, making it easy to integrate SharePoint with external systems and services.

## Features

- **List Management**: Browse and select from available SharePoint lists in the current site
- **Create Subscriptions**: Add new webhook subscriptions with customizable notification URLs, expiration dates, and client state
- **View Subscriptions**: Display all existing webhook subscriptions for a selected list in a detailed list view
- **Update Subscriptions**: Modify existing subscription properties such as expiration dates and notification URLs
- **Delete Subscriptions**: Remove webhook subscriptions when no longer needed
- **Error Handling**: Comprehensive error handling with user-friendly error messages
- **Loading States**: Visual feedback during API operations
- **Form Validation**: Ensures required fields are populated before submission

## Web Part Properties

- **List ID**: Pre-configure a specific SharePoint list (optional)
- **Notification URL**: Default webhook notification endpoint (optional)

## Webhook Subscription Properties

- **Notification URL**: The endpoint that will receive webhook notifications
- **Expiration Date**: When the subscription will expire (default: 6 months from creation)
- **Client State**: Optional custom identifier for the subscription
- **Resource**: Automatically set to the selected SharePoint list

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.20.0-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)
- SharePoint Online

## Prerequisites

- SharePoint Framework development environment set up
- Access to a SharePoint site with permissions to manage webhook subscriptions
- An external endpoint capable of receiving and processing webhook notifications

## API Endpoints Used

This web part utilizes the SharePoint REST API endpoints for webhook management:

- `/_api/web/lists('listId')/subscriptions` - List and create subscriptions
- `/_api/web/lists('listId')/subscriptions('subscriptionId')` - Get, update, and delete specific subscriptions
- `/_api/web/lists` - List available SharePoint lists

## Solution

| Solution                     | Author(s)                                               |
| ---------------------------- | ------------------------------------------------------- |
| SPSubscriptionHandler       | Guido Zambarda (PiaSys.com, [@iamguidozam](https://x.com/iamguidozam))            |

## Version history

| Version | Date             | Comments                                      |
| ------- | ---------------- | --------------------------------------------- |
| 1.0     | March 2026       | Initial release with full CRUD operations    |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

---

## Minimal Path to Awesome

### Setup

1. Clone this repository
   ```bash
   git clone [repository-url]
   cd SPSubscriptionHandler
   ```

2. Install dependencies
   ```bash
   npm install
   ```

3. Trust the self-signed certificate (first time only)
   ```bash
   gulp trust-dev-cert
   ```

4. Start the development server
   ```bash
   gulp serve --nobrowser
   ```

5. Open SharePoint and add the web part to a page

### Usage

1. **Select a List**: Choose a SharePoint list from the dropdown
2. **Load Subscriptions**: Click "Load Subscriptions" to view existing webhook subscriptions
3. **Create New Subscription**:
   - Click "Create Subscription"
   - Enter the notification URL (required)
   - Optionally modify the expiration date
   - Optionally add a client state value
   - Click "Create"
4. **Update Subscription**:
   - Select a subscription from the list
   - Click "Edit" 
   - Modify the properties
   - Click "Update"
5. **Delete Subscription**:
   - Select a subscription from the list
   - Click "Delete"
   - Confirm the action

### Configuration

The web part can be configured with default values:
- **List ID**: Pre-select a specific SharePoint list
- **Notification URL**: Set a default webhook endpoint

## Building for Production

```bash
gulp build
gulp bundle --ship
gulp package-solution --ship
```

The solution package will be generated in the `sharepoint/solution` folder.

## More Information

- [SharePoint Webhooks Overview](https://docs.microsoft.com/en-us/sharepoint/dev/apis/webhooks/overview-sharepoint-webhooks)
- [SharePoint List Webhooks](https://docs.microsoft.com/en-us/sharepoint/dev/apis/webhooks/lists/overview-sharepoint-list-webhooks)
- [SharePoint Framework Documentation](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/sharepoint-framework-overview)
