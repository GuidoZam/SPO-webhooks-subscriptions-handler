import * as React from 'react';
import styles from './WebhookSubscriptonHanlder.module.scss';
import type { IWebhookSubscriptonHanlderProps } from './IWebhookSubscriptonHanlderProps';
import { escape } from '@microsoft/sp-lodash-subset';
import {
  PrimaryButton,
  DefaultButton,
  TextField,
  Dropdown,
  IDropdownOption,
  DetailsList,
  IColumn,
  SelectionMode,
  CommandBar,
  ICommandBarItemProps,
  Dialog,
  DialogType,
  DialogFooter,
  MessageBar,
  MessageBarType,
  Spinner,
  SpinnerSize,
  Stack,
  IStackTokens,
  Text
} from '@fluentui/react';
import { WebhookSubscriptionService } from '../services/WebhookSubscriptionService';
import { IWebhookSubscription, IWebhookSubscriptionRequest } from '../models/IWebhookSubscription';

interface IWebhookSubscriptonHanlderState {
  selectedListId: string;
  lists: ISharePointList[];
  subscriptions: IWebhookSubscription[];
  loading: boolean;
  error: string | undefined;
  success: string | undefined;
  showCreateDialog: boolean;
  showUpdateDialog: boolean;
  selectedSubscription: IWebhookSubscription | undefined;
  newSubscription: {
    notificationUrl: string;
    expirationDateTime: string;
    clientState: string;
  };
}

interface ISharePointList {
  Id: string;
  Title: string;
  BaseType: number;
}

const stackTokens: IStackTokens = { childrenGap: 15 };

export default class WebhookSubscriptonHanlder extends React.Component<IWebhookSubscriptonHanlderProps, IWebhookSubscriptonHanlderState> {
  private webhookService: WebhookSubscriptionService;

  constructor(props: IWebhookSubscriptonHanlderProps) {
    super(props);

    this.webhookService = new WebhookSubscriptionService(this.props.context);

    // Calculate default expiration (6 months from now)
    const defaultExpiration = new Date();
    defaultExpiration.setMonth(defaultExpiration.getMonth() + 6);

    this.state = {
      selectedListId: this.props.listId || '',
      lists: [],
      subscriptions: [],
      loading: false,
      error: undefined,
      success: undefined,
      showCreateDialog: false,
      showUpdateDialog: false,
      selectedSubscription: undefined,
      newSubscription: {
        notificationUrl: this.props.notificationUrl || '',
        expirationDateTime: defaultExpiration.toISOString(),
        clientState: ''
      }
    };
  }

  public async componentDidMount(): Promise<void> {
    await this.loadLists();
    
    // If a default list ID is provided, load its subscriptions automatically
    if (this.state.selectedListId) {
      await this.loadSubscriptions();
    }
  }

  private async loadLists(): Promise<void> {
    this.setState({ loading: true, error: undefined });

    try {
      const lists = await this.webhookService.getLists();
      this.setState({ lists, loading: false });
    } catch (error) {
      this.setState({ 
        error: `Failed to load SharePoint lists: ${error.message}`, 
        loading: false 
      });
    }
  }

  private async loadSubscriptions(): Promise<void> {
    if (!this.state.selectedListId) return;

    this.setState({ loading: true, error: undefined });

    try {
      const subscriptions = await this.webhookService.getSubscriptions(this.state.selectedListId);
      this.setState({ subscriptions, loading: false, success: 'Subscriptions loaded successfully' });
    } catch (error) {
      this.setState({ 
        error: `Failed to load webhook subscriptions: ${error.message}`, 
        loading: false 
      });
    }
  }

  private async createSubscription(): Promise<void> {
    if (!this.state.selectedListId || !this.state.newSubscription.notificationUrl) return;

    this.setState({ loading: true, error: undefined });

    try {
      const subscriptionRequest: IWebhookSubscriptionRequest = {
        resource: `lists('${this.state.selectedListId}')`,
        notificationUrl: this.state.newSubscription.notificationUrl,
        expirationDateTime: this.state.newSubscription.expirationDateTime,
        clientState: this.state.newSubscription.clientState || undefined
      };

      await this.webhookService.createSubscription(this.state.selectedListId, subscriptionRequest);
      
      // Reset form and reload subscriptions
      const defaultExpiration = new Date();
      defaultExpiration.setMonth(defaultExpiration.getMonth() + 6);
      
      this.setState({ 
        showCreateDialog: false,
        newSubscription: {
          notificationUrl: '',
          expirationDateTime: defaultExpiration.toISOString(),
          clientState: ''
        },
        success: 'Webhook subscription created successfully'
      });

      await this.loadSubscriptions();
    } catch (error) {
      this.setState({ 
        error: `Failed to create webhook subscription: ${error.message}`, 
        loading: false 
      });
    }
  }

  private async updateSubscription(): Promise<void> {
    if (!this.state.selectedSubscription || !this.state.selectedListId) return;

    this.setState({ loading: true, error: undefined });

    try {
      await this.webhookService.updateSubscription(
        this.state.selectedListId, 
        this.state.selectedSubscription.id!,
        {
          expirationDateTime: this.state.selectedSubscription.expirationDateTime,
          notificationUrl: this.state.selectedSubscription.notificationUrl,
          clientState: this.state.selectedSubscription.clientState
        }
      );

      this.setState({ 
        showUpdateDialog: false, 
        selectedSubscription: undefined,
        success: 'Webhook subscription updated successfully'
      });

      await this.loadSubscriptions();
    } catch (error) {
      this.setState({ 
        error: `Failed to update webhook subscription: ${error.message}`, 
        loading: false 
      });
    }
  }

  private async deleteSubscription(subscription: IWebhookSubscription): Promise<void> {
    if (!subscription.id || !this.state.selectedListId) return;

    this.setState({ loading: true, error: undefined });

    try {
      await this.webhookService.deleteSubscription(this.state.selectedListId, subscription.id);
      this.setState({ success: 'Webhook subscription deleted successfully' });
      await this.loadSubscriptions();
    } catch (error) {
      this.setState({ 
        error: `Failed to delete webhook subscription: ${error.message}`, 
        loading: false 
      });
    }
  }

  private onListSelectionChanged = (event: React.FormEvent<HTMLDivElement>, option?: IDropdownOption): void => {
    if (option) {
      this.setState({ 
        selectedListId: option.key as string,
        subscriptions: [],
        error: undefined,
        success: undefined
      });
    }
  };

  private onFieldChanged = (field: string, value: string): void => {
    this.setState(prevState => ({
      newSubscription: {
        ...prevState.newSubscription,
        [field]: value
      }
    }));
  };

  private onSubscriptionFieldChanged = (field: string, value: string): void => {
    this.setState(prevState => ({
      selectedSubscription: {
        ...prevState.selectedSubscription!,
        [field]: value
      }
    }));
  };

  private getColumns(): IColumn[] {
    return [
      {
        key: 'id',
        name: 'ID',
        fieldName: 'id',
        minWidth: 200,
        maxWidth: 250,
        isResizable: true
      },
      {
        key: 'notificationUrl',
        name: 'Notification URL',
        fieldName: 'notificationUrl',
        minWidth: 300,
        maxWidth: 400,
        isResizable: true
      },
      {
        key: 'expirationDateTime',
        name: 'Expiration',
        fieldName: 'expirationDateTime',
        minWidth: 150,
        maxWidth: 200,
        isResizable: true,
        onRender: (item: IWebhookSubscription) => {
          return new Date(item.expirationDateTime).toLocaleDateString();
        }
      },
      {
        key: 'clientState',
        name: 'Client State',
        fieldName: 'clientState',
        minWidth: 100,
        maxWidth: 150,
        isResizable: true
      },
      {
        key: 'actions',
        name: 'Actions',
        minWidth: 120,
        maxWidth: 150,
        onRender: (item: IWebhookSubscription) => (
          <Stack horizontal tokens={{ childrenGap: 5 }}>
            <DefaultButton
              text="Edit"
              onClick={() => this.setState({ selectedSubscription: item, showUpdateDialog: true })}
            />
            <DefaultButton
              text="Delete"
              onClick={() => this.deleteSubscription(item)}
              styles={{ root: { color: '#a80000' } }}
            />
          </Stack>
        )
      }
    ];
  }

  private getCommandBarItems(): ICommandBarItemProps[] {
    return [
      {
        key: 'refresh',
        text: 'Refresh',
        iconProps: { iconName: 'Refresh' },
        onClick: () => this.loadSubscriptions(),
        disabled: !this.state.selectedListId || this.state.loading
      },
      {
        key: 'create',
        text: 'Create Subscription',
        iconProps: { iconName: 'Add' },
        onClick: () => this.setState({ showCreateDialog: true }),
        disabled: !this.state.selectedListId || this.state.loading
      }
    ];
  }

  private clearMessages = (): void => {
    this.setState({ error: undefined, success: undefined });
  };

  public render(): React.ReactElement<IWebhookSubscriptonHanlderProps> {
    const {
      hasTeamsContext,
      userDisplayName
    } = this.props;

    const {
      selectedListId,
      lists,
      subscriptions,
      loading,
      error,
      success,
      showCreateDialog,
      showUpdateDialog,
      selectedSubscription,
      newSubscription
    } = this.state;

    const listOptions: IDropdownOption[] = lists.map(list => ({
      key: list.Id,
      text: list.Title
    }));

    return (
      <section className={`${styles.webhookSubscriptonHanlder} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.welcome}>
          <h2>SharePoint Webhook Subscription Manager</h2>
          <Text variant="medium">Welcome, {escape(userDisplayName)}!</Text>
        </div>

        <Stack tokens={stackTokens}>
          {/* Error/Success Messages */}
          {error && (
            <MessageBar messageBarType={MessageBarType.error} onDismiss={this.clearMessages}>
              {error}
            </MessageBar>
          )}
          {success && (
            <MessageBar messageBarType={MessageBarType.success} onDismiss={this.clearMessages}>
              {success}
            </MessageBar>
          )}

          {/* List Selection */}
          <div>
            <Dropdown
              label="Select SharePoint List"
              options={listOptions}
              selectedKey={selectedListId}
              onChange={this.onListSelectionChanged}
              placeholder="Choose a list to manage webhook subscriptions"
            />
            {selectedListId && (
              <DefaultButton
                text="Load Subscriptions"
                onClick={() => this.loadSubscriptions()}
                disabled={loading}
                style={{ marginTop: 10 }}
              />
            )}
          </div>

          {/* Loading Spinner */}
          {loading && (
            <div style={{ textAlign: 'center', padding: 20 }}>
              <Spinner size={SpinnerSize.medium} label="Loading..." />
            </div>
          )}

          {/* Command Bar */}
          {selectedListId && !loading && (
            <CommandBar items={this.getCommandBarItems()} />
          )}

          {/* Subscriptions List */}
          {selectedListId && subscriptions.length > 0 && !loading && (
            <div>
              <Text variant="large" style={{ marginBottom: 10 }}>
                Webhook Subscriptions ({subscriptions.length})
              </Text>
              <DetailsList
                items={subscriptions}
                columns={this.getColumns()}
                selectionMode={SelectionMode.none}
                setKey="subscriptions"
              />
            </div>
          )}

          {selectedListId && subscriptions.length === 0 && !loading && (
            <MessageBar messageBarType={MessageBarType.info}>
              No webhook subscriptions found for this list.
            </MessageBar>
          )}
        </Stack>

        {/* Create Dialog */}
        <Dialog
          hidden={!showCreateDialog}
          onDismiss={() => this.setState({ showCreateDialog: false })}
          dialogContentProps={{
            type: DialogType.normal,
            title: 'Create Webhook Subscription'
          }}
          modalProps={{
            isBlocking: false
          }}
          minWidth={500}
        >
          <Stack tokens={stackTokens}>
            <TextField
              label="Notification URL"
              value={newSubscription.notificationUrl}
              onChange={(_, value) => this.onFieldChanged('notificationUrl', value || '')}
              placeholder="https://myapp.example.com/webhook"
              required
            />
            <TextField
              label="Expiration Date (ISO 8601)"
              value={newSubscription.expirationDateTime}
              onChange={(_, value) => this.onFieldChanged('expirationDateTime', value || '')}
              placeholder="2024-12-31T23:59:59.000Z"
              required
            />
            <TextField
              label="Client State (Optional)"
              value={newSubscription.clientState}
              onChange={(_, value) => this.onFieldChanged('clientState', value || '')}
              placeholder="Optional client state for validation"
            />
          </Stack>
          <DialogFooter>
            <PrimaryButton
              onClick={() => this.createSubscription()}
              text="Create"
              disabled={!newSubscription.notificationUrl || loading}
            />
            <DefaultButton
              onClick={() => this.setState({ showCreateDialog: false })}
              text="Cancel"
            />
          </DialogFooter>
        </Dialog>

        {/* Update Dialog */}
        <Dialog
          hidden={!showUpdateDialog}
          onDismiss={() => this.setState({ showUpdateDialog: false, selectedSubscription: undefined })}
          dialogContentProps={{
            type: DialogType.normal,
            title: 'Update Webhook Subscription'
          }}
          modalProps={{
            isBlocking: false
          }}
          minWidth={500}
        >
          {selectedSubscription && (
            <Stack tokens={stackTokens}>
              <TextField
                label="Subscription ID"
                value={selectedSubscription.id}
                disabled
              />
              <TextField
                label="Notification URL"
                value={selectedSubscription.notificationUrl}
                onChange={(_, value) => this.onSubscriptionFieldChanged('notificationUrl', value || '')}
                required
              />
              <TextField
                label="Expiration Date (ISO 8601)"
                value={selectedSubscription.expirationDateTime}
                onChange={(_, value) => this.onSubscriptionFieldChanged('expirationDateTime', value || '')}
                required
              />
              <TextField
                label="Client State"
                value={selectedSubscription.clientState || ''}
                onChange={(_, value) => this.onSubscriptionFieldChanged('clientState', value || '')}
              />
            </Stack>
          )}
          <DialogFooter>
            <PrimaryButton
              onClick={() => this.updateSubscription()}
              text="Update"
              disabled={loading}
            />
            <DefaultButton
              onClick={() => this.setState({ showUpdateDialog: false, selectedSubscription: undefined })}
              text="Cancel"
            />
          </DialogFooter>
        </Dialog>
      </section>
    );
  }
}
