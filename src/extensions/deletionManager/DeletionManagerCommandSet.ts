import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Log } from '@microsoft/sp-core-library';
import { SPHttpClient } from '@microsoft/sp-http';
import {
  BaseListViewCommandSet,
  type Command,
  type IListViewCommandSetExecuteEventParameters,
  type ListViewStateChangedEventArgs,
  type RowAccessor
} from '@microsoft/sp-listview-extensibility';
import { DeletionManagerRoot, IDeletionManagerRootHandle } from './components/DeletionManagerRoot';
import { DeletionRequestService, IDeletionRequestService } from './services/DeletionRequestService';
import { buildContentTarget } from './utils/contentTargetUtils';

export type IDeletionManagerCommandSetProperties = Record<string, never>;

const LOG_SOURCE: string = 'DeletionManagerCommandSet';
const REQUEST_COMMAND_ID = 'REQUEST_DELETION';
const DELETION_REQUESTS_COMMAND_ID = 'DELETION_REQUESTS';

export default class DeletionManagerCommandSet extends BaseListViewCommandSet<IDeletionManagerCommandSetProperties> {
  private service!: IDeletionRequestService;
  private mountNode: HTMLDivElement | undefined;
  private reactRoot: Root | undefined;
  private rootHandle: React.RefObject<IDeletionManagerRootHandle> = React.createRef();

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized DeletionManagerCommandSet');

    const spHttpClient = this.context.serviceScope.consume(SPHttpClient.serviceKey);
    const siteUrl = this.context.pageContext.web.absoluteUrl;
    const userEmail = this.context.pageContext.user.email;

    this.service = new DeletionRequestService(spHttpClient, siteUrl, userEmail);

    this._applyVisibility();
    this._hideNativeDeleteCommand();

    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
    this._mountReactRoot();
  }

  /**
   * Hides SharePoint's native "Delete" command (top command bar and the row-level "..." menu,
   * which share the same underlying command definition) via a CSS rule. This is a UI nudge only,
   * not a security boundary — anyone who can still reach delete some other way (Delete key,
   * version history, Recycle Bin, mobile app, REST/CSOM) isn't blocked by it, which is fine per
   * requirements. `data-automationid="deleteCommand"` is undocumented by Microsoft and could
   * change in a future SharePoint UI update; re-verify via DevTools if it stops working.
   */
  private _hideNativeDeleteCommand(): void {
    if (document.getElementById('deletion-manager-hide-delete')) {
      return;
    }
    const style = document.createElement('style');
    style.id = 'deletion-manager-hide-delete';
    style.textContent = '[data-automationid="deleteCommand"] { display: none !important; }';
    document.head.appendChild(style);
  }

  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    switch (event.itemId) {
      case REQUEST_COMMAND_ID: {
        const rows: readonly RowAccessor[] = event.selectedRows;
        const list = this.context.listView.list;
        if (rows.length === 0 || !list) {
          return;
        }
        const pageContext = {
          siteUrl: this.context.pageContext.web.absoluteUrl,
          webId: this.context.pageContext.web.id.toString()
        };
        const targets = rows.map((row) => buildContentTarget(row, list, pageContext));
        this.rootHandle.current?.openRequestPanel(targets);
        break;
      }
      case DELETION_REQUESTS_COMMAND_ID:
        this.rootHandle.current?.openMyRequestsPanel();
        break;
      default:
        throw new Error(`Unknown command: ${event.itemId}`);
    }
  }

  public onDispose(): void {
    this.reactRoot?.unmount();
    this.mountNode?.remove();
    this.mountNode = undefined;
    this.reactRoot = undefined;
    super.onDispose();
  }

  private _onListViewStateChanged = (args: ListViewStateChangedEventArgs): void => {
    this._applyVisibility();
    this.raiseOnChange();
  };

  /**
   * Mutually exclusive by selection, per request: with one or more items selected, show only
   * "Request deletion" (it submits one request per selected item); with nothing selected, show
   * only "Deletion requests" (My requests).
   */
  private _applyVisibility(): void {
    const requestCommand: Command = this.tryGetCommand(REQUEST_COMMAND_ID);
    const deletionRequestsCommand: Command = this.tryGetCommand(DELETION_REQUESTS_COMMAND_ID);
    const selectedCount = this.context.listView.selectedRows?.length || 0;

    if (requestCommand) {
      requestCommand.visible = selectedCount >= 1;
    }
    if (deletionRequestsCommand) {
      deletionRequestsCommand.visible = selectedCount === 0;
    }
  }

  private _mountReactRoot(): void {
    this.mountNode = document.createElement('div');
    this.mountNode.id = 'deletion-manager-root';
    document.body.appendChild(this.mountNode);

    this.reactRoot = createRoot(this.mountNode);
    this.reactRoot.render(React.createElement(DeletionManagerRoot, { service: this.service, ref: this.rootHandle }));
  }
}
