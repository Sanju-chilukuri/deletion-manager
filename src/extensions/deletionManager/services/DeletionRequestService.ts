import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';
import { ContentTarget } from '../models/ContentTarget';
import { DeletionRequestCreate, DeletionRequestStatus, DeletionRequestSummary } from '../models/DeletionRequest';

const LOG_SOURCE = 'DeletionRequestService';
const REQUEST_LIST_TITLE = 'DeletionAuditLog';
// SharePoint's reserved "System Account" user id. Libraries/lists auto-created by a site
// template (the common case - e.g. the default "Documents" library on a new site) have this as
// their Author, not a real person, so it can never be a meaningful Level 1 approver.
const SYSTEM_ACCOUNT_ID = 1073741823;

// This project compiles to ES5 (see tsconfig-base.json), where `extends Error` silently breaks
// the prototype chain - `instanceof` on these subclasses would always be false without this fix.
export class ListNotConfiguredError extends Error {
  constructor() {
    super('Deletion request tracking has not been configured on this site.');
    this.name = 'ListNotConfiguredError';
    Object.setPrototypeOf(this, ListNotConfiguredError.prototype);
  }
}

export class DuplicateRequestError extends Error {
  constructor(public readonly existingRequesterEmail: string) {
    super(`A deletion request for this item is already in progress (requested by ${existingRequesterEmail}).`);
    this.name = 'DuplicateRequestError';
    Object.setPrototypeOf(this, DuplicateRequestError.prototype);
  }
}

export interface IDeletionRequestService {
  createRequest(input: DeletionRequestCreate): Promise<string>;
  getMyRequests(): Promise<DeletionRequestSummary[]>;
}

interface IRequestListItem {
  Id: number;
  Title: string;
  RequestId: string;
  DMContentType: string;
  WorkflowStatus: string;
  SubmittedAt: string;
  Modified: string;
}

interface IListOwnerInfo {
  ownerEmail?: string;
  libraryUrl?: string;
}

/**
 * Submits a deletion request and writes it to DeletionAuditLog. The item is never hidden, moved or
 * otherwise touched — it stays completely normal and visible to everyone until an admin actually
 * approves its permanent deletion. This service only creates the row; a Power Automate flow
 * (triggered on item creation, see docs/powerautomate-approval-flow.md) owns the entire approval
 * chain and every notification from here on - this class has no email-sending or approval-URL
 * responsibilities of its own.
 *
 * Normally Level 1 approval goes to whoever created the specific file/folder/list item being
 * requested for deletion (its own `Author`, not the library/list's). Two cases skip straight to
 * Level 2 instead (site owners), computed here at submission time so the flow can see it's already
 * resolved: content auto-created by the system (bulk-imported, provisioned by a script, etc.),
 * whose Author is SharePoint's System Account rather than a real person; and requests where the
 * requester IS the item's author — there's no point asking someone to approve their own deletion.
 * Either case also records a plain-language reason in `Level1Comment` so the audit trail (and the
 * flow's auto-approval notification email) can explain why no one was asked.
 */
export class DeletionRequestService implements IDeletionRequestService {
  constructor(
    private spHttpClient: SPHttpClient,
    private siteUrl: string,
    private requesterEmail: string
  ) {}

  public async createRequest(input: DeletionRequestCreate): Promise<string> {
    const listEndpoint = await this.getListEndpointOrThrow();
    const requestId = this.generateRequestId();
    const target: ContentTarget = input.target;

    const existingRequester = await this.findInProgressRequester(listEndpoint, target);
    if (existingRequester) {
      throw new DuplicateRequestError(existingRequester);
    }

    const ownerInfo = await this.resolveItemAuthor(target);

    const isSelfAuthored = !!ownerInfo.ownerEmail && ownerInfo.ownerEmail.toLowerCase() === this.requesterEmail.toLowerCase();
    const skipToLevel2 = !ownerInfo.ownerEmail || isSelfAuthored;
    const level2Emails = skipToLevel2 ? await this.resolveSiteOwnerEmails(this.siteUrl) : [];
    const autoApprovalReason = isSelfAuthored
      ? 'Auto-approved: requester is the item\'s own author.'
      : skipToLevel2
        ? 'Auto-approved: content has no real author on record (system-created); no Level 1 approval needed.'
        : '';

    const body = {
      Title: target.name,
      RequestId: requestId,
      DMContentType: target.contentType,
      SourceSiteUrl: target.siteUrl,
      SourceWebId: target.webId,
      SourceListId: target.listId,
      SourceItemId: target.itemId,
      SourceUniqueId: target.uniqueId || '',
      OriginalPath: target.serverRelativeUrl || '',
      LibraryUrl: ownerInfo.libraryUrl || '',
      DeletionReason: input.reason,
      RequestedByEmail: this.requesterEmail,
      WorkflowStatus: (skipToLevel2 ? 'PendingLevel2' : 'PendingLevel1') as DeletionRequestStatus,
      Level1ApproverEmail: ownerInfo.ownerEmail || '',
      Level1Status: skipToLevel2 ? 'Approved' : 'Pending',
      Level1Comment: autoApprovalReason,
      Level2ApproverEmail: skipToLevel2 ? level2Emails.join('; ') : '',
      Level2Status: 'Pending',
      SubmittedAt: new Date().toISOString()
    };

    const response: SPHttpClientResponse = await this.spHttpClient.post(
      `${listEndpoint}/items`,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          'odata-version': ''
        },
        body: JSON.stringify(body)
      }
    );

    if (!response.ok) {
      throw response;
    }

    return requestId;
  }

  public async getMyRequests(): Promise<DeletionRequestSummary[]> {
    const listEndpoint = await this.getListEndpointOrThrow();

    const select = '$select=Id,Title,RequestId,DMContentType,WorkflowStatus,SubmittedAt,Modified';
    const filter = `$filter=RequestedByEmail eq '${this.requesterEmail}'`;
    const orderBy = '$orderby=SubmittedAt desc';
    const response: SPHttpClientResponse = await this.spHttpClient.get(
      `${listEndpoint}/items?${select}&${filter}&${orderBy}&$top=200`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata' } }
    );

    if (!response.ok) {
      throw response;
    }

    const json: { value: IRequestListItem[] } = await response.json();
    return json.value.map((item) => ({
      requestId: item.RequestId,
      title: item.Title,
      contentType: item.DMContentType as DeletionRequestSummary['contentType'],
      status: item.WorkflowStatus as DeletionRequestStatus,
      submittedAt: item.SubmittedAt,
      modifiedAt: item.Modified
    }));
  }

  private generateRequestId(): string {
    return `DR-${Date.now()}-${Math.floor(Math.random() * 10000)}`;
  }

  /**
   * Looks up who created the specific file/folder/list item being requested for deletion (its own
   * Author, not the containing list/library's), plus the library's default view URL for the
   * email's "open the list/library" link. Runs against the source's own site, which may differ
   * from the site hosting this list. Never throws: a missing/unresolvable author just triggers
   * the Level 2 fallback, not a failed submission.
   */
  private async resolveItemAuthor(target: ContentTarget): Promise<IListOwnerInfo> {
    try {
      const [itemResponse, listResponse] = await Promise.all([
        this.spHttpClient.get(
          `${target.siteUrl}/_api/web/lists(guid'${target.listId}')/items(${target.itemId})?$select=Author/Id&$expand=Author`,
          SPHttpClient.configurations.v1,
          { headers: { Accept: 'application/json;odata=nometadata' } }
        ),
        this.spHttpClient.get(
          `${target.siteUrl}/_api/web/lists(guid'${target.listId}')?$select=DefaultViewUrl`,
          SPHttpClient.configurations.v1,
          { headers: { Accept: 'application/json;odata=nometadata' } }
        )
      ]);

      const siteOrigin = new URL(target.siteUrl).origin;
      let libraryUrl: string | undefined;
      if (listResponse.ok) {
        const listJson: { DefaultViewUrl?: string } = await listResponse.json();
        libraryUrl = listJson.DefaultViewUrl ? `${siteOrigin}${listJson.DefaultViewUrl}` : undefined;
      }

      if (!itemResponse.ok) {
        return { libraryUrl };
      }
      const itemJson: { Author?: { Id?: number } } = await itemResponse.json();
      if (!itemJson.Author?.Id || itemJson.Author.Id === SYSTEM_ACCOUNT_ID) {
        return { libraryUrl };
      }
      return { ownerEmail: await this.resolveUserEmail(target.siteUrl, itemJson.Author.Id), libraryUrl };
    } catch (err) {
      Log.error(LOG_SOURCE, err as Error);
      return {};
    }
  }

  /**
   * Resolves the author's email via a separate `getuserbyid` call rather than projecting
   * `Author/EMail` directly - that projection is a known SharePoint REST quirk that can come back
   * empty even for a real, mail-enabled account. Falls back to UserPrincipalName, then to parsing
   * the email out of LoginName (e.g. "i:0#.f|membership|user@contoso.onmicrosoft.com") for
   * accounts whose other fields aren't populated.
   */
  private async resolveUserEmail(siteUrl: string, userId: number): Promise<string | undefined> {
    try {
      const endpoint = `${siteUrl}/_api/web/getuserbyid(${userId})?$select=Email,UserPrincipalName,LoginName`;
      const response = await this.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata' }
      });
      if (!response.ok) {
        return undefined;
      }
      const json: { Email?: string; UserPrincipalName?: string; LoginName?: string } = await response.json();
      if (json.Email) {
        return json.Email;
      }
      if (json.UserPrincipalName) {
        return json.UserPrincipalName;
      }
      const loginNameEmail = json.LoginName?.split('|').pop();
      return loginNameEmail?.includes('@') ? loginNameEmail : undefined;
    } catch (err) {
      Log.error(LOG_SOURCE, err as Error);
      return undefined;
    }
  }

  private async resolveSiteOwnerEmails(siteUrl: string): Promise<string[]> {
    try {
      const endpoint = `${siteUrl}/_api/web/associatedownergroup/users?$select=Email,UserPrincipalName,LoginName`;
      const response = await this.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata' }
      });
      if (!response.ok) {
        return [];
      }
      const json: { value: { Email?: string; UserPrincipalName?: string; LoginName?: string }[] } = await response.json();
      return json.value
        .map((u) => u.Email || u.UserPrincipalName || u.LoginName?.split('|').pop())
        .filter((email): email is string => !!email && email.includes('@'));
    } catch (err) {
      Log.error(LOG_SOURCE, err as Error);
      return [];
    }
  }

  /**
   * Checks for an already-pending request on this exact item (same list + item id), regardless of
   * who submitted it - relies on DeletionAuditLog's ReadSecurity being open to all users, since
   * this would otherwise only ever see the current user's own rows. Not atomic: two users
   * submitting at nearly the same moment can both pass this check before either row exists, so a
   * rare duplicate is still possible - acceptable for this POC's scale.
   */
  private async findInProgressRequester(listEndpoint: string, target: ContentTarget): Promise<string | undefined> {
    const filter =
      `$filter=SourceListId eq '${target.listId}' and SourceItemId eq ${target.itemId} and ` +
      `(WorkflowStatus eq 'PendingLevel1' or WorkflowStatus eq 'PendingLevel2')`;
    const response = await this.spHttpClient.get(
      `${listEndpoint}/items?${filter}&$select=RequestedByEmail&$top=1`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata' } }
    );
    if (!response.ok) {
      // Fail open: if we can't check, don't block submission over it.
      Log.error(LOG_SOURCE, new Error(`In-progress check failed with status ${response.status}`));
      return undefined;
    }
    const json: { value: { RequestedByEmail: string }[] } = await response.json();
    return json.value[0]?.RequestedByEmail;
  }

  private async getListEndpointOrThrow(): Promise<string> {
    const endpoint = `${this.siteUrl}/_api/web/lists/getbytitle('${REQUEST_LIST_TITLE}')`;
    const response = await this.spHttpClient.get(`${endpoint}?$select=Id`, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata' }
    });

    if (response.status === 404) {
      throw new ListNotConfiguredError();
    }
    if (!response.ok) {
      throw response;
    }

    return endpoint;
  }
}
