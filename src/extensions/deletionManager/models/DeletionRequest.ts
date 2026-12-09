import { ContentTarget, ContentType } from './ContentTarget';

export type DeletionRequestStatus = 'PendingLevel1' | 'PendingLevel2' | 'Rejected' | 'Deleted' | 'DeletionFailed';

export type ApprovalDecision = 'Pending' | 'Approved' | 'Declined';

export interface DeletionRequestCreate {
  target: ContentTarget;
  reason: string;
}

export interface DeletionRequestSummary {
  requestId: string;
  title: string;
  contentType: ContentType;
  status: DeletionRequestStatus;
  submittedAt: string;
  modifiedAt?: string;
}
