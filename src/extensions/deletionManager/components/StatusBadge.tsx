import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { DeletionRequestStatus } from '../models/DeletionRequest';

const STATUS_DISPLAY: Record<DeletionRequestStatus, { label: string; icon: string }> = {
  PendingLevel1: { label: 'Pending approval (level 1)', icon: 'Clock' },
  PendingLevel2: { label: 'Pending approval (level 2)', icon: 'Clock' },
  Deleted: { label: 'Deleted', icon: 'Delete' },
  Rejected: { label: 'Rejected', icon: 'Cancel' },
  DeletionFailed: { label: 'Deletion failed', icon: 'ErrorBadge' }
};

export const StatusBadge: React.FC<{ status: DeletionRequestStatus }> = ({ status }) => {
  const display = STATUS_DISPLAY[status] || { label: status, icon: 'Unknown' };
  return (
    <span>
      <Icon iconName={display.icon} styles={{ root: { marginRight: 6 } }} aria-hidden="true" />
      {display.label}
    </span>
  );
};
