import * as React from 'react';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { DetailsList, DetailsListLayoutMode, IColumn, SelectionMode } from '@fluentui/react/lib/DetailsList';
import { IDeletionRequestService } from '../services/DeletionRequestService';
import { useMyRequests } from '../hooks/useMyRequests';
import { StatusBadge } from './StatusBadge';
import { DeletionRequestSummary } from '../models/DeletionRequest';

export interface IMyRequestsPanelProps {
  isOpen: boolean;
  onDismiss: () => void;
  service: IDeletionRequestService;
}

const COLUMNS: IColumn[] = [
  { key: 'title', name: 'Content', fieldName: 'title', minWidth: 140, maxWidth: 220, isResizable: true },
  { key: 'contentType', name: 'Type', fieldName: 'contentType', minWidth: 70, maxWidth: 80 },
  {
    key: 'status',
    name: 'Status',
    minWidth: 160,
    maxWidth: 200,
    onRender: (item: DeletionRequestSummary) => <StatusBadge status={item.status} />
  },
  {
    key: 'submittedAt',
    name: 'Submitted',
    minWidth: 120,
    maxWidth: 140,
    onRender: (item: DeletionRequestSummary) => new Date(item.submittedAt).toLocaleString()
  }
];

export const MyRequestsPanel: React.FC<IMyRequestsPanelProps> = ({ isOpen, onDismiss, service }) => {
  const { loading, notConfigured, error, requests, reload } = useMyRequests(service);

  React.useEffect(() => {
    if (isOpen) {
      reload();
    }
  }, [isOpen]);

  return (
    <Panel isOpen={isOpen} onDismiss={onDismiss} type={PanelType.medium} headerText="My deletion requests" isLightDismiss>
      {loading && <Spinner label="Loading your requests..." />}
      {!loading && notConfigured && (
        <MessageBar messageBarType={MessageBarType.warning}>
          Deletion request tracking has not been configured on this site.
        </MessageBar>
      )}
      {!loading && error && <MessageBar messageBarType={MessageBarType.error}>{error.message}</MessageBar>}
      {!loading && !notConfigured && !error && requests.length === 0 && (
        <MessageBar messageBarType={MessageBarType.info}>You have not submitted any deletion requests.</MessageBar>
      )}
      {!loading && !notConfigured && !error && requests.length > 0 && (
        <DetailsList
          items={requests}
          columns={COLUMNS}
          layoutMode={DetailsListLayoutMode.justified}
          selectionMode={SelectionMode.none}
          getKey={(item: DeletionRequestSummary) => item.requestId}
        />
      )}
    </Panel>
  );
};
