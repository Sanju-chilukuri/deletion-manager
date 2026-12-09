import * as React from 'react';
import { useState } from 'react';
import { ContentTarget } from '../models/ContentTarget';
import { IDeletionRequestService } from '../services/DeletionRequestService';
import { DeletionRequestPanel } from './DeletionRequestPanel';
import { MyRequestsPanel } from './MyRequestsPanel';

export type DeletionManagerPanelMode = 'request' | 'myRequests' | 'closed';

export interface IDeletionManagerRootProps {
  service: IDeletionRequestService;
}

export interface IDeletionManagerRootHandle {
  openRequestPanel: (targets: ContentTarget[]) => void;
  openMyRequestsPanel: () => void;
}

export const DeletionManagerRoot = React.forwardRef<IDeletionManagerRootHandle, IDeletionManagerRootProps>(
  ({ service }, ref) => {
    const [mode, setMode] = useState<DeletionManagerPanelMode>('closed');
    const [targets, setTargets] = useState<ContentTarget[]>([]);

    React.useImperativeHandle(ref, () => ({
      openRequestPanel: (newTargets: ContentTarget[]) => {
        setTargets(newTargets);
        setMode('request');
      },
      openMyRequestsPanel: () => setMode('myRequests')
    }));

    return (
      <>
        <DeletionRequestPanel
          isOpen={mode === 'request'}
          onDismiss={() => setMode('closed')}
          targets={targets}
          service={service}
        />
        <MyRequestsPanel isOpen={mode === 'myRequests'} onDismiss={() => setMode('closed')} service={service} />
      </>
    );
  }
);

DeletionManagerRoot.displayName = 'DeletionManagerRoot';
