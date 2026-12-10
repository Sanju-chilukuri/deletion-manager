import * as React from 'react';
import { useState } from 'react';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { TextField } from '@fluentui/react/lib/TextField';
import { PrimaryButton, DefaultButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { Stack } from '@fluentui/react/lib/Stack';
import { ContentTarget } from '../models/ContentTarget';
import { DuplicateRequestError, IDeletionRequestService, ListNotConfiguredError } from '../services/DeletionRequestService';
import { FriendlyError, toFriendlyError } from '../utils/errorUtils';

export interface IDeletionRequestPanelProps {
  isOpen: boolean;
  onDismiss: () => void;
  targets: ContentTarget[];
  service: IDeletionRequestService;
}

interface ITargetResult {
  target: ContentTarget;
  error?: FriendlyError;
}

type SubmitState = 'idle' | 'submitting' | 'done';

export const DeletionRequestPanel: React.FC<IDeletionRequestPanelProps> = ({ isOpen, onDismiss, targets, service }) => {
  const [reason, setReason] = useState('');
  const [state, setState] = useState<SubmitState>('idle');
  const [results, setResults] = useState<ITargetResult[]>([]);

  const reset = (): void => {
    setReason('');
    setState('idle');
    setResults([]);
  };

  const handleDismiss = (): void => {
    reset();
    onDismiss();
  };

  const handleSubmit = async (): Promise<void> => {
    if (targets.length === 0 || !reason.trim() || state === 'submitting') {
      return;
    }
    setState('submitting');
    const trimmedReason = reason.trim();

    const settled = await Promise.all(
      targets.map(async (target): Promise<ITargetResult> => {
        try {
          await service.createRequest({ target, reason: trimmedReason });
          return { target };
        } catch (err) {
          const error =
            err instanceof ListNotConfiguredError || err instanceof DuplicateRequestError
              ? { message: err.message }
              : await toFriendlyError(err);
          return { target, error };
        }
      })
    );

    setResults(settled);
    setState('done');
  };

  const failureCount = results.filter((r) => r.error).length;

  return (
    <Panel
      isOpen={isOpen}
      onDismiss={handleDismiss}
      type={PanelType.medium}
      headerText={targets.length > 1 ? `Request deletion (${targets.length} items)` : 'Request deletion'}
      isLightDismiss={state !== 'submitting'}
    >
      {targets.length === 0 && <MessageBar messageBarType={MessageBarType.warning}>No item is selected.</MessageBar>}

      {targets.length > 0 && state !== 'done' && (
        <Stack tokens={{ childrenGap: 12 }}>
          <MessageBar messageBarType={MessageBarType.info}>
            Submitting this does not delete the content immediately. It creates
            {targets.length > 1 ? ` ${targets.length} separate requests` : ' a request'} for review, one per item.
          </MessageBar>

          <Stack tokens={{ childrenGap: 4 }}>
            {targets.map((target) => (
              <div key={`${target.listId}-${target.itemId}`}>
                <b>{target.name}</b> ({target.contentType}) — {target.listTitle}
              </div>
            ))}
          </Stack>

          <TextField
            label="Reason for deletion"
            required
            multiline
            rows={4}
            value={reason}
            onChange={(_e, newValue) => setReason(newValue || '')}
            disabled={state === 'submitting'}
          />

          <Stack horizontal tokens={{ childrenGap: 8 }}>
            <PrimaryButton
              text={state === 'submitting' ? 'Submitting...' : 'Submit request'}
              onClick={handleSubmit}
              disabled={!reason.trim() || state === 'submitting'}
            />
            <DefaultButton text="Cancel" onClick={handleDismiss} disabled={state === 'submitting'} />
            {state === 'submitting' && <Spinner label="Submitting..." />}
          </Stack>
        </Stack>
      )}

      {state === 'done' && (
        <Stack tokens={{ childrenGap: 12 }}>
          {failureCount === 0 ? (
            <MessageBar messageBarType={MessageBarType.success}>
              {results.length > 1 ? `All ${results.length} deletion requests were` : 'Your deletion request was'}{' '}
              submitted. No content was deleted. Track status in My deletion requests.
            </MessageBar>
          ) : (
            <MessageBar messageBarType={MessageBarType.warning}>
              {results.length - failureCount} of {results.length} requests submitted. {failureCount} failed — see
              below.
            </MessageBar>
          )}
          {failureCount > 0 && (
            <Stack tokens={{ childrenGap: 4 }}>
              {results
                .filter((r) => r.error)
                .map((r) => (
                  <MessageBar key={`${r.target.listId}-${r.target.itemId}`} messageBarType={MessageBarType.error}>
                    <b>{r.target.name}:</b> {r.error?.message}
                  </MessageBar>
                ))}
            </Stack>
          )}
          <DefaultButton text="Close" onClick={handleDismiss} />
        </Stack>
      )}
    </Panel>
  );
};
