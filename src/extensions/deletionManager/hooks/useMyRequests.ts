import { useEffect, useState } from 'react';
import { IDeletionRequestService, ListNotConfiguredError } from '../services/DeletionRequestService';
import { DeletionRequestSummary } from '../models/DeletionRequest';
import { FriendlyError, toFriendlyError } from '../utils/errorUtils';

export interface IUseMyRequestsResult {
  loading: boolean;
  notConfigured: boolean;
  error: FriendlyError | undefined;
  requests: DeletionRequestSummary[];
  reload: () => void;
}

export function useMyRequests(service: IDeletionRequestService): IUseMyRequestsResult {
  const [loading, setLoading] = useState(true);
  const [notConfigured, setNotConfigured] = useState(false);
  const [error, setError] = useState<FriendlyError | undefined>(undefined);
  const [requests, setRequests] = useState<DeletionRequestSummary[]>([]);
  const [version, setVersion] = useState(0);

  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    setError(undefined);
    setNotConfigured(false);

    const load = async (): Promise<void> => {
      try {
        const result = await service.getMyRequests();
        if (!cancelled) {
          setRequests(result);
        }
      } catch (err) {
        if (cancelled) {
          return;
        }
        if (err instanceof ListNotConfiguredError) {
          setNotConfigured(true);
        } else {
          setError(await toFriendlyError(err));
        }
      } finally {
        if (!cancelled) {
          setLoading(false);
        }
      }
    };

    load().catch(() => {
      /* all rejections are handled inside load() */
    });

    return () => {
      cancelled = true;
    };
  }, [service, version]);

  return { loading, notConfigured, error, requests, reload: () => setVersion((v) => v + 1) };
}
