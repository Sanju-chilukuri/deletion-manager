export interface FriendlyError {
  message: string;
  retryAfterSeconds?: number;
  correlationId?: string;
}

interface IResponseLike {
  status: number;
  headers: { get(name: string): string | undefined };
}

function isResponseLike(error: unknown): error is IResponseLike {
  return (
    typeof error === 'object' &&
    error !== null &&
    typeof (error as IResponseLike).status === 'number' &&
    typeof (error as IResponseLike).headers?.get === 'function'
  );
}

/**
 * Maps a SharePoint REST response (SPHttpClientResponse, or any thrown Response-like
 * object) to a user-facing message. Never surfaces tokens, raw headers or response
 * bodies to the UI. Checked structurally because SPHttpClientResponse implements the
 * Response interface rather than extending the global Response class.
 */
export async function toFriendlyError(error: unknown): Promise<FriendlyError> {
  if (isResponseLike(error)) {
    const correlationId = error.headers.get('SPRequestGuid') || undefined;
    const retryAfter = error.headers.get('Retry-After');
    const retryAfterSeconds = retryAfter ? Number(retryAfter) : undefined;

    switch (error.status) {
      case 403:
        return { message: 'You do not have permission to view this content.', correlationId };
      case 404:
        return { message: 'This item may have been moved or deleted.', correlationId };
      case 409:
        return { message: 'This item has changed since it was loaded. Please refresh and try again.', correlationId };
      case 429:
        return {
          message: 'SharePoint is temporarily throttling requests. Please try again.',
          retryAfterSeconds,
          correlationId
        };
      default:
        if (error.status >= 500) {
          return { message: 'SharePoint is temporarily unavailable. Please try again.', correlationId };
        }
        return { message: 'Your request could not be submitted. No content was deleted.', correlationId };
    }
  }

  return { message: 'Your request could not be submitted. No content was deleted.' };
}
