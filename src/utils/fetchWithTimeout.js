export const REQUEST_TIMEOUT_MS = 60_000;

export const DEFAULT_TIMEOUT_MESSAGE =
  'Quá thời gian chờ (60 giây). Yêu cầu đã bị hủy, vui lòng kiểm tra mạng hoặc thử lại sau.';

export function isTimeoutError(err) {
  return Boolean(
    err && (err.code === 'REQUEST_TIMEOUT' || err.name === 'TimeoutError'),
  );
}

/**
 * Bọc fetch với AbortController để tự động hủy request khi quá timeoutMs (mặc định 60 giây).
 */
export async function fetchWithTimeout(
  url,
  options = {},
  {
    timeoutMs = REQUEST_TIMEOUT_MS,
    timeoutMessage = DEFAULT_TIMEOUT_MESSAGE,
    fetchImpl = fetch,
  } = {},
) {
  const effectiveTimeout =
    Number.isFinite(timeoutMs) && timeoutMs > 0
      ? timeoutMs
      : REQUEST_TIMEOUT_MS;

  const controller = new AbortController();
  const externalSignal = options.signal;
  let didTimeout = false;
  let timerId = null;

  const onExternalAbort = () => {
    controller.abort(externalSignal?.reason);
  };

  if (externalSignal) {
    if (externalSignal.aborted) {
      controller.abort(externalSignal.reason);
    } else {
      externalSignal.addEventListener('abort', onExternalAbort, { once: true });
    }
  }

  timerId = setTimeout(() => {
    didTimeout = true;
    const timeoutErr = new Error(timeoutMessage);
    timeoutErr.name = 'TimeoutError';
    timeoutErr.code = 'REQUEST_TIMEOUT';
    controller.abort(timeoutErr);
  }, effectiveTimeout);

  try {
    return await fetchImpl(url, {
      ...options,
      signal: controller.signal,
    });
  } catch (err) {
    if (didTimeout) {
      const timeoutErr = new Error(timeoutMessage);
      timeoutErr.name = 'TimeoutError';
      timeoutErr.code = 'REQUEST_TIMEOUT';
      timeoutErr.cause = err;
      throw timeoutErr;
    }
    throw err;
  } finally {
    if (timerId !== null) {
      clearTimeout(timerId);
    }
    if (externalSignal) {
      externalSignal.removeEventListener('abort', onExternalAbort);
    }
  }
}
