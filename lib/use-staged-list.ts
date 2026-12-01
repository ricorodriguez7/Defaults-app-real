'use client';

import { useCallback, useEffect, useRef, useState } from 'react';

export type StagedPage<T> = {
  items: T[];
  nextCursor: string | null;
  total: number;
  meta?: Record<string, unknown>;
};

type StagedListState<T> = {
  items: T[];
  total: number;
  meta: Record<string, unknown>;
  loading: boolean;
  loadingMore: boolean;
  error: 'first' | 'more' | null;
  errorMessage: string;
  retry: () => void;
  refresh: () => void;
};

async function fetchPage<T>(url: string, cursor: string | null, signal: AbortSignal, limit: number) {
  const parsed = new URL(url, window.location.origin);
  parsed.searchParams.set('limit', String(limit));
  if (cursor) parsed.searchParams.set('cursor', cursor);
  else parsed.searchParams.delete('cursor');

  const response = await fetch(parsed, { cache: 'no-store', signal });
  const contentType = response.headers.get('content-type') ?? '';
  if (!contentType.toLowerCase().includes('application/json')) {
    throw new Error('The server returned an unexpected response.');
  }
  const result = await response.json();
  if (!response.ok) throw new Error(result.error || result.message || `Request failed (${response.status}).`);
  if (!Array.isArray(result.items) || typeof result.total !== 'number') {
    throw new Error('The server returned an invalid list response.');
  }
  return result as StagedPage<T>;
}

async function fetchWithRetry<T>(url: string, cursor: string | null, signal: AbortSignal, limit: number) {
  let lastError: unknown;
  for (let attempt = 0; attempt < 3; attempt += 1) {
    if (signal.aborted) throw new DOMException('Request cancelled.', 'AbortError');
    try {
      return await fetchPage<T>(url, cursor, signal, limit);
    } catch (error) {
      if (signal.aborted || (error instanceof DOMException && error.name === 'AbortError')) throw error;
      lastError = error;
      if (attempt < 2) await new Promise((resolve) => window.setTimeout(resolve, 200 * (attempt + 1)));
    }
  }
  throw lastError instanceof Error ? lastError : new Error('Unable to load list data.');
}

function rowId<T>(item: T) {
  const value = item as { id?: unknown; rollNo?: unknown; eventId?: unknown };
  return String(value.id ?? value.rollNo ?? value.eventId ?? '');
}

export function useStagedList<T>(url: string, enabled = true, initialLimit = 50, batchLimit = 200): StagedListState<T> {
  const [items, setItems] = useState<T[]>([]);
  const [total, setTotal] = useState(0);
  const [meta, setMeta] = useState<Record<string, unknown>>({});
  const [loading, setLoading] = useState(false);
  const [loadingMore, setLoadingMore] = useState(false);
  const [error, setError] = useState<'first' | 'more' | null>(null);
  const [errorMessage, setErrorMessage] = useState('');
  const [requestVersion, setRequestVersion] = useState(0);
  const [retryVersion, setRetryVersion] = useState(0);
  const cursorRef = useRef<string | null>(null);
  const retryMoreRef = useRef<(() => Promise<void>) | null>(null);
  const generationRef = useRef(0);

  const refresh = useCallback(() => setRequestVersion((value) => value + 1), []);
  const retry = useCallback(() => {
    if (error === 'more' && retryMoreRef.current) {
      setError(null);
      setErrorMessage('');
      setRetryVersion((value) => value + 1);
      return;
    }
    setRequestVersion((value) => value + 1);
  }, [error]);

  useEffect(() => {
    const generation = generationRef.current + 1;
    generationRef.current = generation;
    if (!enabled) {
      setLoading(false);
      setLoadingMore(false);
      return;
    }
    const controller = new AbortController();
    setItems([]);
    setTotal(0);
    setMeta({});
    setError(null);
    setErrorMessage('');
    setLoading(true);
    cursorRef.current = null;
    retryMoreRef.current = null;

    void fetchWithRetry<T>(url, null, controller.signal, initialLimit)
      .then((firstPage) => {
        if (generationRef.current !== generation || controller.signal.aborted) return;
        const deduped = new Map(firstPage.items.map((item) => [rowId(item), item]));
        setItems(Array.from(deduped.values()));
        setTotal(firstPage.total);
        setMeta(firstPage.meta ?? {});
        cursorRef.current = firstPage.nextCursor;
        setLoading(false);
      })
      .catch((caught) => {
        if (generationRef.current !== generation || controller.signal.aborted) return;
        setError('first');
        setErrorMessage(caught instanceof Error ? caught.message : 'Unable to load list data.');
        setLoading(false);
      });

    return () => {
      controller.abort();
      generationRef.current += 1;
    };
  }, [url, enabled, initialLimit, requestVersion]);

  useEffect(() => {
    if (!enabled || loading || error || !cursorRef.current) return;
    const controller = new AbortController();
    const generation = generationRef.current;
    setLoadingMore(true);
    const currentUrl = url;
    const loadMore = async () => {
      const page = await fetchWithRetry<T>(currentUrl, cursorRef.current, controller.signal, batchLimit);
      if (generationRef.current !== generation || controller.signal.aborted) return;
      setItems((current) => {
        const merged = new Map(current.map((item) => [rowId(item), item]));
        for (const item of page.items) merged.set(rowId(item), item);
        return Array.from(merged.values());
      });
      setTotal(page.total);
      if (page.meta) setMeta(page.meta);
      cursorRef.current = page.nextCursor;
      setError(null);
    };
    retryMoreRef.current = loadMore;
    void loadMore()
      .catch((caught) => {
        if (generationRef.current === generation && !controller.signal.aborted) {
          setError('more');
          setErrorMessage(caught instanceof Error ? caught.message : 'Unable to load more list data.');
        }
      })
      .finally(() => {
        if (generationRef.current === generation && !controller.signal.aborted) setLoadingMore(false);
      });
    return () => controller.abort();
  }, [url, enabled, loading, error, batchLimit, retryVersion, items.length]);

  return { items, total, meta, loading, loadingMore, error, errorMessage, retry, refresh };
}
