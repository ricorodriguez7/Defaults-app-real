'use client';

import { ReactNode, useCallback, useEffect, useMemo, useRef, useState } from 'react';

export default function VirtualizedList<T>({
  items,
  getKey,
  renderItem,
  className = '',
  estimateSize = 64,
  overscan = 8,
  empty,
}: {
  items: T[];
  getKey: (item: T) => string;
  renderItem: (item: T, index: number) => ReactNode;
  className?: string;
  estimateSize?: number;
  overscan?: number;
  empty?: ReactNode;
}) {
  const containerRef = useRef<HTMLDivElement>(null);
  const measuredSizes = useRef(new Map<string, number>());
  const observers = useRef(new Map<string, ResizeObserver>());
  const [viewport, setViewport] = useState({ top: 0, height: 640 });
  const [, setMeasureVersion] = useState(0);
  const sizes = useMemo(() => items.map((item) => measuredSizes.current.get(getKey(item)) ?? estimateSize), [items, getKey, estimateSize]);
  const positions = useMemo(() => {
    const values: number[] = [];
    let offset = 0;
    for (const size of sizes) {
      values.push(offset);
      offset += size;
    }
    return { values, total: offset };
  }, [sizes]);

  const viewportTop = Math.min(viewport.top, Math.max(0, positions.total - viewport.height));
  const visibleStart = positions.values.findIndex((position, index) =>
    position + sizes[index] >= viewportTop,
  );
  const start = Math.max(0, (visibleStart < 0 ? items.length : visibleStart) - overscan);
  let end = start;
  while (end < items.length && positions.values[end] < viewportTop + viewport.height) end += 1;
  end = Math.min(items.length, end + overscan);

  const updateViewport = useCallback(() => {
    const element = containerRef.current;
    if (element) setViewport({ top: element.scrollTop, height: element.clientHeight });
  }, []);

  useEffect(() => {
    const element = containerRef.current;
    if (!element) return;
    const observer = new ResizeObserver(updateViewport);
    observer.observe(element);
    updateViewport();
    return () => observer.disconnect();
  }, [updateViewport]);

  if (!items.length) return <>{empty}</>;

  return <div ref={containerRef} onScroll={updateViewport} className={`overflow-auto ${className}`}>
    <div style={{ height: positions.total, position: 'relative' }}>
      {items.slice(start, end).map((item, offset) => {
        const index = start + offset;
        const key = getKey(item);
        return <div
          key={key}
          ref={(element) => {
            observers.current.get(key)?.disconnect();
            observers.current.delete(key);
            if (!element) return;
            const measure = () => {
              const height = element.getBoundingClientRect().height;
              if (height > 0 && measuredSizes.current.get(key) !== height) {
                measuredSizes.current.set(key, height);
                setMeasureVersion((version) => version + 1);
              }
            };
            const observer = new ResizeObserver(measure);
            observers.current.set(key, observer);
            observer.observe(element);
            measure();
          }}
          style={{ position: 'absolute', insetInline: 0, top: positions.values[index] }}
        >{renderItem(item, index)}</div>;
      })}
    </div>
  </div>;
}
