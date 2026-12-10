import React, { useEffect, useRef } from 'react';
import { ZoomIn, ZoomOut } from 'lucide-react';

interface UsePinchZoomOptions {
  ref: React.RefObject<HTMLElement | null>;
  zoom: number;
  setZoom: React.Dispatch<React.SetStateAction<number>>;
  min?: number;
  max?: number;
}

export function usePinchZoom({
  ref,
  zoom,
  setZoom,
  min = 40,
  max = 200,
}: UsePinchZoomOptions): void {
  const zoomRef = useRef(zoom);
  zoomRef.current = zoom;

  useEffect(() => {
    const el = ref.current;
    if (!el) return;

    let startDist = 0;
    let startZoom = zoomRef.current;

    const getDistance = (touches: TouchList): number => {
      const dx = touches[0].clientX - touches[1].clientX;
      const dy = touches[0].clientY - touches[1].clientY;
      return Math.hypot(dx, dy);
    };

    const onTouchStart = (e: TouchEvent) => {
      if (e.touches.length === 2) {
        startDist = getDistance(e.touches);
        startZoom = zoomRef.current;
      }
    };

    const onTouchMove = (e: TouchEvent) => {
      if (e.touches.length === 2 && startDist > 0) {
        e.preventDefault();
        const dist = getDistance(e.touches);
        const ratio = dist / startDist;
        const next = Math.round(Math.max(min, Math.min(max, startZoom * ratio)));
        setZoom(next);
      }
    };

    const onTouchEnd = (e: TouchEvent) => {
      if (e.touches.length < 2) {
        startDist = 0;
      }
    };

    el.addEventListener('touchstart', onTouchStart, { passive: true });
    el.addEventListener('touchmove', onTouchMove, { passive: false });
    el.addEventListener('touchend', onTouchEnd, { passive: true });
    el.addEventListener('touchcancel', onTouchEnd, { passive: true });

    return () => {
      el.removeEventListener('touchstart', onTouchStart);
      el.removeEventListener('touchmove', onTouchMove);
      el.removeEventListener('touchend', onTouchEnd);
      el.removeEventListener('touchcancel', onTouchEnd);
    };
  }, [ref, setZoom, min, max]);
}

interface ZoomControlsProps {
  zoom: number;
  min?: number;
  max?: number;
  step?: number;
  onChange: (next: number) => void;
  dark?: boolean;
}

export const ZoomControls: React.FC<ZoomControlsProps> = ({
  zoom,
  min = 40,
  max = 200,
  step = 10,
  onChange,
  dark = false,
}) => {
  const btnClass = dark
    ? 'min-w-[40px] min-h-[40px] rounded-xl bg-white/15 active:bg-white/25 text-white flex items-center justify-center disabled:opacity-35'
    : 'min-w-[40px] min-h-[40px] rounded-xl bg-slate-100 active:bg-slate-200 text-slate-800 border border-slate-200 flex items-center justify-center disabled:opacity-35';
  const textClass = dark
    ? 'text-xs font-bold text-white min-w-[48px] min-h-[40px] text-center px-1.5 rounded-lg active:bg-white/15'
    : 'text-xs font-bold text-slate-800 min-w-[48px] min-h-[40px] text-center px-1.5 rounded-lg active:bg-slate-100';

  return (
    <div className="flex items-center gap-1 shrink-0">
      <button
        type="button"
        aria-label="Zoom Out"
        disabled={zoom <= min}
        onClick={() => onChange(Math.max(min, zoom - step))}
        className={btnClass}
      >
        <ZoomOut className="w-4 h-4" aria-hidden="true" />
      </button>
      <button
        type="button"
        aria-label="Reset Zoom ke 100%"
        onClick={() => onChange(100)}
        className={textClass}
        title="Ketuk untuk reset ke 100%"
      >
        {zoom}%
      </button>
      <button
        type="button"
        aria-label="Zoom In"
        disabled={zoom >= max}
        onClick={() => onChange(Math.min(max, zoom + step))}
        className={btnClass}
      >
        <ZoomIn className="w-4 h-4" aria-hidden="true" />
      </button>
    </div>
  );
};
