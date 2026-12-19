import React, { useEffect, useState } from "react";
import { Clock, RefreshCw } from "lucide-react";

export function formatElapsedClock(totalSeconds: number): string {
  const safe = Math.max(0, Math.floor(totalSeconds));
  const hours = Math.floor(safe / 3600);
  const minutes = Math.floor((safe % 3600) / 60);
  const seconds = safe % 60;
  const pad = (n: number) => String(n).padStart(2, "0");
  return hours > 0
    ? `${pad(hours)}:${pad(minutes)}:${pad(seconds)}`
    : `${pad(minutes)}:${pad(seconds)}`;
}

export function useElapsedClock(active: boolean): number {
  const [elapsedSeconds, setElapsedSeconds] = useState(0);

  useEffect(() => {
    if (!active) {
      setElapsedSeconds(0);
      return;
    }
    const startedAt = Date.now();
    setElapsedSeconds(0);
    const intervalId = window.setInterval(() => {
      setElapsedSeconds(Math.floor((Date.now() - startedAt) / 1000));
    }, 1000);
    return () => window.clearInterval(intervalId);
  }, [active]);

  return elapsedSeconds;
}

interface ActionClockBannerProps {
  active: boolean;
  label: string;
  detail?: string | null;
  className?: string;
}

export const ActionClockBanner: React.FC<ActionClockBannerProps> = ({
  active,
  label,
  detail,
  className = "",
}) => {
  const elapsedSeconds = useElapsedClock(active);
  if (!active) return null;

  return (
    <div
      role="status"
      aria-live="polite"
      className={`rounded-2xl border border-emerald-200 bg-emerald-50/90 px-4 py-3 flex flex-wrap items-center justify-between gap-2 text-xs text-emerald-950 ${className}`}
    >
      <div className="flex items-center gap-2.5 min-w-0">
        <RefreshCw className="w-4 h-4 animate-spin text-[#176b4d] shrink-0" />
        <div className="min-w-0">
          <div className="font-bold text-slate-900 truncate">{label}</div>
          {detail && <div className="text-[11px] text-emerald-900 truncate">{detail}</div>}
        </div>
      </div>
      <div className="inline-flex items-center gap-1.5 rounded-lg bg-white border border-emerald-200 px-2.5 py-1 font-mono-tabular font-bold text-[#176b4d] shrink-0">
        <Clock className="w-3.5 h-3.5 shrink-0" />
        <span>{formatElapsedClock(elapsedSeconds)}</span>
      </div>
    </div>
  );
};
