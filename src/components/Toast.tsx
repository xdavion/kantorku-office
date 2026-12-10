import React from 'react';
import { CheckCircle2, AlertCircle, Info } from 'lucide-react';
import { ToastMessage } from '../types/office';

interface ToastProps {
  toast: ToastMessage | null;
}

export const Toast: React.FC<ToastProps> = ({ toast }) => {
  if (!toast) return null;

  const toneStyle =
    toast.tone === 'success'
      ? 'bg-slate-900 text-white border-emerald-500/40'
      : toast.tone === 'error'
        ? 'bg-red-700 text-white border-red-400/40'
        : 'bg-slate-900 text-white border-slate-700';

  const Icon =
    toast.tone === 'success'
      ? CheckCircle2
      : toast.tone === 'error'
        ? AlertCircle
        : Info;

  return (
    <div className="no-print fixed bottom-5 left-1/2 -translate-x-1/2 z-50 w-[calc(100%-2rem)] max-w-sm pointer-events-none">
      <div
        className={`flex items-center gap-2.5 px-4 py-3 rounded-2xl shadow-xl border text-sm font-medium ${toneStyle}`}
      >
        <Icon className="w-4 h-4 shrink-0" />
        <span className="leading-snug">{toast.text}</span>
      </div>
    </div>
  );
};
