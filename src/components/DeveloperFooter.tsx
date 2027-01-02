import React from 'react';
import { getAppInfo, isNativeAndroid, openExternalUrl } from '../bridge/nativeBridge';

interface DeveloperFooterProps {
  dark: boolean;
  versionName?: string;
  compact?: boolean;
}

const GITHUB_URL = 'https://github.com/xdavion';

const GitHubMark: React.FC<{ className?: string }> = ({ className = 'w-3.5 h-3.5' }) => (
  <svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true" className={className}>
    <path d="M12 2C6.477 2 2 6.484 2 12.017c0 4.425 2.865 8.18 6.839 9.504.5.092.682-.217.682-.483 0-.237-.008-.868-.013-1.703-2.782.605-3.369-1.343-3.369-1.343-.454-1.158-1.11-1.466-1.11-1.466-.908-.62.069-.608.069-.608 1.003.07 1.53 1.032 1.53 1.032.892 1.53 2.341 1.088 2.91.832.092-.647.35-1.088.636-1.338-2.22-.253-4.555-1.113-4.555-4.951 0-1.093.39-1.988 1.029-2.688-.103-.253-.446-1.272.098-2.65 0 0 .84-.27 2.75 1.026A9.564 9.564 0 0 1 12 6.844a9.59 9.59 0 0 1 2.504.337c1.909-1.296 2.747-1.027 2.747-1.027.546 1.379.202 2.398.1 2.651.64.7 1.028 1.595 1.028 2.688 0 3.848-2.339 4.695-4.566 4.943.359.309.678.92.678 1.855 0 1.338-.012 2.419-.012 2.747 0 .268.18.58.688.482A10.02 10.02 0 0 0 22 12.017C22 6.484 17.522 2 12 2Z" />
  </svg>
);

export const DeveloperFooter: React.FC<DeveloperFooterProps> = ({
  dark,
  versionName,
  compact = false,
}) => {
  const ver = versionName || getAppInfo().versionName;

  const handleGithubClick = (e: React.MouseEvent<HTMLAnchorElement>) => {
    if (isNativeAndroid()) {
      e.preventDefault();
      openExternalUrl(GITHUB_URL);
    }
  };

  return (
    <footer
      aria-label="Kredit pengembang"
      className={`rounded-2xl border transition ${
        compact ? 'px-3.5 py-3' : 'px-4 py-3.5'
      } ${
        dark
          ? 'bg-slate-900/90 border-slate-800 text-slate-100'
          : 'bg-white border-slate-200 text-slate-900 shadow-xs'
      }`}
    >
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <img
            src="./xdavion-avatar.png"
            alt="Avatar xdavion"
            width={compact ? 36 : 40}
            height={compact ? 36 : 40}
            loading="lazy"
            className={`${
              compact ? 'w-9 h-9' : 'w-10 h-10'
            } rounded-full object-cover shrink-0 ring-2 ${
              dark ? 'ring-emerald-400/50 bg-slate-800' : 'ring-emerald-600/35 bg-slate-100'
            }`}
          />
          <div className="min-w-0">
            <p className="text-xs font-bold tracking-tight truncate">
              Developed by <span className={dark ? 'text-emerald-400' : 'text-emerald-700'}>xdavion</span>
            </p>
            <p className={`text-[11px] font-medium truncate mt-0.5 ${dark ? 'text-slate-400' : 'text-slate-500'}`}>
              MIT License • v{ver}
            </p>
          </div>
        </div>

        <a
          href={GITHUB_URL}
          target="_blank"
          rel="noopener noreferrer"
          onClick={handleGithubClick}
          className={`min-h-[36px] px-3 py-1.5 rounded-full border text-xs font-bold inline-flex items-center gap-1.5 shrink-0 transition active:scale-[0.98] ${
            dark
              ? 'bg-slate-800 border-slate-700 text-slate-100 hover:bg-slate-700'
              : 'bg-slate-900 border-slate-900 text-white hover:bg-slate-800'
          }`}
        >
          <GitHubMark className="w-3.5 h-3.5 shrink-0" />
          <span>Find on GitHub ↗</span>
        </a>
      </div>
    </footer>
  );
};
