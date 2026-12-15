import React, { useEffect, useRef } from 'react';
import { ChevronDown, ChevronUp, Search, X } from 'lucide-react';
import { useSheetStore } from '../../store/useSheetStore';

export const SearchBar: React.FC = () => {
  const inputRef = useRef<HTMLInputElement>(null);

  const searchOpen = useSheetStore((s) => s.searchOpen);
  const searchQuery = useSheetStore((s) => s.searchQuery);
  const searchCaseSensitive = useSheetStore((s) => s.searchCaseSensitive);
  const searchScope = useSheetStore((s) => s.searchScope);
  const searchResults = useSheetStore((s) => s.searchResults);
  const activeSearchIndex = useSheetStore((s) => s.activeSearchIndex);

  const setSearchOpen = useSheetStore((s) => s.setSearchOpen);
  const setSearchQuery = useSheetStore((s) => s.setSearchQuery);
  const setSearchCaseSensitive = useSheetStore((s) => s.setSearchCaseSensitive);
  const setSearchScope = useSheetStore((s) => s.setSearchScope);
  const navigateSearch = useSheetStore((s) => s.navigateSearch);

  useEffect(() => {
    if (searchOpen) {
      inputRef.current?.focus();
      inputRef.current?.select();
    }
  }, [searchOpen]);

  if (!searchOpen) return null;

  return (
    <div className="no-print fixed top-24 right-4 z-40 flex flex-wrap items-center gap-1.5 rounded-lg border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] p-2 shadow-xl">
      <div className="relative flex items-center">
        <Search className="pointer-events-none absolute left-2 h-3.5 w-3.5 text-[var(--sv-text-muted)]" />
        <input
          ref={inputRef}
          type="text"
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              navigateSearch(e.shiftKey ? -1 : 1);
            } else if (e.key === 'Escape') {
              setSearchOpen(false);
            }
          }}
          placeholder="Find in cells or formulas..."
          className="w-52 rounded border border-[var(--sv-border)] bg-[var(--sv-bg)] py-1 pr-2 pl-7 text-xs text-[var(--sv-text)] outline-none focus:border-emerald-500"
        />
      </div>

      {/* Case-sensitive toggle */}
      <button
        type="button"
        onClick={() => setSearchCaseSensitive(!searchCaseSensitive)}
        title="Case sensitive"
        className={`rounded border px-1.5 py-1 font-mono text-[11px] font-semibold transition-colors ${
          searchCaseSensitive
            ? 'border-emerald-500 bg-emerald-500/15 text-emerald-600 dark:text-emerald-400'
            : 'border-[var(--sv-border)] text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)]'
        }`}
      >
        Aa
      </button>

      {/* Scope toggle */}
      <select
        value={searchScope}
        onChange={(e) => setSearchScope(e.target.value as 'current' | 'all')}
        aria-label="Search scope"
        className="rounded border border-[var(--sv-border)] bg-[var(--sv-bg)] px-1.5 py-1 text-[11px] text-[var(--sv-text)] outline-none"
      >
        <option value="current">This Sheet</option>
        <option value="all">All Sheets</option>
      </select>

      {/* Match counter */}
      <span className="min-w-[48px] text-center text-[11px] text-[var(--sv-text-muted)]">
        {searchQuery.trim()
          ? searchResults.length > 0
            ? `${activeSearchIndex + 1} / ${searchResults.length}`
            : '0 / 0'
          : ''}
      </span>

      <button
        type="button"
        onClick={() => navigateSearch(-1)}
        disabled={searchResults.length === 0}
        title="Previous match (Shift+Enter)"
        className="rounded p-1 text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)] disabled:opacity-40"
      >
        <ChevronUp className="h-3.5 w-3.5" />
      </button>

      <button
        type="button"
        onClick={() => navigateSearch(1)}
        disabled={searchResults.length === 0}
        title="Next match (Enter)"
        className="rounded p-1 text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)] disabled:opacity-40"
      >
        <ChevronDown className="h-3.5 w-3.5" />
      </button>

      <button
        type="button"
        onClick={() => setSearchOpen(false)}
        title="Close search (Esc)"
        className="rounded p-1 text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
      >
        <X className="h-3.5 w-3.5" />
      </button>
    </div>
  );
};
