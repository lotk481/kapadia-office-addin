"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import { readRecentMatters, searchMatters } from "@/lib/matterSearch";
import type { Matter } from "@/lib/types";

export function MatterSearch({
  matters,
  selectedNumber,
  reason,
  onPick,
  onClear,
  detectedNumber,
  onUseDetected,
  focusSearch,
}: {
  matters: Matter[];
  selectedNumber: string;
  reason: string;
  onPick: (number: string) => void;
  onClear: () => void;
  detectedNumber?: string;
  onUseDetected?: () => void;
  focusSearch?: boolean;
}) {
  const [query, setQuery] = useState("");
  const inputRef = useRef<HTMLInputElement>(null);
  useEffect(() => {
    if (focusSearch) inputRef.current?.focus();
  }, [focusSearch]);
  const results = useMemo(() => searchMatters(query, matters), [query, matters]);
  const recent = readRecentMatters()
    .map((number) => matters.find((matter) => matter.number === number))
    .filter((matter): matter is Matter => Boolean(matter));

  return (
    <div className="stack" data-testid="matter-search">
      <label className="field">Search matters
        <input
          ref={inputRef}
          data-testid="matter-search-input"
          type="search"
          value={query}
          placeholder="Matter number, client, address, or opposing party"
          onChange={(event) => setQuery(event.target.value)}
        />
      </label>
      {query.trim() && (
        <div data-testid="matter-search-results">
          {results.length === 0 && <p className="muted">No matter matched that search.</p>}
          {results.map((matter) => (
            <button
              key={`${matter.site}-${matter.number}`}
              type="button"
              className="mail-item"
              data-testid={`matter-hit-${matter.number}`}
              onClick={() => {
                onPick(matter.number);
                setQuery("");
              }}
            >
              <div className="subject">{matter.number} — {matter.title}</div>
              <small>{matter.fields.clientNames} · {matter.fields.propertyAddress}</small>
            </button>
          ))}
        </div>
      )}
      {recent.length > 0 && !query.trim() && (
        <div data-testid="matter-recent">
          <p className="muted">Recent matters</p>
          <div className="row">
            {recent.map((matter) => (
              <button key={matter.number} type="button" className="chip-btn" onClick={() => onPick(matter.number)}>
                {matter.number}
              </button>
            ))}
          </div>
        </div>
      )}
      <div className="row">
        <button className="btn secondary" data-testid="matter-change" type="button" onClick={() => setQuery("")}>Change matter</button>
        <button className="btn secondary" data-testid="matter-clear" type="button" onClick={onClear}>Clear</button>
      </div>
      <p className="muted" data-testid="matter-detect-reason">
        {selectedNumber ? reason || `Matter ${selectedNumber} is selected.` : "No matter detected"}
      </p>
      {!selectedNumber && detectedNumber && onUseDetected && (
        <button className="btn secondary" data-testid="matter-use-detected" type="button" onClick={onUseDetected}>
          Use detected matter ({detectedNumber})
        </button>
      )}
    </div>
  );
}
