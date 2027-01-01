"use client";

import { useState } from "react";

export function Pill({
  children,
  tone = "default",
  testId,
}: {
  children: React.ReactNode;
  tone?: "default" | "ok" | "warn" | "block" | "gold";
  testId?: string;
}) {
  return <span className={`pill ${tone === "default" ? "" : tone}`} data-testid={testId}>{children}</span>;
}

export function Toggle({
  checked,
  onChange,
  label,
  testId,
}: {
  checked: boolean;
  onChange: (next: boolean) => void;
  label: string;
  testId: string;
}) {
  return (
    <div className="toggle">
      <span>{label}</span>
      <button
        type="button"
        className={`switch ${checked ? "on" : ""}`}
        role="switch"
        aria-checked={checked}
        data-testid={testId}
        onClick={() => onChange(!checked)}
      >
        <i />
      </button>
    </div>
  );
}

export function CopyButton({ value, label, testId }: { value: string; label: string; testId?: string }) {
  const [copied, setCopied] = useState(false);
  return (
    <button
      type="button"
      className="icon-btn"
      data-testid={testId}
      onClick={async () => {
        try {
          await navigator.clipboard.writeText(value);
          setCopied(true);
          setTimeout(() => setCopied(false), 1200);
        } catch {
          setCopied(false);
        }
      }}
    >
      {copied ? "Copied" : label}
    </button>
  );
}
