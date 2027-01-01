"use client";

import { useEffect } from "react";

declare global {
  interface Window {
    __kapadiaHistory?: {
      pushState: History["pushState"];
      replaceState: History["replaceState"];
    };
  }
}

function restoreHistory() {
  const saved = window.__kapadiaHistory;
  if (!saved) return;
  if (typeof history.pushState !== "function") history.pushState = saved.pushState;
  if (typeof history.replaceState !== "function") history.replaceState = saved.replaceState;
}

export function OfficeScript() {
  useEffect(() => {
    window.__kapadiaHistory = {
      pushState: history.pushState.bind(history),
      replaceState: history.replaceState.bind(history),
    };
    const existing = document.querySelector<HTMLScriptElement>("script[data-kapadia-office]");
    if (existing) {
      restoreHistory();
      return;
    }
    const script = document.createElement("script");
    script.src = "https://appsforoffice.microsoft.com/lib/1/hosted/office.js";
    script.async = true;
    script.dataset.kapadiaOffice = "true";
    script.onload = () => restoreHistory();
    script.onerror = () => restoreHistory();
    document.head.appendChild(script);
    const timer = window.setInterval(restoreHistory, 250);
    const stop = window.setTimeout(() => window.clearInterval(timer), 4000);
    return () => {
      window.clearInterval(timer);
      window.clearTimeout(stop);
    };
  }, []);
  return null;
}
