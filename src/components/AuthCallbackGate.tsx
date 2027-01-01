"use client";

import { useEffect, useState, type ReactNode } from "react";
import { completeAuthCallback } from "@/lib/msalAuth";

export function AuthCallbackGate({ children }: { children: ReactNode }) {
  const [phase, setPhase] = useState<"checking" | "callback" | "app" | "error">("checking");
  const [message, setMessage] = useState("Completing Microsoft sign-in…");

  useEffect(() => {
    let cancelled = false;
    void completeAuthCallback().then((result) => {
      if (cancelled) return;
      if (result.status === "none" || result.status === "redirect") {
        setPhase("app");
        return;
      }
      if (result.status === "error") {
        setMessage(result.message);
        setPhase("error");
        return;
      }
      setMessage("Microsoft sign-in is complete. This window can close.");
      setPhase("callback");
    }).catch((error: unknown) => {
      if (cancelled) return;
      setMessage(error instanceof Error ? error.message : "Microsoft sign-in failed.");
      setPhase("error");
    });
    return () => {
      cancelled = true;
    };
  }, []);

  if (phase === "app") return <>{children}</>;
  if (phase === "checking") return null;

  return (
    <main className="auth-callback" data-testid="auth-callback">
      <h1>Kapadia Law</h1>
      <p data-testid="auth-callback-message">{message}</p>
    </main>
  );
}
