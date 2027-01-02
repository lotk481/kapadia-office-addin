import type { Metadata } from "next";
import { OfficeScript } from "@/components/OfficeScript";
import { StaticApiShim } from "@/components/StaticApiShim";
import "./globals.css";

export const metadata: Metadata = {
  title: "Kapadia Law Office Add-in",
  description:
    "Outlook and Word tools for Law Offices of Tejas S. Kapadia, PC: matter context, filing, templates, clauses, and closing checks.",
};

const staleBundleGuard = `
(function () {
  window.addEventListener("error", function (event) {
    var target = event.target;
    if (!target || target.tagName !== "SCRIPT") return;
    var src = target.src || "";
    if (src.indexOf("/_next/static/") === -1) return;
    try {
      if (sessionStorage.getItem("kapadia.bundleReload")) return;
      sessionStorage.setItem("kapadia.bundleReload", "1");
    } catch (e) {}
    var url = new URL(window.location.href);
    url.searchParams.set("v", String(Date.now()));
    window.location.replace(url.toString());
  }, true);
})();
`;

const historyGuard = `
(function () {
  var pushState = history.pushState.bind(history);
  var replaceState = history.replaceState.bind(history);
  window.__kapadiaHistory = { pushState: pushState, replaceState: replaceState };
  setInterval(function () {
    if (typeof history.pushState !== "function") history.pushState = pushState;
    if (typeof history.replaceState !== "function") history.replaceState = replaceState;
  }, 200);
})();
`;

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en" data-theme="light" style={{ colorScheme: "light" }}>
      <head>
        <meta httpEquiv="Cache-Control" content="no-cache, no-store, must-revalidate" />
        <meta httpEquiv="Pragma" content="no-cache" />
        <meta httpEquiv="Expires" content="0" />
        <script dangerouslySetInnerHTML={{ __html: staleBundleGuard }} />
        <script dangerouslySetInnerHTML={{ __html: historyGuard }} />
        <link rel="icon" href={`${process.env.NEXT_PUBLIC_BASE_PATH ?? ""}/icons/icon-32.png`} />
      </head>
      <body>
        <StaticApiShim />
        <OfficeScript />
        {children}
      </body>
    </html>
  );
}
