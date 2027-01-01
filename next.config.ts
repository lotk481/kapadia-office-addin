import type { NextConfig } from "next";

// Static export for GitHub Pages (https://lotk481.github.io/kapadia-office-addin/).
const basePath = process.env.ADDIN_BASE_PATH ?? "/kapadia-office-addin";

const nextConfig: NextConfig = {
  output: "export",
  basePath,
  assetPrefix: basePath || undefined,
  trailingSlash: true,
  images: { unoptimized: true },
  env: { NEXT_PUBLIC_BASE_PATH: basePath },
};

export default nextConfig;
