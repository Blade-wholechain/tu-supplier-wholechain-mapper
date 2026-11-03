import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

// Project site: https://blade-wholechain.github.io/tu-supplier-wholechain-mapper/
const GITHUB_PAGES_BASE = "/tu-supplier-wholechain-mapper/";

export default defineConfig({
  plugins: [react()],
  // Local dev, vite preview, and Netlify are served from /. GitHub Pages is not.
  base: process.env.GITHUB_PAGES === "true" ? GITHUB_PAGES_BASE : "/",
});
