/** @format */

import { resolve } from "node:path";
import { defineConfig } from "vite";
import { getHttpsServerOptions } from "office-addin-dev-certs";

export default defineConfig(async ({ command }) => {
	let https: { key: Buffer; cert: Buffer; ca: Buffer } | undefined;

	if (command === "serve") {
		try {
			https = await getHttpsServerOptions();
		} catch {
			console.warn(
				"[WordTeX] Dev HTTPS certs not found yet. Run `pnpm certs` before sideloading in Word.",
			);
		}
	}

	return {
		server: {
			port: 3000,
			strictPort: true,
			https,
		},
		build: {
			outDir: "dist",
			sourcemap: true,
			rollupOptions: {
				input: {
					main: resolve(__dirname, "index.html"),
					feedback: resolve(__dirname, "feedback.html"),
					privacy: resolve(__dirname, "privacy.html"),
				},
			},
		},
	};
});
