import { bindings, defineConfig } from "cf/config";

/**
 * Secret-like files were detected but not read or migrated: .dev.vars. Only `secrets.required` entries are migrated.
 * @see https://developers.cloudflare.com/workers/configuration/secrets/
 */

export default defineConfig({
	worker: {
		name: "aprende-excel",
		compatibilityDate: "2026-11-01",
		compatibilityFlags: [
			"nodejs_compat",
		],
		entrypoint: "api/entries/workers.ts",
		observability: {
			enabled: true,
		},
		assets: {
			notFoundHandling: "single-page-application",
		},
		// Dominio personalizado dentro de la misma zona que alapar.jorjoso.dev.
		domains: ["aprendeexcel.jorjoso.dev"],
		env: {
			AI: bindings.ai({}),
			// Neon directo: no hace falta Hyperdrive. Los valores se suben con --secrets-file en CI.
			DATABASE_URL: bindings.secret(),
			ADMIN_SECRET: bindings.secret(),
			// Alternativa opcional para más adelante:
			// HYPERDRIVE: bindings.hyperdrive({ id: "<id-de-hyperdrive>" }),
		},
	},
});
