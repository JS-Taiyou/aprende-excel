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
			// Hyperdrive evita reutilizar sockets TCP entre solicitudes del Worker y gestiona el pooling de Neon.
			HYPERDRIVE: bindings.hyperdrive({ id: "96c795ba08be419d8ee2b38f030c1031" }),
			// Respaldo opcional para pruebas; Node local sigue usando esta URL directamente.
			DATABASE_URL: bindings.secret(),
			ADMIN_SECRET: bindings.secret(),
		},
	},
});
