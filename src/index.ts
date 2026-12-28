import { env } from "cloudflare:workers";

export default {
	fetch(): Response {
		return new Response(`Hello, zzeun's ${env.WORLD}!`);
	},
} satisfies ExportedHandler;
