import { handleApiRequest } from "./api";
import { page } from "./page";

export default {
	async fetch(request: Request, env: Env): Promise<Response> {
		const url = new URL(request.url);
		if (url.pathname.startsWith("/api/")) {
			return handleApiRequest(request, env.DB);
		}
		if (request.method !== "GET") {
			return new Response("Method Not Allowed", {
				status: 405,
				headers: { Allow: "GET" },
			});
		}
		return new Response(page, {
			headers: { "Content-Type": "text/html; charset=utf-8" },
		});
	},
} satisfies ExportedHandler<Env>;

interface Env {
	DB: D1Database;
}
