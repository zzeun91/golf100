import { page } from "./page";

export default {
	fetch(): Response {
		return new Response(page, {
			headers: { "Content-Type": "text/html; charset=utf-8" },
		});
	},
} satisfies ExportedHandler;
