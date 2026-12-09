import type { APIRoute } from "astro";

const NO_STORE_HEADERS = {
  "Cache-Control": "no-store"
};

function cfg() {
  const url = import.meta.env.APPS_SCRIPT_URL;
  const token = import.meta.env.APPS_SCRIPT_TOKEN;
  if (!url || !token) throw new Error("APPS_SCRIPT_URL / APPS_SCRIPT_TOKEN belum diisi.");
  return { url, token };
}

function errorResponse(status = 500) {
  return Response.json(
    { ok: false, error: "Backend request gagal." },
    { status, headers: NO_STORE_HEADERS }
  );
}

async function fetchAppsScript(url: string, token: string, payload: Record<string, unknown>) {
  const target = new URL(url);
  target.searchParams.delete("token");

  const response = await fetch(target.toString(), {
    method: "POST",
    redirect: "follow",
    cache: "no-store",
    headers: { "Content-Type": "text/plain;charset=utf-8" },
    body: JSON.stringify({ ...payload, token })
  });

  return new Response(await response.text(), {
    status: response.ok ? 200 : 502,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      ...NO_STORE_HEADERS
    }
  });
}

// GET hanya untuk membaca data. Link dari situs lain ikut membawa cookie
// login, jadi aksi yang mengubah data wajib lewat POST.
const READ_ONLY_ACTIONS = new Set(["bootstrap", "agenda"]);

export const GET: APIRoute = async ({ url }) => {
  try {
    const c = cfg();
    const payload: Record<string, unknown> = {};

    url.searchParams.forEach((value, key) => {
      if (key !== "token") payload[key] = value;
    });

    if (!payload.action) payload.action = "bootstrap";

    if (!READ_ONLY_ACTIONS.has(String(payload.action))) {
      return errorResponse(405);
    }

    return await fetchAppsScript(c.url, c.token, payload);
  } catch {
    return errorResponse();
  }
};

export const POST: APIRoute = async ({ request }) => {
  try {
    // Tolak POST yang dikirim dari situs lain (browser mengisi header ini sendiri).
    if (request.headers.get("sec-fetch-site") === "cross-site") {
      return errorResponse(403);
    }

    const c = cfg();
    const body = await request.json();

    if (!body || typeof body !== "object" || Array.isArray(body)) {
      return errorResponse(400);
    }

    const payload = { ...body } as Record<string, unknown>;
    delete payload.token;

    return await fetchAppsScript(c.url, c.token, payload);
  } catch {
    return errorResponse();
  }
};
