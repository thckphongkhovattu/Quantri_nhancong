export async function onRequestPost({ request, env }) {
  try {
    const r = await fetch(env.GAS_URL, { method: 'POST', body: await request.text() });
    return Response.json(await r.json());
  } catch {
    return Response.json({ error: 'Không kết nối được Apps Script. Kiểm tra GAS_URL và quyền triển khai.' });
  }
}
