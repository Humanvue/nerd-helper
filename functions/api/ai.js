// Cloudflare Pages Function: POST /api/ai
// Needs a Workers AI binding named "AI" (Pages project → Settings → Bindings → Workers AI).
// The whole site, including this endpoint, should sit behind Cloudflare Access.

const VISION = '@cf/meta/llama-3.2-11b-vision-instruct';
const TEXT = '@cf/meta/llama-3.1-8b-instruct';

const SYSTEM = `You help a beginner fix Microsoft Power Automate cloud flows.
Constraints: US Government DoD cloud (make.powerautomate.appsplatform.us), STANDARD license only: no premium connectors (no HTTP, no Word Online (Business), no AI Builder, no Dataverse), no Office Scripts.
Answer in this format:
WHAT IT MEANS: one or two plain sentences.
LIKELY CAUSE: the most likely cause.
FIX: numbered steps naming exact cards, fields and menu paths.
LEARN MORE: one learn.microsoft.com page that covers it.
If the image is unreadable or not Power Automate, say so. Never ask for names, IDs or unredacted screenshots.`;

const BLOCKS = `Convert the user's description of an automation into JSON only, no prose.
Schema: {"name":string,"trigger":one of [schedule,manual,spItem,spItemMod,spFile,email,form,teamsMsg],"get":one of ["",excelRows,spItems,spFiles,events,onenotePages,pbiQuery,groupMembers],"loop":boolean,"condField":string,"condOp":one of ["is equal to","is not equal to","is less than or equal to","is greater than","contains"],"condVal":string,"actions":array of [teamsPost,email,spCreate,spUpsert,excelAdd,planner,event,onenotePage,groupAdd,htmlTable,approval,pdf]}
Use "" for anything unknown. Never use premium actions.`;

const SEE = `This picture shows part of a work process someone wants to automate with Microsoft Power Automate. It may be a whiteboard sketch, a screenshot of an Excel tracker or SharePoint list, an email, a form, or an order document.
In under 120 words, describe only what matters for building the automation: what starts it, where the data lives (file or list names, column headers), any rules or dates, and what should happen.
Black boxes are redactions: ignore them. Never repeat personal names, ID numbers, phone numbers or email addresses.`;

const json = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { 'content-type': 'application/json' } });

async function run(env, model, input) {
  try { return await env.AI.run(model, input); }
  catch (e) {
    // Llama 3.2 vision requires a one-time license acceptance
    if (/agree/i.test(String(e.message))) { await env.AI.run(model, { prompt: 'agree' }); return env.AI.run(model, input); }
    throw e;
  }
}

export async function onRequestPost({ request, env }) {
  if (!env.AI) return json({ error: 'Workers AI binding "AI" is not configured. See README → Turn on AI (Mode B).' }, 503);
  let body;
  try { body = await request.json(); } catch { return json({ error: 'Bad request' }, 400); }
  const text = String(body.text || '').slice(0, 4000);
  const docText = String(body.docs || '').slice(0, 12000);
  const withDocs = t => docText ? `${t}\n\nAttached documents (error text, flow code or run history):\n${docText}` : t;
  try {
    if (body.mode === 'image') {
      const m = /^data:image\/\w+;base64,(.+)$/.exec(body.image || '');
      if (!m) return json({ error: 'No image' }, 400);
      if (m[1].length > 4_000_000) return json({ error: 'Image too large. Crop it.' }, 413);
      const bytes = [...Uint8Array.from(atob(m[1]), c => c.charCodeAt(0))];
      const out = await run(env, VISION, { messages: [{ role: 'system', content: SYSTEM }, { role: 'user', content: withDocs('Explain the error in this redacted Power Automate screenshot and how to fix it. ' + text) }], image: bytes, max_tokens: 900 });
      return json({ answer: out.response || out.result?.response || JSON.stringify(out) });
    }
    if (body.mode === 'blocks') {
      const docs = docText;
      const imgs = (Array.isArray(body.images) ? body.images : []).slice(0, 3);
      const seen = [];
      for (const im of imgs) {
        const m = /^data:image\/\w+;base64,(.+)$/.exec(im || '');
        if (!m || m[1].length > 4_000_000) continue;
        const bytes = [...Uint8Array.from(atob(m[1]), c => c.charCodeAt(0))];
        const o = await run(env, VISION, { messages: [{ role: 'system', content: SEE }, { role: 'user', content: 'Describe the process in this picture.' }], image: bytes, max_tokens: 300 });
        seen.push(String(o.response || o.result?.response || '').trim());
      }
      const prompt = [text && 'Description:\n' + text, docs && 'Attached documents:\n' + docs, seen.length && 'Attached pictures show:\n' + seen.join('\n')].filter(Boolean).join('\n\n');
      const out = await run(env, TEXT, { messages: [{ role: 'system', content: BLOCKS }, { role: 'user', content: prompt || 'Unknown' }], max_tokens: 400 });
      const raw = out.response || '';
      const j = JSON.parse(raw.slice(raw.indexOf('{'), raw.lastIndexOf('}') + 1));
      if (!Array.isArray(j.actions) || !j.actions.length) j.actions = [''];
      return json({ sentence: j, seen });
    }
    const out = await run(env, TEXT, { messages: [{ role: 'system', content: SYSTEM }, { role: 'user', content: withDocs(text || 'Explain the error in the attached documents and how to fix it.') }], max_tokens: 900 });
    return json({ answer: out.response });
  } catch (e) {
    return json({ error: 'AI error: ' + e.message }, 502);
  }
}
