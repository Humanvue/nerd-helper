var __defProp = Object.defineProperty;
var __name = (target, value) => __defProp(target, "name", { value, configurable: true });

// functions/api/ai.js
var VISION = "@cf/meta/llama-3.2-11b-vision-instruct";
var TEXT = "@cf/meta/llama-3.1-8b-instruct";
var SYSTEM = `You help a beginner fix Microsoft Power Automate cloud flows.
Constraints: US Government DoD cloud (make.powerautomate.appsplatform.us), STANDARD license only: no premium connectors (no HTTP, no Word Online (Business), no AI Builder, no Dataverse), no Office Scripts.
Answer in this format:
WHAT IT MEANS: one or two plain sentences.
LIKELY CAUSE: the most likely cause.
FIX: numbered steps naming exact cards, fields and menu paths.
LEARN MORE: one learn.microsoft.com page that covers it.
If the image is unreadable or not Power Automate, say so. Never ask for names, IDs or unredacted screenshots.`;
var BLOCKS = `Convert the user's description of an automation into JSON only, no prose.
Schema: {"name":string,"trigger":one of [schedule,manual,spItem,spItemMod,spFile,email,form,teamsMsg],"get":one of ["",excelRows,spItems,spFiles,events,onenotePages,pbiQuery,groupMembers],"loop":boolean,"condField":string,"condOp":one of ["is equal to","is not equal to","is less than or equal to","is greater than","contains"],"condVal":string,"actions":array of [teamsPost,email,spCreate,spUpsert,excelAdd,planner,event,onenotePage,groupAdd,htmlTable,approval,pdf]}
Use "" for anything unknown. Never use premium actions.`;
var json = /* @__PURE__ */ __name((o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { "content-type": "application/json" } }), "json");
async function run(env, model, input) {
  try {
    return await env.AI.run(model, input);
  } catch (e) {
    if (/agree/i.test(String(e.message))) {
      await env.AI.run(model, { prompt: "agree" });
      return env.AI.run(model, input);
    }
    throw e;
  }
}
__name(run, "run");
async function onRequestPost({ request, env }) {
  if (!env.AI) return json({ error: 'Workers AI binding "AI" is not configured. See README \u2192 Turn on AI (Mode B).' }, 503);
  let body;
  try {
    body = await request.json();
  } catch {
    return json({ error: "Bad request" }, 400);
  }
  const text = String(body.text || "").slice(0, 4e3);
  try {
    if (body.mode === "image") {
      const m = /^data:image\/\w+;base64,(.+)$/.exec(body.image || "");
      if (!m) return json({ error: "No image" }, 400);
      if (m[1].length > 4e6) return json({ error: "Image too large. Crop it." }, 413);
      const bytes = [...Uint8Array.from(atob(m[1]), (c) => c.charCodeAt(0))];
      const out2 = await run(env, VISION, { messages: [{ role: "system", content: SYSTEM }, { role: "user", content: "Explain the error in this redacted Power Automate screenshot and how to fix it. " + text }], image: bytes, max_tokens: 900 });
      return json({ answer: out2.response || out2.result?.response || JSON.stringify(out2) });
    }
    if (body.mode === "blocks") {
      const out2 = await run(env, TEXT, { messages: [{ role: "system", content: BLOCKS }, { role: "user", content: text }], max_tokens: 400 });
      const raw = out2.response || "";
      const j = JSON.parse(raw.slice(raw.indexOf("{"), raw.lastIndexOf("}") + 1));
      if (!Array.isArray(j.actions) || !j.actions.length) j.actions = [""];
      return json({ sentence: j });
    }
    const out = await run(env, TEXT, { messages: [{ role: "system", content: SYSTEM }, { role: "user", content: text }], max_tokens: 900 });
    return json({ answer: out.response });
  } catch (e) {
    return json({ error: "AI error: " + e.message }, 502);
  }
}
__name(onRequestPost, "onRequestPost");

// worker/index.js
var worker_default = {
  async fetch(request, env) {
    const { pathname } = new URL(request.url);
    if (pathname === "/api/ai") {
      if (request.method !== "POST") return new Response("Method not allowed", { status: 405 });
      return onRequestPost({ request, env });
    }
    return env.ASSETS.fetch(request);
  }
};

// ../../../tmp/claude-0/-home-user/7264bcdd-a299-5736-8186-44d771ab64e5/scratchpad/wr/node_modules/wrangler/templates/middleware/middleware-ensure-req-body-drained.ts
var drainBody = /* @__PURE__ */ __name(async (request, env, _ctx, middlewareCtx) => {
  try {
    return await middlewareCtx.next(request, env);
  } finally {
    try {
      if (request.body !== null && !request.bodyUsed) {
        const reader = request.body.getReader();
        while (!(await reader.read()).done) {
        }
      }
    } catch (e) {
      console.error("Failed to drain the unused request body.", e);
    }
  }
}, "drainBody");
var middleware_ensure_req_body_drained_default = drainBody;

// ../../../tmp/claude-0/-home-user/7264bcdd-a299-5736-8186-44d771ab64e5/scratchpad/wr/node_modules/wrangler/templates/middleware/middleware-miniflare3-json-error.ts
function reduceError(e) {
  return {
    name: e?.name,
    message: e?.message ?? String(e),
    stack: e?.stack,
    cause: e?.cause === void 0 ? void 0 : reduceError(e.cause)
  };
}
__name(reduceError, "reduceError");
var jsonError = /* @__PURE__ */ __name(async (request, env, _ctx, middlewareCtx) => {
  try {
    return await middlewareCtx.next(request, env);
  } catch (e) {
    const error = reduceError(e);
    const body = JSON.stringify(error);
    const headers = {
      "Content-Type": "application/json",
      "MF-Experimental-Error-Stack": "true"
    };
    const encoded = encodeURIComponent(body);
    if (encoded.length <= 8192) {
      headers["MF-Experimental-Error-Stack-Payload"] = encoded;
    }
    return new Response(body, { status: 500, headers });
  }
}, "jsonError");
var middleware_miniflare3_json_error_default = jsonError;

// .wrangler/tmp/bundle-WEXE4D/middleware-insertion-facade.js
var __INTERNAL_WRANGLER_MIDDLEWARE__ = [
  middleware_ensure_req_body_drained_default,
  middleware_miniflare3_json_error_default
];
var middleware_insertion_facade_default = worker_default;

// ../../../tmp/claude-0/-home-user/7264bcdd-a299-5736-8186-44d771ab64e5/scratchpad/wr/node_modules/wrangler/templates/middleware/common.ts
var __facade_middleware__ = [];
function __facade_register__(...args) {
  __facade_middleware__.push(...args.flat());
}
__name(__facade_register__, "__facade_register__");
function __facade_invokeChain__(request, env, ctx, dispatch, middlewareChain) {
  const [head, ...tail] = middlewareChain;
  const middlewareCtx = {
    dispatch,
    next(newRequest, newEnv) {
      return __facade_invokeChain__(newRequest, newEnv, ctx, dispatch, tail);
    }
  };
  return head(request, env, ctx, middlewareCtx);
}
__name(__facade_invokeChain__, "__facade_invokeChain__");
function __facade_invoke__(request, env, ctx, dispatch, finalMiddleware) {
  return __facade_invokeChain__(request, env, ctx, dispatch, [
    ...__facade_middleware__,
    finalMiddleware
  ]);
}
__name(__facade_invoke__, "__facade_invoke__");

// .wrangler/tmp/bundle-WEXE4D/middleware-loader.entry.ts
var __Facade_ScheduledController__ = class ___Facade_ScheduledController__ {
  constructor(scheduledTime, cron, noRetry) {
    this.scheduledTime = scheduledTime;
    this.cron = cron;
    this.#noRetry = noRetry;
  }
  scheduledTime;
  cron;
  static {
    __name(this, "__Facade_ScheduledController__");
  }
  #noRetry;
  noRetry() {
    if (!(this instanceof ___Facade_ScheduledController__)) {
      throw new TypeError("Illegal invocation");
    }
    this.#noRetry();
  }
};
function wrapExportedHandler(worker) {
  if (__INTERNAL_WRANGLER_MIDDLEWARE__ === void 0 || __INTERNAL_WRANGLER_MIDDLEWARE__.length === 0) {
    return worker;
  }
  for (const middleware of __INTERNAL_WRANGLER_MIDDLEWARE__) {
    __facade_register__(middleware);
  }
  const fetchDispatcher = /* @__PURE__ */ __name(function(request, env, ctx) {
    if (worker.fetch === void 0) {
      throw new Error("Handler does not export a fetch() function.");
    }
    return worker.fetch(request, env, ctx);
  }, "fetchDispatcher");
  return {
    ...worker,
    fetch(request, env, ctx) {
      const dispatcher = /* @__PURE__ */ __name(function(type, init) {
        if (type === "scheduled" && worker.scheduled !== void 0) {
          const controller = new __Facade_ScheduledController__(
            Date.now(),
            init.cron ?? "",
            () => {
            }
          );
          return worker.scheduled(controller, env, ctx);
        }
      }, "dispatcher");
      return __facade_invoke__(request, env, ctx, dispatcher, fetchDispatcher);
    }
  };
}
__name(wrapExportedHandler, "wrapExportedHandler");
function wrapWorkerEntrypoint(klass) {
  if (__INTERNAL_WRANGLER_MIDDLEWARE__ === void 0 || __INTERNAL_WRANGLER_MIDDLEWARE__.length === 0) {
    return klass;
  }
  for (const middleware of __INTERNAL_WRANGLER_MIDDLEWARE__) {
    __facade_register__(middleware);
  }
  return class extends klass {
    #fetchDispatcher = /* @__PURE__ */ __name((request, env, ctx) => {
      this.env = env;
      this.ctx = ctx;
      if (super.fetch === void 0) {
        throw new Error("Entrypoint class does not define a fetch() function.");
      }
      return super.fetch(request);
    }, "#fetchDispatcher");
    #dispatcher = /* @__PURE__ */ __name((type, init) => {
      if (type === "scheduled" && super.scheduled !== void 0) {
        const controller = new __Facade_ScheduledController__(
          Date.now(),
          init.cron ?? "",
          () => {
          }
        );
        return super.scheduled(controller);
      }
    }, "#dispatcher");
    fetch(request) {
      return __facade_invoke__(
        request,
        this.env,
        this.ctx,
        this.#dispatcher,
        this.#fetchDispatcher
      );
    }
  };
}
__name(wrapWorkerEntrypoint, "wrapWorkerEntrypoint");
var WRAPPED_ENTRY;
if (typeof middleware_insertion_facade_default === "object") {
  WRAPPED_ENTRY = wrapExportedHandler(middleware_insertion_facade_default);
} else if (typeof middleware_insertion_facade_default === "function") {
  WRAPPED_ENTRY = wrapWorkerEntrypoint(middleware_insertion_facade_default);
}
var middleware_loader_entry_default = WRAPPED_ENTRY;
export {
  __INTERNAL_WRANGLER_MIDDLEWARE__,
  middleware_loader_entry_default as default
};
//# sourceMappingURL=index.js.map
