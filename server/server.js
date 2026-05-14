import { createServer } from "node:http";
import { readFile, writeFile } from "node:fs/promises";
import { createReadStream } from "node:fs";
import { extname, join, normalize } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = join(fileURLToPath(new URL("..", import.meta.url)));
const publicDir = join(root, "public");
const dbPath = join(root, "data", "db.json");
const port = Number(process.env.PORT || 3000);

const mimeTypes = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".svg": "image/svg+xml"
};

async function readDb() {
  return JSON.parse(await readFile(dbPath, "utf8"));
}

async function writeDb(db) {
  await writeFile(dbPath, `${JSON.stringify(db, null, 2)}\n`, "utf8");
}

function sendJson(response, status, payload) {
  response.writeHead(status, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store"
  });
  response.end(JSON.stringify(payload));
}

function collectBody(request) {
  return new Promise((resolve, reject) => {
    let body = "";
    request.on("data", chunk => {
      body += chunk;
      if (body.length > 1_000_000) {
        request.destroy();
        reject(new Error("Request body is too large"));
      }
    });
    request.on("end", () => {
      try {
        resolve(body ? JSON.parse(body) : {});
      } catch {
        reject(new Error("Invalid JSON"));
      }
    });
    request.on("error", reject);
  });
}

function addDerivedData(db) {
  const usersById = Object.fromEntries(db.users.map(user => [user.id, user]));
  const eventsById = Object.fromEntries(db.events.map(event => [event.id, event]));
  const performancesById = Object.fromEntries(db.performances.map(performance => [performance.id, performance]));

  return {
    ...db,
    judges: db.users.filter(user => user.role === "judge"),
    performances: db.performances.map(performance => ({
      ...performance,
      participant: usersById[performance.participantId],
      event: eventsById[performance.eventId]
    })),
    feedbackRequests: db.feedbackRequests.map(item => ({
      ...item,
      participant: usersById[item.participantId],
      judge: usersById[item.judgeId],
      performance: performancesById[item.performanceId],
      event: eventsById[performancesById[item.performanceId]?.eventId]
    }))
  };
}

function validateRequest(payload, db) {
  const required = ["participantId", "judgeId", "performanceId"];
  const missing = required.filter(key => !payload[key]);
  if (missing.length) {
    return `Missing fields: ${missing.join(", ")}`;
  }

  const participant = db.users.find(user => user.id === payload.participantId && user.role === "participant");
  const judge = db.users.find(user => user.id === payload.judgeId && user.role === "judge");
  const performance = db.performances.find(item => item.id === payload.performanceId);

  if (!participant) return "Participant was not found";
  if (!judge) return "Judge was not found";
  if (!performance) return "Performance was not found";
  if (performance.participantId !== participant.id) return "Performance does not belong to participant";
  if (performance.videoStatus !== "active") return "Video is not available for feedback";

  return null;
}

async function handleApi(request, response, url) {
  const db = await readDb();

  if (request.method === "GET" && url.pathname === "/api/bootstrap") {
    sendJson(response, 200, addDerivedData(db));
    return;
  }

  if (request.method === "POST" && url.pathname === "/api/feedback-requests") {
    const payload = await collectBody(request);
    const validationError = validateRequest(payload, db);
    if (validationError) {
      sendJson(response, 400, { error: validationError });
      return;
    }

    const judge = db.users.find(user => user.id === payload.judgeId);
    const createdAt = new Date();
    const dueAt = new Date(createdAt);
    dueAt.setDate(dueAt.getDate() + 3);

    const newRequest = {
      id: `r-${Date.now()}`,
      participantId: payload.participantId,
      judgeId: payload.judgeId,
      performanceId: payload.performanceId,
      status: "new",
      paymentStatus: "held",
      createdAt: createdAt.toISOString(),
      dueAt: dueAt.toISOString(),
      participantQuestion: String(payload.participantQuestion || "").trim(),
      amount: judge.price,
      feedback: {}
    };

    db.feedbackRequests.unshift(newRequest);
    await writeDb(db);
    sendJson(response, 201, addDerivedData(db));
    return;
  }

  if (request.method === "PATCH" && url.pathname.startsWith("/api/feedback-requests/")) {
    const id = decodeURIComponent(url.pathname.split("/").pop());
    const payload = await collectBody(request);
    const requestItem = db.feedbackRequests.find(item => item.id === id);

    if (!requestItem) {
      sendJson(response, 404, { error: "Feedback request was not found" });
      return;
    }

    if (payload.action === "complete") {
      const feedback = payload.feedback || {};
      const hasFeedback = db.criteria.some(criterion => String(feedback[criterion] || "").trim());
      if (!hasFeedback) {
        sendJson(response, 400, { error: "At least one feedback criterion must be filled" });
        return;
      }

      requestItem.feedback = Object.fromEntries(
        db.criteria.map(criterion => [criterion, String(feedback[criterion] || "").trim()])
      );
      requestItem.status = "completed";
      requestItem.paymentStatus = "paid";
      requestItem.completedAt = new Date().toISOString();
    } else if (payload.action === "status") {
      requestItem.status = payload.status || requestItem.status;
      requestItem.paymentStatus = payload.paymentStatus || requestItem.paymentStatus;
    } else {
      sendJson(response, 400, { error: "Unsupported action" });
      return;
    }

    await writeDb(db);
    sendJson(response, 200, addDerivedData(db));
    return;
  }

  sendJson(response, 404, { error: "API route was not found" });
}

function serveStatic(response, pathname) {
  const requested = pathname === "/" ? "/index.html" : pathname;
  const filePath = normalize(join(publicDir, requested));

  if (!filePath.startsWith(publicDir)) {
    response.writeHead(403);
    response.end("Forbidden");
    return;
  }

  const stream = createReadStream(filePath);
  stream.on("open", () => {
    response.writeHead(200, { "Content-Type": mimeTypes[extname(filePath)] || "application/octet-stream" });
    stream.pipe(response);
  });
  stream.on("error", () => {
    response.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
    response.end("Not found");
  });
}

export const app = createServer(async (request, response) => {
  const url = new URL(request.url, `http://${request.headers.host || "localhost"}`);

  try {
    if (url.pathname.startsWith("/api/")) {
      await handleApi(request, response, url);
    } else {
      serveStatic(response, url.pathname);
    }
  } catch (error) {
    sendJson(response, 500, { error: error.message || "Internal server error" });
  }
});

const isCliEntry = process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href;

if (process.argv.includes("--check")) {
  const db = await readDb();
  const requiredCollections = ["users", "events", "performances", "criteria", "feedbackRequests"];
  const missing = requiredCollections.filter(key => !Array.isArray(db[key]));
  if (missing.length) {
    console.error(`Database check failed. Missing collections: ${missing.join(", ")}`);
    process.exit(1);
  }
  console.log("Server check passed: database shape is valid.");
} else if (isCliEntry) {
  app.listen(port, () => {
    console.log(`Dance Feedback Platform is running at http://localhost:${port}`);
  });
}
