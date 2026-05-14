import { readFile, writeFile } from "node:fs/promises";
import { app } from "./server.js";

const dbPath = new URL("../data/db.json", import.meta.url);
const originalDb = await readFile(dbPath, "utf8");

function listen(server) {
  return new Promise(resolve => {
    server.listen(0, "127.0.0.1", () => {
      const address = server.address();
      resolve(`http://${address.address}:${address.port}`);
    });
  });
}

function close(server) {
  return new Promise((resolve, reject) => {
    server.close(error => (error ? reject(error) : resolve()));
  });
}

try {
  const baseUrl = await listen(app);

  const bootstrapResponse = await fetch(`${baseUrl}/api/bootstrap`);
  if (!bootstrapResponse.ok) throw new Error("Bootstrap endpoint failed");
  const bootstrap = await bootstrapResponse.json();
  if (!bootstrap.judges.length) throw new Error("Judges were not derived");
  if (!bootstrap.performances.length) throw new Error("Performances were not returned");

  const htmlResponse = await fetch(`${baseUrl}/`);
  const html = await htmlResponse.text();
  if (!html.includes("Dance Feedback Platform")) throw new Error("HTML shell is missing app title");

  const createResponse = await fetch(`${baseUrl}/api/feedback-requests`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      participantId: "u-1",
      judgeId: "u-2",
      performanceId: "p-1",
      participantQuestion: "Тестовая заявка для проверки MVP."
    })
  });
  if (createResponse.status !== 201) throw new Error("Request creation failed");
  const afterCreate = await createResponse.json();
  const created = afterCreate.feedbackRequests[0];
  if (created.status !== "new" || created.paymentStatus !== "held") {
    throw new Error("Created request has invalid statuses");
  }

  const completeResponse = await fetch(`${baseUrl}/api/feedback-requests/${created.id}`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      action: "complete",
      feedback: {
        "Музыкальность": "Тестовый комментарий по музыкальности."
      }
    })
  });
  if (!completeResponse.ok) throw new Error("Feedback completion failed");
  const afterComplete = await completeResponse.json();
  const completed = afterComplete.feedbackRequests.find(item => item.id === created.id);
  if (completed.status !== "completed" || completed.paymentStatus !== "paid") {
    throw new Error("Completed request has invalid statuses");
  }

  await close(app);
  console.log("Smoke test passed: API, static shell, request creation, and feedback completion work.");
} finally {
  await writeFile(dbPath, originalDb, "utf8");
}
