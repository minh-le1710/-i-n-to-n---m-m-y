const { app } = require("@azure/functions");
const { getQueueName, getTableName } = require("../lib/env");
const { jsonResponse } = require("../lib/http");

async function healthCheck(_request, _context) {
  return jsonResponse(200, {
    status: "ok",
    service: "azure-functions-sensor-backend",
    queueName: getQueueName(),
    tableName: getTableName(),
    checkedAt: new Date().toISOString(),
  });
}

app.http("healthCheck", {
  route: "health",
  methods: ["GET"],
  authLevel: "anonymous",
  handler: healthCheck,
});

module.exports = {
  healthCheck,
};
