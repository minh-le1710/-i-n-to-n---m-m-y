const { app } = require("@azure/functions");
const { jsonResponse } = require("../lib/http");
const { buildSummary, parseLimit } = require("../lib/summary");
const { listRecentReadings } = require("../lib/tableStorage");

async function getSensorSummary(request, context) {
  try {
    const sensorId = request.query.get("sensorId") || undefined;
    const limit = parseLimit(request.query.get("limit"), 50, 200);
    const readings = await listRecentReadings({ sensorId, limit, maxScan: 300 });
    const summary = buildSummary(readings);

    return jsonResponse(200, {
      sensorId: sensorId || null,
      summary,
    });
  } catch (error) {
    context.error("Failed to build summary.", error);

    return jsonResponse(500, {
      message: "Unable to build the sensor summary right now.",
    });
  }
}

app.http("getSensorSummary", {
  route: "readings/summary",
  methods: ["GET"],
  authLevel: "anonymous",
  handler: getSensorSummary,
});

module.exports = {
  getSensorSummary,
};
