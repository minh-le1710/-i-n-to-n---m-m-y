const { app } = require("@azure/functions");
const { jsonResponse } = require("../lib/http");
const { listRecentReadings } = require("../lib/tableStorage");
const { parseLimit } = require("../lib/summary");

async function listSensorReadings(request, context) {
  try {
    const sensorId = request.query.get("sensorId") || undefined;
    const limit = parseLimit(request.query.get("limit"), 20, 100);
    const readings = await listRecentReadings({ sensorId, limit });

    return jsonResponse(200, {
      count: readings.length,
      sensorId: sensorId || null,
      readings,
    });
  } catch (error) {
    context.error("Failed to list readings.", error);

    return jsonResponse(500, {
      message: "Unable to fetch sensor readings right now.",
    });
  }
}

app.http("listSensorReadings", {
  route: "readings/recent",
  methods: ["GET"],
  authLevel: "anonymous",
  handler: listSensorReadings,
});

module.exports = {
  listSensorReadings,
};
