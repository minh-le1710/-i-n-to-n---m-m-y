const { app, output } = require("@azure/functions");
const { getQueueName } = require("../lib/env");
const { jsonResponse } = require("../lib/http");
const {
  ValidationError,
  createQueueMessage,
} = require("../lib/validation");

const sensorQueueOutput = output.storageQueue({
  queueName: getQueueName(),
  connection: "AzureWebJobsStorage",
});

async function ingestSensorReading(request, context) {
  let payload;

  try {
    payload = await request.json();
  } catch (_error) {
    return jsonResponse(400, {
      message: "Request body must be valid JSON.",
    });
  }

  try {
    const reading = createQueueMessage(payload);
    context.extraOutputs.set(sensorQueueOutput, JSON.stringify(reading));

    return jsonResponse(202, {
      message: "Sensor reading accepted for asynchronous processing.",
      queueName: getQueueName(),
      reading,
    });
  } catch (error) {
    if (error instanceof ValidationError) {
      return jsonResponse(400, {
        message: error.message,
        details: error.details,
      });
    }

    context.error("Failed to enqueue sensor reading.", error);

    return jsonResponse(500, {
      message: "Unable to enqueue the sensor reading right now.",
    });
  }
}

app.http("ingestSensorReading", {
  route: "readings",
  methods: ["POST"],
  authLevel: "anonymous",
  extraOutputs: [sensorQueueOutput],
  handler: ingestSensorReading,
});

module.exports = {
  ingestSensorReading,
};
