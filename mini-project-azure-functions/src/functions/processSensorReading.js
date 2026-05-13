const { app } = require("@azure/functions");
const { getQueueName } = require("../lib/env");
const { saveReading } = require("../lib/tableStorage");

async function processSensorReading(queueItem, context) {
  const payload =
    typeof queueItem === "string" ? JSON.parse(queueItem) : queueItem;

  await saveReading(payload);
  context.log(
    `Persisted reading ${payload.id} from sensor ${payload.sensorId} to table storage.`,
  );
}

app.storageQueue("processSensorReading", {
  queueName: getQueueName(),
  connection: "AzureWebJobsStorage",
  handler: processSensorReading,
});

module.exports = {
  processSensorReading,
};
