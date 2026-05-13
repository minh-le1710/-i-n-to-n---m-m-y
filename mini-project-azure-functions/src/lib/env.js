const DEFAULT_QUEUE_NAME = "sensor-ingest";
const DEFAULT_TABLE_NAME = "SensorReadings";

function getQueueName() {
  return process.env.SENSOR_QUEUE_NAME || DEFAULT_QUEUE_NAME;
}

function getTableName() {
  return process.env.SENSOR_TABLE_NAME || DEFAULT_TABLE_NAME;
}

function getStorageConnectionString() {
  const connectionString = process.env.AzureWebJobsStorage;

  if (!connectionString) {
    throw new Error("Missing AzureWebJobsStorage application setting.");
  }

  return connectionString;
}

module.exports = {
  DEFAULT_QUEUE_NAME,
  DEFAULT_TABLE_NAME,
  getQueueName,
  getTableName,
  getStorageConnectionString,
};
