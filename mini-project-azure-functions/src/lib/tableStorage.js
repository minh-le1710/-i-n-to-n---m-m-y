const { TableClient } = require("@azure/data-tables");
const {
  getStorageConnectionString,
  getTableName,
} = require("./env");

function getTableClient() {
  return TableClient.fromConnectionString(
    getStorageConnectionString(),
    getTableName(),
  );
}

async function ensureTableExists(client = getTableClient()) {
  try {
    await client.createTable();
  } catch (error) {
    if (
      error?.code !== "TableAlreadyExists" &&
      error?.code !== "ResourceAlreadyExists" &&
      error?.statusCode !== 409
    ) {
      throw error;
    }
  }

  return client;
}

function toStorageEntity(reading) {
  const sortableTimestamp = reading.receivedAt.replace(/[:.]/g, "-");

  return {
    partitionKey: reading.sensorId,
    rowKey: `${sortableTimestamp}-${reading.id}`,
    readingId: reading.id,
    sensorId: reading.sensorId,
    temperature: reading.temperature,
    humidity: reading.humidity,
    pressure: reading.pressure,
    location: reading.location,
    alertLevel: reading.alertLevel,
    receivedAt: reading.receivedAt,
  };
}

function fromStorageEntity(entity) {
  return {
    id: entity.readingId,
    sensorId: entity.sensorId,
    temperature: Number(entity.temperature),
    humidity: Number(entity.humidity),
    pressure:
      entity.pressure === undefined || entity.pressure === null
        ? null
        : Number(entity.pressure),
    location: entity.location || null,
    alertLevel: entity.alertLevel || "normal",
    receivedAt: entity.receivedAt,
  };
}

async function saveReading(reading, client = getTableClient()) {
  await ensureTableExists(client);
  await client.upsertEntity(toStorageEntity(reading), "Replace");
  return reading;
}

async function listRecentReadings(
  { sensorId, limit = 20, maxScan = 200 } = {},
  client = getTableClient(),
) {
  await ensureTableExists(client);

  const readings = [];
  const iterator = client.listEntities();

  for await (const entity of iterator) {
    readings.push(fromStorageEntity(entity));

    if (readings.length >= maxScan) {
      break;
    }
  }

  const filtered = readings.filter((reading) => {
    if (!sensorId) {
      return true;
    }

    return reading.sensorId === sensorId;
  });

  filtered.sort(
    (left, right) => new Date(right.receivedAt) - new Date(left.receivedAt),
  );

  return filtered.slice(0, limit);
}

module.exports = {
  ensureTableExists,
  getTableClient,
  listRecentReadings,
  saveReading,
};
