function parseLimit(rawLimit, fallback = 20, max = 100) {
  const parsed = Number(rawLimit);

  if (!Number.isInteger(parsed) || parsed <= 0) {
    return fallback;
  }

  return Math.min(parsed, max);
}

function buildSummary(readings) {
  if (!Array.isArray(readings) || readings.length === 0) {
    return {
      totalReadings: 0,
      averageTemperature: null,
      averageHumidity: null,
      warningCount: 0,
      latestReadingAt: null,
      sensors: [],
    };
  }

  const sensors = new Set();
  let temperatureTotal = 0;
  let humidityTotal = 0;
  let warningCount = 0;

  for (const reading of readings) {
    sensors.add(reading.sensorId);
    temperatureTotal += Number(reading.temperature || 0);
    humidityTotal += Number(reading.humidity || 0);

    if (reading.alertLevel === "warning") {
      warningCount += 1;
    }
  }

  const latestReading = [...readings].sort(
    (left, right) => new Date(right.receivedAt) - new Date(left.receivedAt),
  )[0];

  return {
    totalReadings: readings.length,
    averageTemperature: Number((temperatureTotal / readings.length).toFixed(2)),
    averageHumidity: Number((humidityTotal / readings.length).toFixed(2)),
    warningCount,
    latestReadingAt: latestReading?.receivedAt || null,
    sensors: [...sensors].sort(),
  };
}

module.exports = {
  buildSummary,
  parseLimit,
};
