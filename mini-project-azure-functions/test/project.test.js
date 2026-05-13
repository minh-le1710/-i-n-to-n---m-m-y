const test = require("node:test");
const assert = require("node:assert/strict");

const {
  ValidationError,
  computeAlertLevel,
  createQueueMessage,
} = require("../src/lib/validation");
const { buildSummary, parseLimit } = require("../src/lib/summary");

test("createQueueMessage normalizes a valid payload", () => {
  const reading = createQueueMessage({
    sensorId: " sensor-lab-01 ",
    temperature: "31.5",
    humidity: "68.2",
    pressure: "1009.1",
    location: " Lab A ",
    timestamp: "2026-05-11T10:00:00.000Z",
  });

  assert.equal(reading.sensorId, "sensor-lab-01");
  assert.equal(reading.temperature, 31.5);
  assert.equal(reading.humidity, 68.2);
  assert.equal(reading.pressure, 1009.1);
  assert.equal(reading.location, "Lab A");
  assert.equal(reading.alertLevel, "normal");
  assert.equal(reading.receivedAt, "2026-05-11T10:00:00.000Z");
  assert.ok(reading.id);
});

test("createQueueMessage rejects invalid payloads", () => {
  assert.throws(
    () => {
      createQueueMessage({
        sensorId: "",
        temperature: "abc",
        humidity: null,
      });
    },
    (error) => {
      assert.ok(error instanceof ValidationError);
      assert.match(error.message, /Invalid sensor reading payload/);
      assert.ok(error.details.length >= 2);
      return true;
    },
  );
});

test("computeAlertLevel marks threshold breaches as warning", () => {
  assert.equal(computeAlertLevel(36, 60), "warning");
  assert.equal(computeAlertLevel(25, 85), "warning");
  assert.equal(computeAlertLevel(28, 65), "normal");
});

test("buildSummary aggregates readings for report metrics", () => {
  const summary = buildSummary([
    {
      sensorId: "sensor-a",
      temperature: 30,
      humidity: 60,
      alertLevel: "normal",
      receivedAt: "2026-05-11T10:00:00.000Z",
    },
    {
      sensorId: "sensor-b",
      temperature: 36,
      humidity: 82,
      alertLevel: "warning",
      receivedAt: "2026-05-11T10:05:00.000Z",
    },
  ]);

  assert.deepEqual(summary.sensors, ["sensor-a", "sensor-b"]);
  assert.equal(summary.totalReadings, 2);
  assert.equal(summary.averageTemperature, 33);
  assert.equal(summary.averageHumidity, 71);
  assert.equal(summary.warningCount, 1);
  assert.equal(summary.latestReadingAt, "2026-05-11T10:05:00.000Z");
});

test("parseLimit keeps values inside the allowed range", () => {
  assert.equal(parseLimit("10", 20, 100), 10);
  assert.equal(parseLimit("-1", 20, 100), 20);
  assert.equal(parseLimit("999", 20, 100), 100);
  assert.equal(parseLimit("abc", 20, 100), 20);
});
