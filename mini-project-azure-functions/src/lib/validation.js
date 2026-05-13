const { randomUUID } = require("node:crypto");

class ValidationError extends Error {
  constructor(message, details = []) {
    super(message);
    this.name = "ValidationError";
    this.statusCode = 400;
    this.details = details;
  }
}

function asNumber(value) {
  if (value === undefined || value === null || value === "") {
    return undefined;
  }

  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : Number.NaN;
}

function normalizeText(value, fallback = undefined) {
  if (value === undefined || value === null) {
    return fallback;
  }

  const text = String(value).trim();
  return text.length > 0 ? text : fallback;
}

function computeAlertLevel(temperature, humidity) {
  if (temperature >= 35 || humidity >= 80) {
    return "warning";
  }

  if (temperature <= 10 || humidity <= 20) {
    return "warning";
  }

  return "normal";
}

function validateSensorReading(payload) {
  if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
    throw new ValidationError("Request body must be a JSON object.");
  }

  const sensorId = normalizeText(payload.sensorId);
  const temperature = asNumber(payload.temperature);
  const humidity = asNumber(payload.humidity);
  const pressure = asNumber(payload.pressure);
  const location = normalizeText(payload.location);
  const timestamp = normalizeText(payload.timestamp);
  const errors = [];

  if (!sensorId) {
    errors.push("sensorId is required.");
  }

  if (!Number.isFinite(temperature)) {
    errors.push("temperature must be a valid number.");
  }

  if (!Number.isFinite(humidity)) {
    errors.push("humidity must be a valid number.");
  }

  if (payload.pressure !== undefined && !Number.isFinite(pressure)) {
    errors.push("pressure must be a valid number when provided.");
  }

  if (timestamp && Number.isNaN(Date.parse(timestamp))) {
    errors.push("timestamp must be a valid ISO-8601 date string when provided.");
  }

  if (errors.length > 0) {
    throw new ValidationError("Invalid sensor reading payload.", errors);
  }

  return {
    sensorId,
    temperature,
    humidity,
    pressure,
    location,
    timestamp: timestamp || new Date().toISOString(),
    alertLevel: computeAlertLevel(temperature, humidity),
  };
}

function createQueueMessage(payload) {
  const reading = validateSensorReading(payload);

  return {
    id: randomUUID(),
    sensorId: reading.sensorId,
    temperature: reading.temperature,
    humidity: reading.humidity,
    pressure: reading.pressure,
    location: reading.location,
    alertLevel: reading.alertLevel,
    receivedAt: reading.timestamp,
  };
}

module.exports = {
  ValidationError,
  computeAlertLevel,
  createQueueMessage,
  validateSensorReading,
};
