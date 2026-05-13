function jsonResponse(status, body) {
  return {
    status,
    jsonBody: body,
  };
}

module.exports = {
  jsonResponse,
};
