const SECRET_SALT = "CHANGE_ME_TO_A_LONG_RANDOM_SECRET";
const ADMIN_PASSWORD_HASH = "SET_WITH_SHA256_HASH";

function doGet(e) {
  const action = e.parameter.action;
  const payload = e.parameter.payload ? JSON.parse(e.parameter.payload) : {};
  return json(route(action, payload));
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents || "{}");
  const action = body.action;
  delete body.action;
  return json(route(action, body));
}

function route(action, payload) {
  try {
    if (action === "login") return login(payload);
    if (action === "adminLogin") return adminLogin(payload);
    if (action === "submit") return submit(payload);
    if (action === "updateSubmission") return updateSubmission(payload);
    if (action === "getSubmissions") return getSubmissions(payload);
    if (action === "getUsers") return requireAdmin(payload, getUsers);
    if (action === "addUser") return requireAdmin(payload, () => addUser(payload));
    if (action === "updateUser") return requireAdmin(payload, () => updateUser(payload));
    if (action === "deleteUser") return requireAdmin(payload, () => deleteUser(payload));
    if (action === "changePassword") return changePassword(payload);
    if (action === "getCities") return getCities(payload);
    if (action === "updateCity") return requireAdmin(payload, () => updateCity(payload));
    if (action === "deleteCity") return requireAdmin(payload, () => deleteCity(payload));
    if (action === "getAudit") return requireAdmin(payload, getAudit);
    if (action === "exportCSV") return exportCSV(payload);
    return { ok: false, error: "unknownAction" };
  } catch (error) {
    return { ok: false, error: error.message };
  }
}

function json(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function ss() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function sheet(name, headers) {
  let sh = ss().getSheetByName(name);
  if (!sh) {
    sh = ss().insertSheet(name);
    if (headers) sh.appendRow(headers);
  }
  return sh;
}

function usersSheet() {
  return sheet("Users", ["username", "password_hash", "role", "city_code", "active", "last_login", "name", "contact"]);
}

function citiesSheet() {
  return sheet("Cities", ["city_code", "city_name", "active", "logo_base64", "districts_json"]);
}

function auditSheet() {
  return sheet("Audit", ["at", "actor", "event", "target", "details"]);
}

function logAudit(actor, event, target, details) {
  auditSheet().appendRow([new Date().toISOString(), actor || "system", event, target || "", JSON.stringify(details || {})]);
}

function submissionHeaders() {
  return [
    "submission_id", "city_code", "city_name", "engineer_username", "engineer_name", "survey_date", "owner_name",
    "owner_phone", "mother_name", "owner_gender", "reference_name", "reference_gender", "reference_phone",
    "reference_relationship", "land_type", "width_m", "length_m", "area_m2", "sub_district", "section",
    "street_name", "nearby_landmark", "north_neighbor", "north_distance", "south_neighbor", "south_distance",
    "east_neighbor", "east_distance", "west_neighbor", "west_distance", "tix_lr_number", "issue_date",
    "issuing_authority", "kml_reference", "status", "created_at"
  ];
}

function submissionsSheet(cityCode) {
  return sheet(`Submissions_${normalizeCityCode(cityCode)}`, submissionHeaders());
}

function normalizeCityCode(code) {
  const raw = String(code || "").trim().toUpperCase().replace(/[^A-Z]/g, "");
  const aliases = {
    BOSASO: "BOS", BOOSAASO: "BOS", BOS: "BOS",
    GAROWE: "GAR", GAROOWE: "GAR", GAR: "GAR",
    GALKAYO: "GAL", GAALKACYO: "GAL", GAL: "GAL",
    QARDHO: "QAR", QAR: "QAR"
  };
  return aliases[raw] || raw.slice(0, 3);
}

function rowsToObjects(sh) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).map((row, rowIndex) => {
    const item = { _row: rowIndex + 2 };
    headers.forEach((header, i) => item[header] = row[i]);
    return item;
  });
}

function hash(value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value);
  return bytes.map((b) => (`0${(b < 0 ? b + 256 : b).toString(16)}`).slice(-2)).join("");
}

function makeToken(username, role) {
  const ts = Date.now();
  return `${username}.${ts}.${hash(`${username}:${role}:${ts}:${SECRET_SALT}`)}`;
}

function validateToken(token) {
  if (!token) return null;
  const parts = token.split(".");
  if (parts.length !== 3) return null;
  const [username, ts, sig] = parts;
  if (username === "admin") {
    const expectedAdmin = hash(`admin:admin:${ts}:${SECRET_SALT}`);
    if (sig === expectedAdmin) return { username: "admin", role: "admin", city_code: "ALL", name: "Administrator" };
  }
  const user = rowsToObjects(usersSheet()).find((u) => u.username === username);
  if (!user) return null;
  const expected = hash(`${username}:${user.role}:${ts}:${SECRET_SALT}`);
  if (sig !== expected) return null;
  return user;
}

function login(payload) {
  const username = String(payload.username || "").trim();
  const cityCode = normalizeCityCode(payload.city_code);
  const user = rowsToObjects(usersSheet()).find((u) => u.username === username);
  if (!user || user.password_hash !== hash(payload.password || "")) return { ok: false, error: "wrongCredentials" };
  if (String(user.active).toLowerCase() !== "true") return { ok: false, error: "inactiveAccount" };
  if (normalizeCityCode(user.city_code) !== cityCode) return { ok: false, error: "wrongCity" };
  const city = rowsToObjects(citiesSheet()).find((c) => normalizeCityCode(c.city_code) === cityCode) || { city_name: cityCode };
  usersSheet().getRange(user._row, 6).setValue(new Date().toISOString());
  logAudit(username, "login", username, { city_code: cityCode });
  return { ok: true, user: { username, role: user.role, city_code: cityCode, city_name: city.city_name, name: user.name || username, contact: user.contact || "", token: makeToken(username, user.role) } };
}

function adminLogin(payload) {
  if (hash(payload.password || "") !== ADMIN_PASSWORD_HASH) return { ok: false, error: "wrongCredentials" };
  return { ok: true, user: { username: "admin", role: "admin", name: "Administrator", city_code: "ALL", city_name: "All Cities", token: makeToken("admin", "admin") } };
}

function requireAdmin(payload, fn) {
  const user = validateToken(payload.token);
  if (!user || user.role !== "admin") throw new Error("adminRequired");
  return fn(user);
}

function submit(payload) {
  const user = validateToken(payload.token);
  if (!user) throw new Error("invalidToken");
  const submission = payload.submission || {};
  const cityCode = normalizeCityCode(submission.city_code || user.city_code);
  if (user.role !== "admin" && normalizeCityCode(user.city_code) !== cityCode) throw new Error("wrongCity");
  const headers = submissionHeaders();
  const sh = submissionsSheet(cityCode);
  sh.appendRow(headers.map((header) => submission[header] || ""));
  logAudit(user.username, "submit", submission.submission_id, { city_code: cityCode });
  return { ok: true, submission_id: submission.submission_id };
}

function updateSubmission(payload) {
  const user = validateToken(payload.token);
  if (!user) throw new Error("invalidToken");
  const submission = payload.submission || {};
  const cityCode = normalizeCityCode(submission.city_code || user.city_code);
  const sh = submissionsSheet(cityCode);
  const rows = rowsToObjects(sh);
  const existing = rows.find((row) => row.submission_id === submission.submission_id);
  if (!existing) throw new Error("submissionNotFound");
  if (user.role === "collector" && existing.engineer_username !== user.username) throw new Error("notAllowed");
  if (user.role === "supervisor" && normalizeCityCode(existing.city_code) !== normalizeCityCode(user.city_code)) throw new Error("notAllowed");
  const headers = sh.getDataRange().getValues()[0];
  sh.getRange(existing._row, 1, 1, headers.length).setValues([headers.map((header) => submission[header] || existing[header] || "")]);
  logAudit(user.username, "updateSubmission", submission.submission_id, { city_code: cityCode });
  return { ok: true, submission_id: submission.submission_id };
}

function getSubmissions(payload) {
  const user = validateToken(payload.token);
  if (!user) throw new Error("invalidToken");
  const cities = user.role === "admin" ? rowsToObjects(citiesSheet()).map((c) => normalizeCityCode(c.city_code)) : [normalizeCityCode(user.city_code)];
  let rows = [];
  cities.forEach((code) => {
    const sh = ss().getSheetByName(`Submissions_${normalizeCityCode(code)}`);
    if (sh) rows = rows.concat(rowsToObjects(sh));
  });
  if (user.role === "collector") rows = rows.filter((row) => row.engineer_username === user.username);
  return { ok: true, submissions: rows };
}

function getUsers() {
  const users = rowsToObjects(usersSheet()).map((u) => ({
    username: u.username,
    role: u.role,
    city_code: u.city_code,
    active: String(u.active).toLowerCase() === "true",
    last_login: u.last_login,
    name: u.name,
    contact: u.contact
  }));
  return { ok: true, users };
}

function addUser(payload) {
  const user = payload.user;
  usersSheet().appendRow([user.username, hash(user.password), user.role, normalizeCityCode(user.city_code), true, "", user.name || user.username, user.contact || ""]);
  logAudit(validateToken(payload.token).username, "addUser", user.username, { role: user.role, city_code: user.city_code });
  return { ok: true };
}

function updateUser(payload) {
  const sh = usersSheet();
  const user = rowsToObjects(sh).find((u) => u.username === payload.username);
  if (!user) throw new Error("userNotFound");
  const patch = payload.patch || {};
  const headers = sh.getDataRange().getValues()[0];
  Object.keys(patch).forEach((key) => {
    const col = headers.indexOf(key) + 1;
    if (col > 0 && patch[key] !== "") sh.getRange(user._row, col).setValue(key === "password_hash" || key === "password" ? hash(patch[key]) : patch[key]);
  });
  logAudit(validateToken(payload.token).username, "updateUser", payload.username, patch);
  return { ok: true };
}

function deleteUser(payload) {
  const sh = usersSheet();
  const user = rowsToObjects(sh).find((u) => u.username === payload.username);
  if (!user) throw new Error("userNotFound");
  sh.deleteRow(user._row);
  logAudit(validateToken(payload.token).username, "deleteUser", payload.username);
  return { ok: true };
}

function changePassword(payload) {
  const user = validateToken(payload.token);
  if (!user) throw new Error("invalidToken");
  const targetUsername = payload.username || user.username;
  if (user.role !== "admin" && targetUsername !== user.username) throw new Error("notAllowed");
  const sh = usersSheet();
  const target = rowsToObjects(sh).find((u) => u.username === targetUsername);
  if (!target) throw new Error("userNotFound");
  if (user.role !== "admin" && target.password_hash !== hash(payload.current_password || "")) throw new Error("wrongCredentials");
  const headers = sh.getDataRange().getValues()[0];
  sh.getRange(target._row, headers.indexOf("password_hash") + 1).setValue(hash(payload.new_password || ""));
  logAudit(user.username, "changePassword", targetUsername);
  return { ok: true };
}

function getCities(payload) {
  const user = validateToken(payload.token);
  const cities = rowsToObjects(citiesSheet());
  if (user && user.role === "admin") return { ok: true, cities };
  return { ok: true, cities: cities.filter((c) => String(c.active).toLowerCase() !== "false") };
}

function updateCity(payload) {
  const city = payload.city;
  city.city_code = normalizeCityCode(city.city_code);
  const sh = citiesSheet();
  const existing = rowsToObjects(sh).find((c) => normalizeCityCode(c.city_code) === city.city_code);
  if (existing) sh.getRange(existing._row, 1, 1, 5).setValues([[city.city_code, city.city_name, city.active, city.logo_base64 || "", city.districts_json || ""]]);
  else sh.appendRow([city.city_code, city.city_name, city.active, city.logo_base64 || "", city.districts_json || ""]);
  logAudit(validateToken(payload.token).username, "updateCity", city.city_code, { city_name: city.city_name, active: city.active });
  return { ok: true };
}

function deleteCity(payload) {
  const code = normalizeCityCode(payload.city_code);
  const sh = citiesSheet();
  const city = rowsToObjects(sh).find((c) => normalizeCityCode(c.city_code) === code);
  if (!city) throw new Error("cityNotFound");
  const headers = sh.getDataRange().getValues()[0];
  sh.getRange(city._row, headers.indexOf("active") + 1).setValue(false);
  logAudit(validateToken(payload.token).username, "deactivateCity", code);
  return { ok: true };
}

function getAudit() {
  return { ok: true, audit: rowsToObjects(auditSheet()) };
}

function exportCSV(payload) {
  const rows = getSubmissions(payload).submissions;
  if (!rows.length) return { ok: true, csv: "" };
  const headers = Object.keys(rows[0]).filter((h) => h !== "_row");
  const csv = [headers.join(",")].concat(rows.map((row) => headers.map((h) => `"${String(row[h] || "").replace(/"/g, '""')}"`).join(","))).join("\n");
  return { ok: true, csv };
}

function setupDemoData() {
  citiesSheet().appendRow(["BOS", "Bosaso", true, "", ""]);
  citiesSheet().appendRow(["GAR", "Garowe", true, "", ""]);
  citiesSheet().appendRow(["GAL", "Galkayo", true, "", ""]);
  citiesSheet().appendRow(["QAR", "Qardho", true, "", ""]);
  usersSheet().appendRow(["engineer", hash("123456"), "collector", "BOS", true, "", "Field Engineer", "+252"]);
  usersSheet().appendRow(["supervisor", hash("123456"), "supervisor", "BOS", true, "", "Supervisor", "+252"]);
}
