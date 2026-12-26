const FORMAT = "yyyy-MM-dd'T'HH:mm";

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Schedule attendance emails");
}

// Called by the upload page
function scheduleAttendance(csvText, when, options) {
  const students = readStudents(csvText);
  const zone = Session.getScriptTimeZone();
  let sendAt = Utilities.parseDate(when, zone, FORMAT);
  if (sendAt <= new Date()) throw new Error("Pick a date and time in the future.");

  const unit = options.unit;
  let every = Number(options.every) || 1;
  if (!Number.isInteger(every) || every < 1) throw new Error("Repeat number must be 1 or more.");
  if (unit === "years") every *= 12;
  const monthly = unit === "months" || unit === "years";

  const day = Number(options.day) || sendAt.getDate();
  if (!Number.isInteger(day) || day < 1 || day > 31) throw new Error("Day must be from 1 to 31.");
  if (monthly) {
    let first = addMonths(sendAt, 0, day);
    if (first < sendAt) first = addMonths(sendAt, 1, day);
    sendAt = first;
  }

  const stop = Number(options.stopAfter) || 0; // months, 0 = never
  const end = unit !== "once" && stop ? addMonths(sendAt, stop, sendAt.getDate()).getTime() : null;

  const file = DriveApp.createFile("attendance-scheduled.csv", csvText, MimeType.CSV);
  createSchedule(sendAt, { fileId: file.getId(), unit, every, day, end });

  return `Scheduled ${students.length} emails. First send: ` +
    Utilities.formatDate(sendAt, zone, "dd MMM yyyy, hh:mm a z");
}

function createSchedule(sendAt, job) {
  const trigger = ScriptApp.newTrigger("sendAttendance")
    .timeBased().at(sendAt).create();
  job.at = sendAt.getTime();
  PropertiesService.getScriptProperties()
    .setProperty(trigger.getUniqueId(), JSON.stringify(job));
}

// Moves a date by some months; short months use their last day
function addMonths(date, months, day) {
  const result = new Date(date);
  result.setDate(1);
  result.setMonth(result.getMonth() + months);
  const lastDay = new Date(result.getFullYear(), result.getMonth() + 1, 0).getDate();
  result.setDate(Math.min(day, lastDay));
  return result;
}

// The next send time, or null when the schedule is finished
function nextTime(job) {
  if (job.unit === "once") return null;
  let next = new Date(job.at);
  do {
    if (job.unit === "days") next.setDate(next.getDate() + job.every);
    else if (job.unit === "weeks") next.setDate(next.getDate() + 7 * job.every);
    else next = addMonths(next, job.every, job.day);
  } while (next <= new Date());
  return job.end && next.getTime() >= job.end ? null : next;
}

function deleteTrigger(id) {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getUniqueId() === id)
    .forEach(t => ScriptApp.deleteTrigger(t));
}

// Stops every pending and repeating send
function cancelAll() {
  const props = PropertiesService.getScriptProperties();
  const triggers = ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "sendAttendance");
  triggers.forEach(t => {
    const id = t.getUniqueId();
    const saved = props.getProperty(id);
    if (saved) DriveApp.getFileById(JSON.parse(saved).fileId).setTrashed(true);
    props.deleteProperty(id);
    ScriptApp.deleteTrigger(t);
  });
  return `Cancelled ${triggers.length} schedule(s).`;
}

// Turns CSV text into a list of students and checks it
function readStudents(csvText) {
  const rows = Utilities.parseCsv(csvText.replace(/^\uFEFF/, ""))
    .filter(row => row.some(cell => cell.trim()));
  if (rows.length < 2) throw new Error("The CSV has no student rows.");

  const header = rows[0].map(h => h.trim().toLowerCase());
  const columns = ["name", "email", "attendance", "remarks"].map(key => {
    const index = header.indexOf(key);
    if (index === -1) throw new Error(`Missing column: ${key}`);
    return index;
  });

  return rows.slice(1).map((row, i) => {
    const [name, email, attendance, remarks] =
      columns.map(c => (row[c] || "").trim());
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) {
      throw new Error(`Row ${i + 2}: invalid email "${email}"`);
    }
    return { name, email, attendance, remarks };
  });
}

// Run automatically by the trigger at the scheduled time
function sendAttendance(e) {
  if (!e || !e.triggerUid) throw new Error("Schedule from the web page instead of clicking Run.");

  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty(e.triggerUid);
  if (!saved) return; // cancelled
  const job = JSON.parse(saved);
  const file = DriveApp.getFileById(job.fileId);

  // Set up the next send first, so a failed send does not stop the repeat
  deleteTrigger(e.triggerUid);
  props.deleteProperty(e.triggerUid);
  const next = nextTime(job);
  if (next) createSchedule(next, job);

  const students = readStudents(file.getBlob().getDataAsString());

  if (MailApp.getRemainingDailyQuota() < students.length) {
    throw new Error("Not enough daily email quota. Nothing was sent.");
  }

  const failed = [];
  students.forEach(student => {
    const { name, email, attendance, remarks } = student;
    const error = sendWithRetry(email, "Your attendance update",
      `Dear ${name},\n\nYour current attendance is ${attendance}.\n` +
      `Remarks: ${remarks}\n\nRegards,\nYour Instructor`);
    if (error) failed.push({ ...student, error });
    else console.log(`Sent to ${name}: ${email}`);
  });

  if (failed.length) reportFailures(failed, students.length);
  if (!next) file.setTrashed(true);
}

// Tries once, then retries twice. Returns "" on success, else the last error
function sendWithRetry(to, subject, body) {
  let lastError = "";
  for (let attempt = 1; attempt <= 3; attempt++) {
    try {
      MailApp.sendEmail(to, subject, body);
      return "";
    } catch (error) {
      lastError = error.message;
      console.warn(`Attempt ${attempt} for ${to} failed: ${lastError}`);
      if (attempt < 3) Utilities.sleep(attempt * 2000); // wait 2s, then 4s
    }
  }
  return lastError;
}

// Emails you the failed students, with a CSV you can upload again
function reportFailures(failed, total) {
  const quote = value => `"${String(value).replace(/"/g, '""')}"`;
  const keys = ["name", "email", "attendance", "remarks"];
  const csv = [keys.join(",")]
    .concat(failed.map(s => keys.map(k => quote(s[k])).join(",")))
    .join("\n");

  MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
    `Attendance emails: ${failed.length} of ${total} failed`,
    failed.map(s => `${s.name} (${s.email}): ${s.error}`).join("\n"),
    { attachments: [Utilities.newBlob(csv, "text/csv", "failed.csv")] });
}
