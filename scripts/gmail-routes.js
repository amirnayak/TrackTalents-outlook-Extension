const fs = require("node:fs");
const path = require("node:path");
const { randomUUID } = require("node:crypto");
const { PDFParse } = require("pdf-parse");
const WordExtractor = require("word-extractor");

module.exports = function registerGmailRoutes(app, dependencies) {
  const { API_HOST, APP_HOST, ADDIN_PUBLIC_URL, EMAIL_PARSER_API_URL, API_REQUEST_TIMEOUT_MS, readAccessToken, uploadAttachmentToTrackTalents, parseResumeWithTrackTalents, buildImportedDocument, buildFallbackCandidateImportData, sanitizeEmailContext, decodeAttachmentBuffer, readApiResponse, buildEmailAddinRecordPayload, normalizeEmailAddinRecord, pickFirstString, extractApiMessage, sanitizeEmailAddinData, cacheEmailAddinRecord, buildPreviewCandidateImportPayload } = dependencies;
app.use("/api/gmail", async (req, res, next) => {
  const token = readAccessToken(req);
  if (!token) return res.status(401).json({ message: "TrackTalents sign-in is required." });
  try {
    const response = await fetch(new URL("main", API_HOST), {
      headers: { Authorization: `Bearer ${token}` }, signal: AbortSignal.timeout(API_REQUEST_TIMEOUT_MS)
    });
    const account = await readApiResponse(response);
    if (!response.ok) return res.status(response.status === 401 || response.status === 403 ? response.status : 502)
      .json({ message: "Unable to validate your TrackTalents session. Sign in again." });
    if (typeof account?.Id !== "string" || !account.Id) {
      return res.status(502).json({ message: "TrackTalents did not return an account for this session." });
    }
    req.gmailOwner = account.Id;
    next();
  } catch {
    res.status(502).json({ message: "The development ATS API is unavailable. Try again shortly." });
  }
});

app.post("/api/gmail/candidate/import", async (req, res) => {
  const accessToken = readAccessToken(req);
  const userId = typeof req.body?.userId === "string" ? req.body.userId.trim() : "";
  const selectedResumeId =
    typeof req.body?.selectedResumeId === "string" ? req.body.selectedResumeId.trim() : "";
  const gmailImport = req.body?.source === "gmail-extension";
  const sourceToJob = gmailImport && req.body?.action === "source-resume-job";
  const submitToContact = gmailImport && req.body?.action === "submit-resume-contact";
  const actionId = sourceToJob || submitToContact ? req.body.action : "add-candidate";
  if (!gmailImport) return res.status(400).json({ message: "A Gmail import source is required." });
  const previewMode = false;
  const attachments = Array.isArray(req.body?.attachments) ? req.body.attachments : [];
  if (attachments.length > 10) return res.status(400).json({ message: "Choose up to 10 attachments." });
  const emailContext = req.body?.emailContext && typeof req.body.emailContext === "object"
    ? req.body.emailContext
    : {};

  if (!accessToken) {
    res.status(401).json({ message: "TrackTalents access token is required." });
    return;
  }

  if (!selectedResumeId) {
    res.status(400).json({ message: "Please choose one email attachment as the resume." });
    return;
  }

  if (attachments.length === 0) {
    res.status(400).json({ message: "No attachments were provided for import." });
    return;
  }

  const selectedResume = attachments.find((attachment) => attachment?.id === selectedResumeId);
  if (!selectedResume) {
    res.status(400).json({ message: "The selected resume attachment could not be found." });
    return;
  }

  try {
    if (previewMode) {
      res.json(buildPreviewCandidateImportPayload(selectedResume, attachments, emailContext, userId));
      return;
    }

    let parsedResumeData = null;
    let parseWarning = "";
    if (gmailImport && req.body?.manualEntry === true) {
      parsedResumeData = {};
      parseWarning = "Enter the candidate details manually. The original résumé is attached.";
    } else if (gmailImport) {
      try {
        const parseAttachment = selectedResume;
        parsedResumeData = normalizeGmailResume(await parseResumeWithTrackTalents(parseAttachment, accessToken));
      } catch (error) {
        if (error.status === 401 || error.status === 403) throw error;
        parseWarning = error.message;
      }
      const extracted = await readCandidateFromResumeText(selectedResume);
      if (extracted) {
        const merge = (fallback, parsed) => ({
          ...fallback,
          ...Object.fromEntries(Object.entries(parsed || {}).filter(([, value]) =>
            value != null && value !== "" && (!Array.isArray(value) || value.length)))
        });
        if (!parsedResumeData) parseWarning = "Candidate details were extracted from the resume text. Review them before saving.";
        parsedResumeData = {
          ...merge(extracted, parsedResumeData),
          Contact: merge(extracted.Contact, parsedResumeData?.Contact)
        };
      }
      if (!parsedResumeData) {
        parsedResumeData = candidateFromEmailFields(req.body?.candidateFields);
        if (parsedResumeData) parseWarning = "Review the candidate fields copied from the Gmail message.";
      }
      if (!parsedResumeData) {
        return res.status(422).json({ code: "RESUME_DETAILS_UNAVAILABLE", message: parseWarning || "No candidate details were found in the résumé or in labeled fields in the email." });
      }
    }
    const uploadedResumeId = await uploadAttachmentToTrackTalents(selectedResume, accessToken);
    const uploadedDocuments = [];

    for (const attachment of attachments) {
      if (attachment?.id === selectedResumeId) {
        continue;
      }

      const documentGuid = await uploadAttachmentToTrackTalents(attachment, accessToken);
      uploadedDocuments.push(buildImportedDocument(attachment, documentGuid, userId));
    }

    try {
      if (!gmailImport) parsedResumeData = await parseResumeWithTrackTalents(selectedResume, accessToken);
    } catch (error) {
      parseWarning =
        error instanceof Error
          ? error.message
          : "TrackTalents could not parse the selected resume.";
    }

    const resumeText = Array.isArray(parsedResumeData?.Resumes) && parsedResumeData.Resumes[0]
      ? String(parsedResumeData.Resumes[0].ResumeText || "")
      : "";
    const importedResume = {
      ResumeId: uploadedResumeId,
      ResumeTitle: selectedResume.name || "Imported Resume",
      ResumeName: selectedResume.name || "Imported Resume",
      ResumeText: resumeText,
      IsPrimary: true
    };

    const emailAddinRecord = sourceToJob || submitToContact
      ? await createGmailEmailRecord(sourceToJob ? "job" : "contact", emailContext, uploadedDocuments, accessToken)
      : null;
    const payload = {
      actionId,
      contextId: gmailImport ? emailContext.contextId : undefined,
      messageId: gmailImport ? emailContext.messageId : undefined,
      emailAddinRecord: emailAddinRecord || undefined,
      source: gmailImport ? "gmail-extension" : "outlook-addin",
      importedAt: new Date().toISOString(),
      emailContext: gmailImport ? emailContext : sanitizeEmailContext(emailContext),
      selectedResumeName: selectedResume.name || "",
      parsedResumeData: parsedResumeData
        ? {
            ...parsedResumeData,
            Resumes: [importedResume]
          }
        : buildFallbackCandidateImportData(importedResume, emailContext),
      resumes: [importedResume],
      documents: uploadedDocuments,
      warnings: parseWarning ? [parseWarning] : []
    };
    if (gmailImport) {
      res.json({ launchUrl: createGmailImportLaunch(actionId, payload, req.gmailOwner) });
      return;
    }
    res.json(payload);
  } catch (error) {
    console.error("Gmail candidate import failed", { status: error.status || 502 });
    res.status(error?.status === 401 ? 401 : 502).json({
      message: error instanceof Error ? error.message : "Unable to import the selected attachments.",
      code: "GMAIL_IMPORT_FAILED"
    });
  }
});

async function readCandidateFromResumeText(attachment) {
  const text = await readGmailAttachmentText(attachment);
  return text ? candidateFromResumeHeader(text) : null;
}

async function readGmailAttachmentText(attachment) {
  const extension = path.extname(attachment.name || "").toLowerCase();
  const buffer = decodeAttachmentBuffer(attachment);
  if (buffer.length > 10 * 1024 * 1024) throw new Error("Attachments must be 10 MB or smaller.");
  try {
    if (extension === ".txt") return buffer.toString("utf8").slice(0, 200000);
    if (extension === ".pdf") {
      const parser = new PDFParse({ data: new Uint8Array(buffer), isEvalSupported: false });
      try {
        const result = await parser.getText({ first: 10 });
        return result.text.slice(0, 200000);
      } finally {
        await parser.destroy();
      }
    }
    if ([".doc", ".docx"].includes(extension)) {
      const document = await new WordExtractor().extract(buffer);
      return (document.getBody() + "\n" + document.getHeaders()).slice(0, 200000);
    }
  } catch {
    return null;
  }
  return null;
}

function candidateFromResumeHeader(text) {
  const header = text.trim().split(/\r?\n/).slice(0, 8);
  const email = header.join(" ").match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i)?.[0];
  const firstLine = header[0]?.trim().split(/\s+(?:mobile|phone|email)\s*:|\s+[|•]/i)[0];
  if (!email || !firstLine || /\b(resume|curriculum vitae|profile|summary|contact)\b/i.test(firstLine)) return null;
  if (!/^\p{L}[\p{L}.'’-]*(?:\s+\p{L}[\p{L}.'’-]*){1,4}$/u.test(firstLine)) return null;
  const [FirstName, ...lastNames] = firstLine.split(/\s+/);
  const lines = text.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
  const headerText = header.join(" ");
  const phonePattern = /(?:\+\d{1,3}[ .-]?)?(?:\(\d{3}\)|\d{3})[ .-]?\d{3}[ .-]?\d{4}\b/g;
  const phones = [...headerText.matchAll(phonePattern)];
  const work = phones.find(match => /\b(?:work|office|business)(?:\s+(?:phone|number))?\s*:?\s*$/i.test(headerText.slice(0, match.index)));
  const cell = phones.find(match => /\b(?:cell|mobile)(?:\s+(?:phone|number))?\s*:?\s*$/i.test(headerText.slice(0, match.index)))
    || phones.find(match => match !== work);
  const location = headerText.match(/\b(?:current location|location|based in)\s*:\s*([^|•]+?)(?=\s+(?:phone|cell|email|mobile|work)\s*:|[|•]|$)/i)?.[1]?.trim()
    || header.slice(1).join("\n").match(/(?:^|[\n|•])[^\p{L}\n]*([\p{L}][\p{L} .'-]{1,45},\s*[A-Z]{2})(?=\s|$|[|•])/u)?.[1];
  const degreePattern = /\b(?:doctor(?:ate| of philosophy)|ph\.?d\b|master'?s?\b|m\.?s(?:c)?\b|mba\b|m\.?tech\b|bachelor'?s?\b|b\.?s(?:c)?\b|b\.?tech\b|associate'?s?\b)/i;
  const education = lines.filter(line => !/^[-•]?\s*(?:skills|requirements)\b/i.test(line) && degreePattern.test(line) && line.length < 180)
    .map(line => {
      const degree = line.match(degreePattern)[0].toLowerCase().replace(/\./g, "");
      const DegreeType = /^(?:doctor|phd)/.test(degree) ? "PhD" : /^(?:master|m)/.test(degree) ? "Master" : /^associate/.test(degree) ? "Associate" : "Bachelor";
      return { DegreeType, DegreeName: line };
    });
  const title = headerText.match(/\b(?:job title|current title|position)\s*:\s*([^|•]+?)(?=[|•]|\s+(?:phone|email|location)\s*:|$)/i)?.[1]?.trim()
    || header.slice(1, 4).find(line => /^(?:(?:senior|lead|staff|principal|junior)\s+)?[\w .+#/-]{0,45}\b(?:developer|engineer|analyst|architect|manager|consultant|specialist)$/i.test(line.trim()))?.trim();
  return {
    FirstName, LastName: lastNames.join(" "),
    CurrentLocation: location,
    JobTitle: title,
    EducationDetails: education,
    Contact: { Email1: email, CellNumber: cell?.[0], WorkNumber: work?.[0] },
    Resumes: [{ ResumeText: text }]
  };
}

function candidateFromEmailFields(entries) {
  if (!Array.isArray(entries)) return null;
  const fields = new Map(entries.filter(entry => Array.isArray(entry) && typeof entry[0] === "string" && typeof entry[1] === "string"));
  const get = (...names) => names.map(name => fields.get(name)?.trim().slice(0, 500)).find(Boolean) || "";
  const FirstName = get("candidatefirstname", "firstname");
  const LastName = get("candidatelastname", "lastname");
  const Email1 = get("candidateemail", "email", "emailaddress");
  if (!(FirstName && LastName) && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(Email1)) return null;
  return {
    FirstName, LastName, JobTitle: get("jobtitle", "candidatejobtitle"),
    CurrentLocation: get("currentlocation"),
    TotalExperience: get("totalexperience"),
    WorkAuthorization: get("workauthorization"),
    Contact: { Email1, CellNumber: get("cellnumber", "candidatephone", "phonenumber") }
  };
}

function normalizeGmailResume(value, depth = 0) {
  if (!value || depth > 8) return null;
  if (typeof value === "string") {
    try { return normalizeGmailResume(JSON.parse(value), depth + 1); }
    catch { return null; }
  }
  if (Array.isArray(value)) {
    for (const item of value) {
      const result = normalizeGmailResume(item, depth + 1);
      if (result) return result;
    }
    return null;
  }
  if (typeof value !== "object") return null;
  const candidate = value.CandidateData || value.candidateData || value;
  const contact = candidate.Contact || candidate.contact || {};
  const normalized = {};
  for (const key of ["FirstName", "LastName", "JobTitle", "CurrentLocation", "TotalExperience",
    "WorkAuthorization", "WillingToRelocate", "Relocation", "WorkExperiences", "EducationDetails", "Addresses", "Resumes"]) {
    normalized[key] = candidate[key] ?? candidate[key[0].toLowerCase() + key.slice(1)];
  }
  normalized.JobTitle = firstNonEmpty(normalized.JobTitle, candidate.job_title, candidate.CurrentJobTitle,
    candidate.currentJobTitle, candidate.Title, candidate.title,
    normalized.WorkExperiences?.[0]?.JobTitle, normalized.WorkExperiences?.[0]?.jobTitle);
  normalized.Contact = { ...contact };
  for (const key of ["Email1", "Email2", "CellNumber", "WorkNumber"]) {
    normalized.Contact[key] = contact[key] ?? contact[key[0].toLowerCase() + key.slice(1)];
  }
  if ([normalized.FirstName, normalized.LastName, normalized.JobTitle,
    normalized.Contact.Email1, normalized.Contact.CellNumber].some(field => typeof field === "string" && field.trim())
    || normalized.WorkExperiences?.length || normalized.EducationDetails?.length) {
    return { ...value, ...candidate, ...normalized, Resumes: normalized.Resumes ?? value.Resumes ?? value.resumes };
  }
  for (const key of ["Data", "data", "Result", "result", "Resume", "resume", "CandidateData", "candidateData",
    "Value", "value", "Response", "response"]) {
    const result = normalizeGmailResume(value[key], depth + 1);
    if (result) return result;
  }
  return null;
}

function gmailParticipant(value) {
  const text = String(value || "").trim();
  const formatted = text.match(/^(.*?)\s*<([^<>]+)>$/);
  return formatted ? { Name: formatted[1].replace(/^"|"$/g, ""), Email: formatted[2] } : { Email: text };
}

function gmailRecipients(value) {
  return (String(value || "").match(/(?:[^",]|"[^"]*")+/g) || []).map(gmailParticipant);
}

async function createGmailEmailRecord(type, context, documents, accessToken) {
  const email = {
    Body: context.bodyHtml || "<pre>" + String(context.bodyPreview || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;") + "</pre>",
    Subject: context.subject,
    ContextId: context.contextId,
    MessageId: context.messageId,
    From: gmailParticipant(context.from),
    ReplyTo: gmailParticipant(context.replyTo),
    To: gmailRecipients(context.to),
    Cc: gmailRecipients(context.cc),
    Bcc: gmailRecipients(context.bcc),
    SentAt: context.sentAt || "",
    BodyText: context.bodyPreview || ""
  };
  // Match the Outlook API contract. Attachments are associated with the selected
  // entity and carried in activity metadata; the email API stores the full HTML.
  const payload = buildEmailAddinRecordPayload(email, type, null, null);
  delete payload.EmailData.BodyHtml;
  Object.assign(payload.EmailData, { Cc: email.Cc, Bcc: email.Bcc, SentAt: email.SentAt, BodyText: email.BodyText });
  const response = await fetch(new URL("EmailAddinRecord", API_HOST), {
    method: "POST",
    headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
    body: JSON.stringify(payload),
    signal: AbortSignal.timeout(API_REQUEST_TIMEOUT_MS)
  });
  const data = await readApiResponse(response);
  const record = normalizeEmailAddinRecord(data);
  const recordId = pickFirstString(record?._id, record?.id);
  if (!response.ok || !recordId) {
    throw Object.assign(new Error(extractApiMessage(data) || "Unable to create the Gmail email record."), {
      status: response.status
    });
  }
  const result = { ...record, _id: recordId, Type: type, EmailData: sanitizeEmailAddinData(email), Documents: documents };
  // Gmail payloads stay in expiring memory sessions rather than the Outlook disk cache.
  return result;
}

const gmailSessions = new Map();
const sessionLifetime = 15 * 60 * 1000;

function createGmailImportLaunch(actionId, payload, owner) {
  if (gmailSessions.size >= 200) throw new Error("The import service is busy. Try again shortly.");
  const sessionId = randomUUID();
  gmailSessions.set(sessionId, {
    payload,
    owner,
    expiresAt: Date.now() + sessionLifetime
  });
  setTimeout(() => gmailSessions.delete(sessionId), sessionLifetime).unref();
  const route = actionId === "add-job" ? "/jobs" : actionId === "add-contact" ? "/contacts" : "/candidates";
  const url = new URL(route, APP_HOST);
  url.searchParams.set("source", "gmail-extension");
  url.searchParams.set("action", actionId);
  url.searchParams.set("outlookImportSessionId", sessionId);
  url.searchParams.set("outlookImportApiHost", ADDIN_PUBLIC_URL);
  return url.href;
}

app.get("/api/gmail/import-session/:sessionId", (req, res) => {
  const token = readAccessToken(req);
  if (!token) return res.status(401).json({ message: "TrackTalents sign-in is required." });
  const session = gmailSessions.get(req.params.sessionId);
  if (!session || session.expiresAt <= Date.now()) {
    return res.status(410).json({ message: "This Gmail import expired. Import the email again." });
  }
  if (session.owner !== req.gmailOwner) {
    return res.status(403).json({ message: "This import belongs to a different TrackTalents account." });
  }
  res.json(session.payload);
});

app.post("/api/gmail/email-action", async (req, res) => {
  const accessToken = readAccessToken(req);
  const { action, emailContext, attachments = [] } = req.body || {};

  if (!accessToken) return res.status(401).json({ message: "TrackTalents sign-in is required." });
  if (!["add-job", "add-contact", "submit-resume-contact", "link-email"].includes(action)
    || !emailContext?.messageId || !Array.isArray(attachments)) {
    return res.status(400).json({ message: "A valid Gmail action and message are required." });
  }

  if (attachments.length > 10) return res.status(400).json({ message: "Choose up to 10 attachments." });
  try {
    const type = action === "add-job" ? "job" : action === "link-email" ? "email" : "contact";
    let parserResult = null;
    const warnings = [];
    if (type !== "email") {
      try {
        const { body, attachmentTitle } = await buildGmailParserInput(emailContext, attachments, warnings);
        const sender = gmailParticipant(emailContext.from);
        const response = await fetch(new URL("/api/email/parse", EMAIL_PARSER_API_URL), {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            parse_type: type, source: "gmail_extension", subject: emailContext.subject,
            from_name: sender.Name, from_email: sender.Email,
            to: gmailRecipients(emailContext.to).map(recipient => recipient.Email),
            cc: gmailRecipients(emailContext.cc).map(recipient => recipient.Email),
            sent_at: emailContext.sentAt, message_id: emailContext.messageId,
            thread_id: emailContext.threadId, body
          }),
          signal: AbortSignal.timeout(API_REQUEST_TIMEOUT_MS)
        });
        const parsed = await readApiResponse(response);
        if (!response.ok || !parsed?.structured_data) throw new Error("Email parsing failed. Review the form manually.");
        parserResult = {
          ...parsed,
          structured_data: {
            ...parsed.structured_data,
            job_title: firstNonEmpty(parsed.structured_data.job_title, parsed.structured_data.jobTitle,
              parsed.structured_data.title, attachmentTitle) || ""
          }
        };
      } catch {
        warnings.push("Email parsing failed. Review the form manually.");
      }
    }
    const userId = typeof req.body?.userId === "string" ? req.body.userId.trim() : "";
    const documents = [];
    for (const attachment of attachments) {
      const id = await uploadAttachmentToTrackTalents(attachment, accessToken);
      documents.push(buildImportedDocument(attachment, id, userId));
    }
    const record = await createGmailEmailRecord(type, emailContext, documents, accessToken);
    if (action === "link-email") {
      return res.json({ recordId: record._id, documents });
    }
    const sender = gmailParticipant(emailContext.from);
    const reply = gmailParticipant(emailContext.replyTo);
    const payload = {
      actionId: action, source: "gmail-extension", messageId: emailContext.messageId,
      contextId: emailContext.contextId, importedAt: new Date().toISOString(),
      emailContext: {
        ...emailContext, fromName: sender.Name, fromEmail: sender.Email,
        replyToName: reply.Name, replyToEmail: reply.Email
      },
      emailAddinRecord: record, documents,
      parsedResumeData: parserResult ? buildParsedResumeDataFromEmailParser(action, parserResult) : null,
      emailParserResult: parserResult,
      warnings: [...warnings, ...(Array.isArray(parserResult?.warnings) ? parserResult.warnings : [])]
    };
    res.json({ launchUrl: createGmailImportLaunch(action, payload, req.gmailOwner), warnings });
  } catch (error) {
    res.status(error?.status === 401 ? 401 : 502).json({ message: error.message || "Unable to prepare the Gmail action." });
  }
});

async function buildGmailParserInput(context, attachments, warnings) {
  const body = context.bodyHtml || context.bodyPreview || "";
  if (!attachments.length) return { body };
  const sections = [];
  const titles = new Set();
  let remaining = 24000;
  for (const attachment of attachments.slice(0, 5)) {
    if (remaining <= 0) break;
    const text = /\.txt$/i.test(attachment.name || "")
      ? decodeAttachmentBuffer(attachment).subarray(0, 24000).toString("utf8").trim()
      : await readGmailAttachmentText(attachment);
    if (!text) continue;
    const snippet = text.slice(0, remaining);
    sections.push(`Attachment: ${String(attachment.name || "").replace(/[\r\n]/g, " ")}\n${snippet}`);
    for (const match of snippet.matchAll(/^\s*(?:job title|position title|role title)\s*:\s*([^\r\n|]{1,100})/gim)) {
      if (match[1].trim()) titles.add(match[1].trim());
    }
    remaining -= snippet.length;
  }
  if (sections.length !== attachments.length || remaining === 0) {
    warnings.push("Some attachment text could not be included. Review the original files before saving.");
  }
  if (!sections.length) return { body };

  const escapeHtml = value => value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const evidence = sections.map(section => `<pre>${escapeHtml(section)}</pre>`).join("");
  return {
    body: evidence + (context.bodyHtml || `<pre>${escapeHtml(body)}</pre>`),
    attachmentTitle: titles.size === 1 ? [...titles][0] : undefined
  };
}

function splitFullName(fullName) {
  const [firstName, ...lastNameParts] = String(fullName || "").trim().split(/\s+/).filter(Boolean);
  return {
    firstName: firstName || "",
    lastName: lastNameParts.join(" ")
  };
}

function firstNonEmpty(...values) {
  return values.find((value) => {
    if (Array.isArray(value)) {
      return value.length > 0;
    }

    return value !== undefined && value !== null && String(value).trim() !== "";
  });
}

function normalizePayType(value) {
  const text = String(value || "").toLowerCase();
  if (!text) {
    return "";
  }

  if (/\b(hour|hourly|\/hr|\/hour|w2|c2c)\b/.test(text)) {
    return "Hourly";
  }

  if (/\b(year|yearly|annual|annum|salary)\b/.test(text)) {
    return "Yearly";
  }

  if (/\b(month|monthly)\b/.test(text)) {
    return "Monthly";
  }

  return "";
}

function buildParsedResumeDataFromEmailParser(actionId, parserResult) {
  const data = parserResult?.structured_data || {};

  if (actionId === "add-contact" || actionId === "submit-resume-contact") {
    const nameParts = splitFullName(data.full_name);

    return {
      FirstName: data.first_name || nameParts.firstName,
      LastName: data.last_name || nameParts.lastName,
      JobTitle: data.job_title || "",
      CompanyName: data.company_name || "",
      Notes: data.notes || "",
      Contact: {
        Email1: data.email || "",
        CellNumber: data.cell_number || "",
        WorkNumber: data.work_number || "",
        DirectNumber: "",
        StreetAddress: data.street_address || "",
        City: data.city || "",
        State: data.state || "",
        PostalCode: data.postal_code || "",
        Country: data.country || "USA"
      },
      StreetAddress: data.street_address || "",
      City: data.city || "",
      State: data.state || "",
      PostalCode: data.postal_code || "",
      Country: data.country || "USA",
      EmailParserData: data,
      EmailParserConfidence: parserResult?.confidence_summary || ""
    };
  }

  const requiredSkills = Array.isArray(data.required_skills) ? data.required_skills : [];
  const preferredSkills = Array.isArray(data.preferred_skills) ? data.preferred_skills : [];
  const salaryOrBudget = data.salary_or_budget || "";
  const yearsOfExperience = firstNonEmpty(data.years_of_experience, data.experience_required, "");
  const payType = firstNonEmpty(data.pay_type, normalizePayType(salaryOrBudget), "");

  return {
    JobTitle: data.job_title || "",
    CompanyName: data.company_name || "",
    ClientName: data.company_name || "",
    Location: data.location || "",
    WorkMode: data.work_mode || "",
    EmploymentType: data.employment_type || "",
    ExperienceRequired: data.experience_required || "",
    ExperienceLevel: data.experience_level || "",
    YearsOfExperience: yearsOfExperience || "",
    NoOfOpenings: data.no_of_openings || "",
    PayRate: data.pay_rate || salaryOrBudget,
    ClientRate: data.client_rate || salaryOrBudget,
    PayType: payType || "",
    JobType: data.job_type || "",
    SalaryOrBudget: salaryOrBudget,
    NoticePeriod: data.notice_period || "",
    JobSummary: data.job_summary || "",
    JobDescription: data.job_description_raw || data.job_summary || "",
    RequiredSkills: requiredSkills,
    PreferredSkills: preferredSkills,
    skills: [...requiredSkills, ...preferredSkills]
      .map((skill) => String(skill || "").trim())
      .filter(Boolean)
      .map((skill) => ({ skill })),
    EmailParserData: data,
    EmailParserConfidence: parserResult?.confidence_summary || ""
  };
}


};
