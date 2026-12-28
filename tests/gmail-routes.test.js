const assert = require('node:assert/strict');
const { test } = require('node:test');
const express = require('express');
const register = require('../scripts/gmail-routes');

test('Gmail imports validate the account, preserve data, expire safely, and keep errors recoverable', async () => {
  const app = express();
  app.use(express.json());
  const originalFetch = global.fetch;
  const uploads = [];
  const emailRecords = [];
  global.fetch = async (url, options) => {
    const parsed = new URL(url);
    if (parsed.hostname !== 'api.example.test') return originalFetch(url, options);
    if (parsed.pathname.endsWith('/main')) {
      const token = options.headers.Authorization;
      if (token === 'Bearer invalid') return Response.json({}, { status: 401 });
      return Response.json({ Id: token === 'Bearer different-tenant' ? 'tenant-b' : 'tenant-a' });
    }
    if (parsed.pathname.endsWith('/EmailAddinRecord')) { emailRecords.push(JSON.parse(options.body)); return Response.json({ _id: 'email-record' }); }
    throw new Error('Unexpected API request');
  };
  register(app, {
    API_HOST: 'https://api.example.test/api/',
    APP_HOST: 'https://newtest.tracktalents.com',
    ADDIN_PUBLIC_URL: 'https://backend.example.test',
    EMAIL_PARSER_API_URL: 'https://api.example.test',
    API_REQUEST_TIMEOUT_MS: 1000,
    readAccessToken: req => (req.headers.authorization || '').replace(/^Bearer /, ''),
    uploadAttachmentToTrackTalents: async attachment => { uploads.push(attachment.name); return 'file-id'; },
    parseResumeWithTrackTalents: async () => ({ Data: { FirstName: 'Test', Contact: { Email1: 'test@example.invalid' } } }),
    buildImportedDocument: (attachment, id, userId) => ({ DocumentName: attachment.name, DocumentGuid: id, UserId: userId }),
    decodeAttachmentBuffer: attachment => Buffer.from(attachment.content, 'base64'),
    readApiResponse: response => response.json(),
    buildEmailAddinRecordPayload: email => ({ EmailData: email }),
    normalizeEmailAddinRecord: value => value,
    pickFirstString: (...values) => values.find(value => typeof value === 'string' && value),
    extractApiMessage: value => value.message,
    sanitizeEmailAddinData: value => value,
  });
  const server = app.listen(0, '127.0.0.1');
  await new Promise(resolve => server.once('listening', resolve));
  const origin = `http://127.0.0.1:${server.address().port}`;
  const request = (path, token, body) => originalFetch(origin + path, {
    method: body ? 'POST' : 'GET',
    headers: { ...(token ? { Authorization: `Bearer ${token}` } : {}), 'Content-Type': 'application/json' },
    body: body ? JSON.stringify(body) : undefined,
  });
  try {
    assert.equal((await request('/api/gmail/candidate/import')).status, 401);
    assert.equal((await request('/api/gmail/candidate/import', 'invalid', {})).status, 401);
    const resume = { id: 'r', name: 'resume.txt', contentFormat: 'base64', content: Buffer.from('Test Person\nMobile: (919) 555-0100 | test@example.invalid').toString('base64') };
    const context = { messageId: 'email-a', contextId: 'thread-a', bodyHtml: '<p>Source email</p>' };
    const response = await request('/api/gmail/candidate/import', 'valid', {
      source: 'gmail-extension', action: 'source-resume-job', selectedResumeId: 'r', attachments: [resume], emailContext: context,
    });
    assert.equal(response.status, 200, await response.clone().text());
    const url = new URL((await response.json()).launchUrl);
    assert.equal(url.origin, 'https://newtest.tracktalents.com');
    assert.equal(url.searchParams.get('source'), 'gmail-extension');
    assert.equal(url.searchParams.get('action'), 'source-resume-job');
    assert.ok(!url.href.includes('valid') && !url.href.includes(resume.content));
    const id = url.searchParams.get('outlookImportSessionId');
    const path = `/api/gmail/import-session/${id}`;
    assert.equal((await request(path)).status, 401);
    assert.equal((await request(path, 'different-tenant')).status, 403);
    const restored = await request(path, 'same-tenant-new-token');
    assert.equal(restored.status, 200);
    const payload = await restored.json();
    assert.equal(payload.parsedResumeData.FirstName, 'Test');
    assert.equal(payload.parsedResumeData.Contact.CellNumber, '(919) 555-0100');
    assert.equal(payload.parsedResumeData.Resumes[0].ResumeId, 'file-id');
    assert.equal(payload.emailContext.bodyHtml, context.bodyHtml);
    assert.deepEqual(uploads, ['resume.txt']);
    assert.equal((await request('/api/gmail/import-session/unknown', 'valid')).status, 410);
    const linked = await request('/api/gmail/email-action', 'valid', {
      action: 'link-email', userId: 'user-1', attachments: [resume],
      emailContext: { ...context, bodyPreview: 'Text fallback', cc: 'cc@example.com', bcc: 'bcc@example.com', sentAt: '2026-12-28T00:00:00Z' },
    });
    assert.equal(linked.status, 200, await linked.clone().text());
    const prepared = await linked.json();
    assert.equal(prepared.recordId, 'email-record');
    assert.equal(prepared.documents[0].UserId, 'user-1');
    assert.equal(prepared.documents[0].DocumentGuid, 'file-id');
    const email = emailRecords.at(-1).EmailData;
    assert.equal(email.Body, context.bodyHtml);
    assert.equal(email.BodyText, 'Text fallback');
    assert.equal(email.BodyHtml, undefined);
    assert.equal(email.MessageId, context.messageId);
    assert.equal(email.Cc[0].Email, 'cc@example.com');
    assert.equal(email.Bcc[0].Email, 'bcc@example.com');
    const noAttachment = await request('/api/gmail/email-action', 'valid', {
      action: 'submit-resume-contact', attachments: [],
      emailContext: { ...context, from: 'Sender <sender@example.com>', replyTo: 'reply@example.com' },
    });
    assert.equal(noAttachment.status, 200, await noAttachment.clone().text());
    const noAttachmentUrl = new URL((await noAttachment.json()).launchUrl);
    assert.equal(noAttachmentUrl.pathname, '/candidates');
    assert.equal(noAttachmentUrl.searchParams.get('action'), 'submit-resume-contact');
    const recoveredSubmission = await request('/api/gmail/import-session/' + noAttachmentUrl.searchParams.get('outlookImportSessionId'), 'valid');
    const submission = await recoveredSubmission.json();
    assert.deepEqual(submission.documents, []);
    assert.equal(submission.emailContext.fromEmail, 'sender@example.com');
    assert.equal(submission.emailContext.replyToEmail, 'reply@example.com');
    assert.equal(submission.selectedResumeName, undefined);


  } finally {
    global.fetch = originalFetch;
    await new Promise(resolve => server.close(resolve));
  }
});
