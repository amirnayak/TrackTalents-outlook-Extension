const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const source = fs.readFileSync(require.resolve('../public/taskpane.js'), 'utf8');
const serverSource = fs.readFileSync(require.resolve('../scripts/dev-server.js'), 'utf8');

function extract(name) {
  const functionStart = source.indexOf(`function ${name}(`);
  assert.ok(functionStart >= 0, `${name} exists`);
  const start = source.slice(Math.max(0, functionStart - 6), functionStart) === 'async '
    ? functionStart - 6
    : functionStart;
  const remainingSource = source.slice(functionStart + 1);
  const nextFunction = remainingSource.search(/\n(?:async )?function /);
  const end = nextFunction < 0 ? -1 : functionStart + 1 + nextFunction;
  return source.slice(start, end < 0 ? undefined : end);
}

test('email parser waits for the complete Outlook HTML body and preserves message metadata', async () => {
  const fullHtml = '<p>Complete email body from Outlook</p>';
  const office = {
    AsyncResultStatus: { Succeeded: 'succeeded' },
    CoercionType: { Html: 'html', Text: 'text' },
    context: {
      mailbox: {
        item: {
          body: {
            getAsync: (coercionType, callback) => {
              setTimeout(() => callback({
                status: 'succeeded',
                value: coercionType === 'html' ? fullHtml : 'Complete email body from Outlook'
              }), 5);
            }
          }
        }
      }
    }
  };
  const context = vm.createContext({
    state: {
      currentItem: {
        subject: 'Staff Engineer role',
        from: { displayName: 'Priya Sharma', email: 'priya@example.com' },
        to: [{ email: 'recruiter@example.com' }],
        cc: [{ email: 'manager@example.com' }],
        sentAt: '2026-12-04T10:00:00Z',
        itemId: 'office-item-id',
        messageId: '<internet-message-id@example.com>',
        conversationId: 'outlook-conversation-id',
        bodyPreview: 'Short preview',
        bodyHtml: ''
      }
    },
    getEmailAddinRecordType: () => 'job',
    isProbablyHtmlBody: (value) => /<[^>]+>/.test(value),
    toPlainString: (value) => (typeof value === 'string' ? value.trim() : ''),
    normalizeRecipientList: (recipients) => recipients || [],
    Office: office,
    window: {
      setTimeout,
      clearTimeout,
      Office: office
    }
  });

  vm.runInContext(
    [
      extract('readOfficeItemBody'),
      extract('getCurrentEmailBodyForStorage'),
      extract('buildEmailParserRequest')
    ].join('\n'),
    context
  );
  const payload = await context.buildEmailParserRequest('add-job');

  assert.deepEqual(JSON.parse(JSON.stringify(payload)), {
    parse_type: 'job',
    source: 'outlook_extension',
    subject: 'Staff Engineer role',
    from_name: 'Priya Sharma',
    from_email: 'priya@example.com',
    to: ['recruiter@example.com'],
    cc: ['manager@example.com'],
    sent_at: '2026-12-04T10:00:00Z',
    message_id: '<internet-message-id@example.com>',
    thread_id: 'outlook-conversation-id',
    body_html: fullHtml,
    body_text: null
  });
});

test('email parser keeps contact actions on the complete plain-text Outlook body', async () => {
  const fullText = 'Ravi Patel is the hiring manager at Acme. Email: ravi@acme.example.';
  const office = {
    AsyncResultStatus: { Succeeded: 'succeeded' },
    CoercionType: { Html: 'html', Text: 'text' },
    context: {
      mailbox: {
        item: {
          body: {
            getAsync: (coercionType, callback) => {
              setTimeout(() => callback({
                status: 'succeeded',
                value: coercionType === 'html' ? '' : fullText
              }), 5);
            }
          }
        }
      }
    }
  };
  const context = vm.createContext({
    state: {
      currentItem: {
        subject: 'Hiring contact',
        from: { displayName: 'Ravi Patel', email: 'ravi@acme.example' },
        to: [],
        cc: [],
        bodyPreview: '',
        bodyHtml: ''
      }
    },
    getEmailAddinRecordType: (actionId) =>
      ['add-contact', 'submit-resume-contact'].includes(actionId) ? 'contact' : 'job',
    isProbablyHtmlBody: (value) => /<[^>]+>/.test(value),
    toPlainString: (value) => (typeof value === 'string' ? value.trim() : ''),
    normalizeRecipientList: (recipients) => recipients || [],
    Office: office,
    window: {
      setTimeout,
      clearTimeout,
      Office: office
    }
  });

  vm.runInContext(
    [
      extract('readOfficeItemBody'),
      extract('getCurrentEmailBodyForStorage'),
      extract('buildEmailParserRequest')
    ].join('\n'),
    context
  );

  for (const actionId of ['add-contact', 'submit-resume-contact']) {
    const payload = await context.buildEmailParserRequest(actionId);
    assert.equal(payload.parse_type, 'contact');
    assert.equal(payload.body_html, null);
    assert.equal(payload.body_text, fullText);
  }
});

test('extension defaults to the active Railway email parser service', () => {
  assert.match(
    serverSource,
    /https:\/\/tracktalents-email-parser-production\.up\.railway\.app/
  );
  assert.doesNotMatch(serverSource, /tracktalents-ai-production\.up\.railway\.app/);
});
