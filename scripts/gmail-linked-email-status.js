// Gmail-only read path. Outlook's list/link endpoints and payloads stay unchanged.
module.exports = function registerGmailLinkedEmailStatus(app, dependencies) {
  const { API_HOST, API_REQUEST_TIMEOUT_MS, readAccessToken, readApiResponse } = dependencies;
  app.post('/api/gmail/linked-email-status', async (req, res) => {
    const token = readAccessToken(req);
    if (!token) return res.status(401).json({ message: 'TrackTalents sign-in is required.' });
    const { account, messageId, recordId = '', records } = req.body || {};
    if (typeof account !== 'string' || !account.trim() || typeof messageId !== 'string' || !messageId ||
        !Array.isArray(records) || records.length > 50 || records.some(record =>
          !['contacts', 'candidates'].includes(record?.type) || typeof record?.id !== 'string' || !record.id)) {
      return res.status(400).json({ message: 'A Gmail account, message, and valid Contacts or Candidates are required.' });
    }
    try {
      const linked = await Promise.all(records.map(async record => {
        const response = await fetch(new URL(`Activities/${encodeURIComponent(record.id)}/EntityID`, API_HOST), {
          headers: { Authorization: `Bearer ${token}` }, signal: AbortSignal.timeout(API_REQUEST_TIMEOUT_MS),
        });
        if (!response.ok) throw Object.assign(new Error('Unable to check already-linked records. Try again.'), { status: response.status });
        const payload = await readApiResponse(response);
        const notes = Array.isArray(payload) ? payload : Array.isArray(payload?.data) ? payload.data : null;
        if (!notes) throw new Error('TrackTalents returned an invalid activity list. Try again.');
        const exists = notes.some(note => {
          const description = String(note?.NoteDescription || '');
          const marker = description.match(/^Gmail Email Context: (.+)$/m);
          if (marker) {
            try {
              const context = JSON.parse(marker[1]);
              return context.account === account.trim().toLowerCase() && context.messageId === messageId;
            } catch { return false; }
          }
          // Older Gmail versions stored the prepared record ID locally rather than a context marker.
          const previous = description.match(/Email Add-in Record ID:\s*([a-zA-Z0-9-]+)/i);
          return typeof recordId === 'string' && recordId && previous?.[1] === recordId;
        });
        return exists ? `${record.type}:${record.id}` : null;
      }));
      res.json({ linked: linked.filter(Boolean) });
    } catch (error) {
      res.status([401, 403].includes(error.status) ? error.status : 502).json({ message: error.message || 'Unable to check linked emails.' });
    }
  });
};
