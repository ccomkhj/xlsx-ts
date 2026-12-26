# Collaboration

## Work together

One `CollabHost` per document orders the edits; each browser runs a `Collab`. Edits show immediately, merge by cell and by setting, follow rows and columns that others insert or delete, and undo takes back only your own changes. After a dropped connection the client resumes where it was.

```tsx
'use client';
import { useEffect, useState } from 'react';
import { connectCollab, Spreadsheet, Workbook } from '@ccomkhj/xlsx-ts';

export function Shared({ url, name }: { url: string; name: string }) {
  const [collab, setCollab] = useState<ReturnType<typeof connectCollab>>();
  useEffect(() => { const c = connectCollab(new Workbook(), url, { name }); setCollab(c); return () => c.disconnect(); }, [url, name]);
  return collab ? <Spreadsheet collab={collab} user={name} height="100vh" /> : null;
}
```

The server, here with [`ws`](https://www.npmjs.com/package/ws):

```js
import { WebSocketServer } from 'ws';
import { CollabHost, toJSON } from '@ccomkhj/xlsx-ts/core';

const host = new CollabHost(await loadSnapshot(), {
  onChange: (h) => saveSoon(toJSON(h.workbook)),
  allow: (user) => user.role !== 'viewer',
});
new WebSocketServer({ port: 4000 }).on('connection', async (ws, req) => {
  ws.pause();
  const user = await signedInUser(req); // e.g. { name: 'Sam', role: 'editor' }
  ws.resume();
  if (!user) return ws.close();
  const link = host.connect((m) => ws.send(m), user);
  ws.on('message', (m) => link.receive(String(m)));
  ws.on('close', link.close);
});
```

`loadSnapshot`, `saveSoon` and `signedInUser` are yours. What you pass to `connect` is what `allow` receives, and its `name` is the one other people see. Next.js route handlers don't hold WebSockets, so run the host as a small separate process.
