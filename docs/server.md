# Server and custom functions

## On the server

`@ccomkhj/xlsx-ts/core` has no React and no DOM. Use it in server components, route handlers, jobs and tests. (The main entry is a client module, so import `Workbook` from `/core` in server code.)

```ts
import { readXlsx, sheetToCsv, Workbook, writeXlsx } from '@ccomkhj/xlsx-ts/core';

export async function POST(req: Request) {
  const wb = readXlsx(await req.arrayBuffer());
  const s = wb.sheets[0];
  wb.setRange(s, 0, 5, [['Total'], ['=SUM(B:B)']]);
  console.log(s.value(1, 5), sheetToCsv(s).length);
  return new Response(writeXlsx(wb) as BodyInit, {
    headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  });
}
```

Add your own functions once, before calculating, on every side that calculates:

```ts
import { defineFunction } from '@ccomkhj/xlsx-ts/core';

// 's' = plain value: errors pass through and arrays are handled for you
defineFunction('NETPRICE', 'Custom', 'gross, [rate]', 'Price without tax', 's', ([gross, rate]) => Number(gross) / (1 + Number(rate ?? 0.19)));
```
