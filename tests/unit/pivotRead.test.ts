import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { computePivot, readXlsx, savePivot, setInput, Workbook, writeXlsx, type Pivot } from '../../src/core/index.js';

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CACHE = (more = '') => `<pivotCacheDefinition xmlns="${M}"><cacheSource type="worksheet"><worksheetSource ref="A1:E7" sheet="Data"/></cacheSource><cacheFields count="7">
<cacheField name="Date"><sharedItems containsDate="1" count="6"><d v="2024-01-05T00:00:00"/></sharedItems><fieldGroup par="5" base="0"><rangePr groupBy="months" startDate="2024-01-05T00:00:00" endDate="2025-02-02T00:00:00"/><groupItems count="14"><s v="&lt;1/5/2024"/><s v="Jan"/><s v="Feb"/><s v="Mar"/><s v="Apr"/><s v="May"/><s v="Jun"/><s v="Jul"/><s v="Aug"/><s v="Sep"/><s v="Oct"/><s v="Nov"/><s v="Dec"/><s v="&gt;2/2/2025"/></groupItems></fieldGroup></cacheField>
<cacheField name="Region"><sharedItems count="3"><s v="North"/><s v="South"/><m/></sharedItems></cacheField><cacheField name="Code"><sharedItems containsNumber="1" count="2"><n v="1"/><n v="2"/></sharedItems></cacheField><cacheField name="Sales"><sharedItems containsNumber="1"/></cacheField><cacheField name="Cost"><sharedItems containsNumber="1"/></cacheField>
<cacheField name="Years" databaseField="0"><fieldGroup base="0"><rangePr groupBy="years" startDate="2024-01-05T00:00:00" endDate="2025-02-02T00:00:00"/><groupItems count="4"><s v="&lt;1/5/2024"/><s v="2024"/><s v="2025"/><s v="&gt;2/2/2025"/></groupItems></fieldGroup></cacheField>
<cacheField name="Margin" formula="(Sales-Cost)/Sales" databaseField="0"/></cacheFields>${more}</pivotCacheDefinition>`;
const items = (...x: string[]) => `<items count="${x.length + 1}">${x.map((q) => `<item ${q}/>`).join('')}<item t="default"/></items>`;
const DEF = (o: { data?: string; filters?: string; region?: string } = {}) => `<pivotTableDefinition xmlns="${M}" name="PivotTable1" cacheId="1" colGrandTotals="1" rowGrandTotals="0"><location ref="A3:C8" firstHeaderRow="0" firstDataRow="1" firstDataCol="1" rowPageCount="1" colPageCount="1"/><pivotFields count="7">
<pivotField axis="axisRow" showAll="0" defaultSubtotal="0">${items('x="0"', 'x="1"', 'x="2"')}</pivotField><pivotField axis="axisPage" multipleItemSelectionAllowed="1" showAll="0">${o.region ?? items('x="0"', 'x="1"', 'h="1" x="2"')}</pivotField><pivotField/><pivotField dataField="1"/><pivotField/><pivotField axis="axisRow" sortType="descending">${items('x="1" sd="0"', 'x="2"')}</pivotField><pivotField dataField="1" dragToRow="0"/></pivotFields>
<rowFields count="2"><field x="5"/><field x="0"/></rowFields><colFields count="1"><field x="-2"/></colFields><pageFields count="1"><pageField fld="1" hier="-1"/></pageFields><dataFields count="2">${o.data ?? '<dataField name="Sum of Sales" fld="3" numFmtId="3"/><dataField name="Margin %" fld="6" numFmtId="9"/>'}</dataFields>${o.filters ?? ''}</pivotTableDefinition>`;
async function open(def: string, cache = CACHE()) {
  const wb = new Workbook(); wb.renameSheet(wb.sheets[0], 'Data'); const s = wb.sheets[0], p = wb.addSheet('Pivot');
  [['Date', 'Region', 'Code', 'Sales', 'Cost'], ['2024-01-05', 'North', 1, 100, 60], ['2024-01-20', 'South', 2, 200, 50], ['2024-02-02', 'North', 1, 300, 90], ['2025-01-01', 'South', 1, 400, 100], ['2025-02-02', '', 2, 500, 5], ['2025-02-01', 'North', 2, 600, 300]].forEach((q, i) => q.forEach((v, j) => setInput(s, i, j, String(v)))); setInput(p, 2, 0, 'Row Labels');
  const z = unzipSync(writeXlsx(wb)); delete z['docProps/app.xml']; z['xl/pivotTables/pivotTable1.xml'] = strToU8(def); z['xl/pivotCache/pivotCacheDefinition1.xml'] = strToU8(cache);
  z['xl/pivotTables/_rels/pivotTable1.xml.rels'] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`);
  const rel = 'xl/worksheets/_rels/sheet2.xml.rels', old = z[rel] ? strFromU8(z[rel]) : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'; z[rel] = strToU8(old.replace('</Relationships>', `<Relationship Id="rIdP" Type="${R}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`));
  return (await readXlsx(zipSync(z))).sheets[1];
}
describe('PivotTables from Excel', () => {
  it('open live, with groups, filters, sorting, collapsed items and calculated fields', async () => {
    const s = await open(DEF()), p = s.meta.pivots[0] as Pivot; expect(s.value(2, 0)).toBe('Row Labels');
    expect(p).toMatchObject({ name: 'PivotTable1', source: 'Data!$A$1:$E$7', r: 0, c: 0, layout: 'compact', grandRows: true, grandCols: false, filters: [{ field: 'Region', values: ['North', 'South'] }], rows: [{ field: 'Date', group: 'years', sort: 'desc', collapsed: ['2024'] }, { field: 'Date', group: 'months', subtotal: false }], calcs: [{ name: 'Margin', formula: '=(Sales-Cost)/Sales' }], values: [{ field: 'Sales', agg: 'sum', nf: '#,##0' }, { field: 'Margin', nf: '0%', name: 'Margin %' }] });
    expect(computePivot(s.wb, p, s).cells.slice(3).map((r) => r.map((c) => c.v))).toEqual([[2025, 1000, 0.6], ['Jan', 400, 0.75], ['Feb', 600, 0.5], [2024, 600, 2 / 3], ['Grand Total', 1600, 0.625]]);
    savePivot(s.wb, s, { ...p, filters: [{ field: 'Region', values: ['North'] }] }); expect(s.value(0, 1)).toBe('North'); expect(s.value(3, 1)).toBe(600);
  });
  it('stay plain cells when they use something that would change on refresh', async () => {
    expect((await open(DEF())).meta.pivots).toHaveLength(1);
    for (const [d, c] of [[DEF({ data: '<dataField name="x" fld="3" showDataAs="index"/>' })], [DEF({ filters: '<filters count="1"><filter fld="1" type="count" id="1"/></filters>' })], [DEF(), CACHE('<calculatedItems><calculatedItem formula="1"/></calculatedItems>')], [DEF(), CACHE().replace('sheet="Data"', 'sheet="Data" r:id="rId9" xmlns:r="x"')], [DEF(), CACHE().replace('name="Sales"', 'name="Gone"')], ['<broken', CACHE()]] as const) { const s = await open(d, c); expect(s.meta.pivots).toEqual([]); expect(s.value(2, 0)).toBe('Row Labels'); }
  });
});
