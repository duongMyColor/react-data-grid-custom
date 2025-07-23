import { useMemo, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import * as XLSX from 'xlsx';
import { css } from '@linaria/core';

import { DataGrid, textEditor, type Column, type DataGridHandle, type SortColumn } from '../../src';
import { useDirection } from '../directionContext';
import { exportToCsv, exportToPdf } from '../exportUtils';

const toolbarClassname = css`
  display: flex;
  justify-content: flex-end;
  gap: 8px;
  margin-block-end: 8px;
`;

const dialogContainerClassname = css`
  position: absolute;
  inset: 0;
  display: flex;
  place-items: center;
  background: rgba(0, 0, 0, 0.1);
  > dialog {
    width: 300px;
    > input {
      width: 100%;
    }
    > menu {
      text-align: end;
    }
  }
`;

const dateFormatter = new Intl.DateTimeFormat(navigator.language);
const currencyFormatter = new Intl.NumberFormat(navigator.language, {
  style: 'currency',
  currency: 'eur'
});

interface Row {
  id: number;
  title: string;
  client: string;
  area: string;
  country: string;
  contact: string;
  assignee: string;
  progress: number;
  startTimestamp: number;
  endTimestamp: number;
  budget: number;
  transaction: string;
  account: string;
  version: string;
  available: boolean;
}

interface SummaryRow {
  id: string;
  totalCount: number;
  yesCount: number;
}

function rowKeyGetter(row: Row) {
  return row.id;
}

function CommonFeatures() {
  const direction = useDirection();
  const [rows, setRows] = useState<Row[]>([]);
  const [columns, setColumns] = useState<Column<Row>[]>([]);
  const [sortColumns, setSortColumns] = useState<readonly SortColumn[]>([]);
  const [selectedRows, setSelectedRows] = useState<ReadonlySet<number>>(() => new Set());
  const [isExporting, setIsExporting] = useState(false);
  const gridRef = useRef<DataGridHandle>(null);
  // const columns = useMemo(() => getColumns(countries, direction), [direction]);

  const summaryRows = useMemo<readonly SummaryRow[]>(() => {
    return [
      {
        id: 'summary',
        totalCount: rows.length,
        yesCount: rows.filter((r) => r.available).length
      }
    ];
  }, [rows]);

  const sortedRows = useMemo(() => {
    if (sortColumns.length === 0) return rows;
    return [...rows].sort((a, b) => {
      for (const sort of sortColumns) {
        const key = sort.columnKey as keyof Row;
        const dir = sort.direction === 'ASC' ? 1 : -1;
        const valA = a[key];
        const valB = b[key];
        if (valA === valB) continue;
        if (typeof valA === 'string') return dir * valA.localeCompare(valB as string);
        if (typeof valA === 'number') return dir * ((valA as number) - (valB as number));
        if (typeof valA === 'boolean') return dir * (valA === valB ? 0 : valA ? 1 : -1);
      }
      return 0;
    });
  }, [rows, sortColumns]);

  function handleExportToCsv() {
    flushSync(() => setIsExporting(true));
    exportToCsv(gridRef.current!.element!, 'Exported.csv');
    flushSync(() => setIsExporting(false));
  }

  async function handleExportToPdf() {
    flushSync(() => setIsExporting(true));
    await exportToPdf(gridRef.current!.element!, 'Exported.pdf');
    flushSync(() => setIsExporting(false));
  }
  function getDynamicColumns(data: Row[]): Column<Row>[] {
    if (data.length === 0) return [];

    return Object.keys(data[0]).map((key) => ({
      key,
      name: key,
      renderEditCell: textEditor,
      editable: true
    }));
  }

  function handleExcelUpload(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target!.result as ArrayBuffer);
      const workbook = XLSX.read(data, { type: 'array' });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const json: Row[] = XLSX.utils.sheet_to_json(sheet, { defval: '' });

      if (json.length === 0) {
        alert('❌ File Excel rỗng.');
        return;
      }

      const parsed: Row[] = json.map((item, idx) => ({
        id: idx,
        ...item
      }));

      setRows(parsed);
      setSelectedRows(new Set());
      setSortColumns([]);
      setColumns(getDynamicColumns(parsed));
    };
    reader.readAsArrayBuffer(file);
  }

  return (
    <>
      <div className={toolbarClassname}>
        <input type="file" accept=".xlsx, .xls" onChange={handleExcelUpload} />
        <button type="button" onClick={handleExportToCsv}>
          Export to CSV
        </button>
        <button type="button" onClick={handleExportToPdf}>
          Export to PDF
        </button>
      </div>
      <DataGrid
        ref={gridRef}
        aria-label="Excel Upload Grid"
        rowKeyGetter={rowKeyGetter}
        columns={columns}
        rows={sortedRows}
        defaultColumnOptions={{ sortable: true, resizable: true }}
        selectedRows={selectedRows}
        onSelectedRowsChange={setSelectedRows}
        onRowsChange={setRows}
        sortColumns={sortColumns}
        onSortColumnsChange={setSortColumns}
        topSummaryRows={summaryRows}
        bottomSummaryRows={summaryRows}
        className="fill-grid"
        direction={direction}
        enableVirtualization={!isExporting}
      />
    </>
  );
}

export const Route = createFileRoute({
  component: CommonFeatures
});
