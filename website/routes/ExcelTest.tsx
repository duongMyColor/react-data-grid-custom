import type React from 'react';
import { useCallback, useState } from 'react';
import jsPDF from 'jspdf';
import * as XLSX from 'xlsx';



import { DataGrid } from '../../src';



import 'jspdf-autotable';



import { useMemo, useRef } from 'react';
import { createPortal, flushSync } from 'react-dom';
import { faker } from '@faker-js/faker';
import html2canvas from 'html2canvas';
import { css } from '@linaria/core';



import { SelectCellFormatter, SelectColumn, textEditor, type Column, type DataGridHandle, type SortColumn } from '../../src';
import { textEditorClassname } from '../../src/editors/textEditor';
import type { Direction } from '../../src/types';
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

interface SummaryRow {
  id: string;
  totalCount: number;
  yesCount: number;
}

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


function rowKeyGetter(row: Row) {
  return row.id;
}

let countries: string[] = [];

function createRows(): readonly Row[] {
  const now = Date.now();
  const rows: Row[] = [];
  const countrySet = new Set<string>();

  for (let i = 0; i < 1000; i++) {
    const country = faker.location.country();
    countrySet.add(country);

    rows.push({
      id: i,
      title: `Task #${i + 1}`,
      client: faker.company.name(),
      area: faker.person.jobArea(),
      country,
      contact: faker.internet.exampleEmail(),
      assignee: faker.person.fullName(),
      progress: Math.random() * 100,
      startTimestamp: now - Math.round(Math.random() * 1e10),
      endTimestamp: now + Math.round(Math.random() * 1e10),
      budget: 500 + Math.random() * 10500,
      transaction: faker.finance.transactionType(),
      account: faker.finance.iban(),
      version: faker.system.semver(),
      available: Math.random() > 0.5
    });
  }

  countries = [...countrySet].sort(new Intl.Collator().compare);

  return rows;
}

type Comparator = (a: Row, b: Row) => number;

function getComparator(sortColumn: string): Comparator {
  switch (sortColumn) {
    case 'assignee':
    case 'title':
    case 'client':
    case 'area':
    case 'country':
    case 'contact':
    case 'transaction':
    case 'account':
    case 'version':
      return (a, b) => {
        return a[sortColumn].localeCompare(b[sortColumn]);
      };
    case 'available':
      return (a, b) => {
        return a[sortColumn] === b[sortColumn] ? 0 : a[sortColumn] ? 1 : -1;
      };
    case 'id':
    case 'progress':
    case 'startTimestamp':
    case 'endTimestamp':
    case 'budget':
      return (a, b) => {
        return a[sortColumn] - b[sortColumn];
      };
    default:
      throw new Error(`unsupported sortColumn: "${sortColumn}"`);
  }
}

const ExcelEditor = () => {
  const [originalWorkbook, setOriginalWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [currentData, setCurrentData] = useState<any[]>([]);

  // const [selectedRows, setSelectedRows] = useState((): ReadonlySet<number> => new Set());

  const [changes, setChanges] = useState<
    Map<string, { sheet: number; row: number; col: number; newValue: any }>
  >(new Map());
  const [editableColumns, setEditableColumns] = useState<Set<number>>(new Set([1, 3])); // Default editable columns (B, D)
  const [fileName, setFileName] = useState<string>('');
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [activeSheet, setActiveSheet] = useState<number>(0);

  const direction = useDirection();
  const [rows, setRows] = useState(createRows);
  const [sortColumns, setSortColumns] = useState<readonly SortColumn[]>([]);
  const [selectedRows, setSelectedRows] = useState((): ReadonlySet<number> => new Set());
  const [isExporting, setIsExporting] = useState(false);
  const gridRef = useRef<DataGridHandle>(null);

  const [columns, setColumns] = useState<any[]>([]);

  const summaryRows = useMemo((): readonly SummaryRow[] => {
    return [
      {
        id: 'total_0',
        totalCount: rows.length,
        yesCount: rows.filter((r) => r.available).length
      }
    ];
  }, [rows]);

  const sortedRows = useMemo((): readonly Row[] => {
    if (sortColumns.length === 0) return rows;

    return rows.toSorted((a, b) => {
      for (const sort of sortColumns) {
        const comparator = getComparator(sort.columnKey);
        const compResult = comparator(a, b);
        if (compResult !== 0) {
          return sort.direction === 'ASC' ? compResult : -compResult;
        }
      }
      return 0;
    });
  }, [rows, sortColumns]);

  function handleExportToCsv() {
    flushSync(() => {
      setIsExporting(true);
    });

    exportToCsv(gridRef.current!.element!, 'CommonFeatures.csv');

    flushSync(() => {
      setIsExporting(false);
    });
  }

  async function handleExportToPdf() {
    flushSync(() => {
      setIsExporting(true);
    });

    await exportToPdf(gridRef.current!.element!, 'CommonFeatures.pdf');

    flushSync(() => {
      setIsExporting(false);
    });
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
  // File upload handler
  const handleFileUpload = useCallback(async (event: React.ChangeEvent<HTMLInputElement>) => {


    try {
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
    } catch (error: any) {
      alert('ファイルの読み込みに失敗しました: ' + error.message);
    }
  }, []);

  // Load sheet data
  const loadSheet = useCallback(
    (workbook: XLSX.WorkBook, sheetIndex: number) => {
      const sheetName = workbook.SheetNames[sheetIndex];
      const worksheet = workbook.Sheets[sheetName];

      const jsonData = XLSX.utils.sheet_to_json(worksheet, {
        header: 1,
        defval: '',
        raw: false
      }) as any[][];

      if (jsonData.length === 0) {
        setCurrentData([]);
        // setColumns([]);
        return;
      }

      const headers = jsonData[0] || [];
      const dataRows = jsonData.slice(1);

      const gridData = dataRows.map((row, index) => {
        const rowData: { id: number; [key: string]: any } = { id: index };
        headers.forEach((_header, colIndex) => {
          rowData[`col_${colIndex}`] = row[colIndex] || '';
        });
        return rowData;
      });

      const columnDefs = headers.map((header, index) => ({
        key: `col_${index}`,
        name: header || `列${index + 1}`,
        width: 120,
        resizable: true,
        editable: editableColumns.has(index),
        headerRenderer: () => (
          <div className="flex items-center gap-1">
            <span>{header || `列${index + 1}`}</span>
            <span
              className={`text-xs ${editableColumns.has(index) ? 'text-emerald-500' : 'text-red-500'}`}
            >
              {editableColumns.has(index) ? '🔓' : '🔒'}
            </span>
          </div>
        ),
        cellClass: (row: any) => (editableColumns.has(index) ? 'editable-cell' : 'readonly-cell')
      }));

      setCurrentData(gridData);
      // setColumns(columnDefs);
      setActiveSheet(sheetIndex);
      setChanges(new Map()); // Clear changes on sheet switch
    },
    [editableColumns]
  );

  // Cell edit handler
  const handleRowsChange = useCallback(
    (rows: any[], { indexes, column }: { indexes: number[]; column: any }) => {
      console.log('handleRowsChange called', { rows, indexes, column });
      const colIndex = Number.parseInt(column.key.split('_')[1]);

      if (!editableColumns.has(colIndex)) {
        return;
      }

      setCurrentData(rows);

      indexes.forEach((index) => {
        const changeKey = `${activeSheet}-${index}-${colIndex}`;
        const newValue = rows[index][column.key];

        setChanges((prevChanges) => {
          const newChanges = new Map(prevChanges);
          newChanges.set(changeKey, {
            sheet: activeSheet,
            row: index, // 0-indexed row for internal logic
            col: colIndex,
            newValue: newValue
          });
          return newChanges;
        });
      });
    },
    [editableColumns, activeSheet]
  );

  // Toggle editable column
  const toggleEditableColumn = useCallback(
    (colIndex: number) => {
      setEditableColumns((prev) => {
        const newSet = new Set(prev);
        if (newSet.has(colIndex)) {
          newSet.delete(colIndex);
        } else {
          newSet.add(colIndex);
        }
        return newSet;
      });

      if (originalWorkbook) {
        loadSheet(originalWorkbook, activeSheet);
      }
    },
    [originalWorkbook, activeSheet, loadSheet]
  );

  // Normal save (retains formulas and formatting)
  const handleSave = useCallback(() => {
    if (!originalWorkbook || changes.size === 0) {
      alert('保存する変更がありません');
      return;
    }

    try {
      const newWorkbook = XLSX.utils.book_new();

      originalWorkbook.SheetNames.forEach((sheetName, sheetIndex) => {
        const originalSheet = originalWorkbook.Sheets[sheetName];
        const newSheet: XLSX.WorkSheet = {};

        Object.keys(originalSheet).forEach((cellAddress) => {
          if (cellAddress[0] !== '!') {
            newSheet[cellAddress] = { ...originalSheet[cellAddress] };
          }
        });

        Object.keys(originalSheet).forEach((key) => {
          if (key[0] === '!') {
            newSheet[key] = originalSheet[key];
          }
        });

        changes.forEach((change) => {
          if (change.sheet === sheetIndex) {
            const cellAddress = XLSX.utils.encode_cell({
              r: change.row,
              c: change.col
            });

            if (newSheet[cellAddress]) {
              newSheet[cellAddress] = {
                ...newSheet[cellAddress],
                v: change.newValue,
                w: change.newValue
              };
            } else {
              newSheet[cellAddress] = {
                v: change.newValue,
                t: isNaN(change.newValue) ? 's' : 'n'
              };
            }
          }
        });

        newWorkbook.Sheets[sheetName] = newSheet;
      });

      newWorkbook.SheetNames = originalWorkbook.SheetNames;

      const newFileName = fileName.replace(/\.[^/.]+$/, '') + '_edited.xlsx';
      XLSX.writeFile(newWorkbook, newFileName);

      alert(`${changes.size}件の変更を保存しました`);
      setChanges(new Map());
    } catch (error: any) {
      alert('保存に失敗しました: ' + error.message);
    }
  }, [originalWorkbook, changes, fileName]);

  // Discard changes
  const handleDiscardChanges = useCallback(() => {
    if (changes.size === 0) return;

    if (confirm('すべての変更を破棄しますか？')) {
      setChanges(new Map());
      if (originalWorkbook) {
        loadSheet(originalWorkbook, activeSheet);
      }
    }
  }, [changes, originalWorkbook, activeSheet, loadSheet]);

  // Sheet change handler
  const handleSheetChange = useCallback(
    (sheetIndex: number) => {
      if (changes.size > 0) {
        if (!confirm('未保存の変更があります。シートを切り替えますか？')) {
          return;
        }
      }

      if (originalWorkbook) {
        loadSheet(originalWorkbook, sheetIndex);
      }
    },
    [changes, originalWorkbook, loadSheet]
  );

  // 1. Save as Excel (values only)
  const saveAsValuesOnly = useCallback(() => {
    if (!originalWorkbook) {
      alert('保存するファイルがありません');
      return;
    }

    try {
      const newWorkbook = XLSX.utils.book_new();

      originalWorkbook.SheetNames.forEach((sheetName, sheetIndex) => {
        const originalSheet = originalWorkbook.Sheets[sheetName];
        const newSheet: XLSX.WorkSheet = {};

        Object.keys(originalSheet).forEach((cellAddress) => {
          if (cellAddress[0] === '!') {
            newSheet[cellAddress] = originalSheet[cellAddress];
          } else {
            const cell = originalSheet[cellAddress];
            if (cell.f) {
              newSheet[cellAddress] = {
                v: cell.v || cell.w || '',
                t: typeof cell.v === 'number' ? 'n' : 's',
                s: cell.s
              };
            } else {
              newSheet[cellAddress] = { ...cell };
            }
          }
        });

        changes.forEach((change) => {
          if (change.sheet === sheetIndex) {
            const cellAddress = XLSX.utils.encode_cell({
              r: change.row,
              c: change.col
            });
            newSheet[cellAddress] = {
              v: change.newValue,
              t: isNaN(change.newValue) ? 's' : 'n'
            };
          }
        });

        newWorkbook.Sheets[sheetName] = newSheet;
      });

      newWorkbook.SheetNames = originalWorkbook.SheetNames;

      const newFileName = fileName.replace(/\.[^/.]+$/, '') + '_values_only.xlsx';
      XLSX.writeFile(newWorkbook, newFileName);

      alert('数式を値に置き換えて保存しました');
    } catch (error: any) {
      alert('保存に失敗しました: ' + error.message);
    }
  }, [originalWorkbook, changes, fileName]);

  // 2. Save as CSV
  const saveAsCSV = useCallback(() => {
    if (!originalWorkbook) {
      alert('保存するファイルがありません');
      return;
    }

    try {
      const sheetName = originalWorkbook.SheetNames[activeSheet];
      const worksheet = originalWorkbook.Sheets[sheetName];

      const tempSheet = { ...worksheet };

      changes.forEach((change) => {
        if (change.sheet === activeSheet) {
          const cellAddress = XLSX.utils.encode_cell({
            r: change.row,
            c: change.col
          });
          tempSheet[cellAddress] = {
            v: change.newValue,
            t: isNaN(change.newValue) ? 's' : 'n'
          };
        }
      });

      const csvData = XLSX.utils.sheet_to_csv(tempSheet);

      const blob = new Blob([csvData], { type: 'text/csv;charset=utf-8;' });
      const link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = fileName.replace(/\.[^/.]+$/, '') + '_sheet' + (activeSheet + 1) + '.csv';
      link.click();

      alert('CSVファイルとして保存しました');
    } catch (error: any) {
      alert('CSV保存に失敗しました: ' + error.message);
    }
  }, [originalWorkbook, changes, fileName, activeSheet]);

  // 3. Save as PDF
  const saveAsPDF = useCallback(() => {
    if (!currentData.length) {
      alert('保存するデータがありません');
      return;
    }

    try {
      const pdf = new jsPDF('l', 'mm', 'a4'); // Landscape A4

      pdf.setFontSize(16);
      pdf.text(fileName || 'Spreadsheet', 20, 20);

      const headers = columns.map((col) => col.name);
      const rows = currentData.map((row) =>
        columns.map((col) => {
          const value = row[col.key];
          return value?.toString() || '';
        })
      );
      (pdf as any).autoTable({
        head: [headers],
        body: rows,
        startY: 30,
        styles: {
          fontSize: 8,
          cellPadding: 2
        },
        headStyles: {
          fillColor: [70, 130, 180],
          textColor: 255
        },
        columnStyles: columns.reduce((acc: any, _col, index) => {
          acc[index] = {
            cellWidth: 'auto',
            halign: 'left'
          };
          return acc;
        }, {}),
        didDrawCell: (data: any) => {
          const colIndex = data.column.index;
          if (editableColumns.has(colIndex) && data.section === 'head') {
            pdf.setFillColor(144, 238, 144); // Light green
            pdf.rect(data.cell.x, data.cell.y, data.cell.width, data.cell.height, 'F');
          }
        }
      });

      const finalY = (pdf as any).lastAutoTable.finalY + 10;
      pdf.setFontSize(10);
      pdf.text(`生成日時: ${new Date().toLocaleString()}`, 20, finalY);
      pdf.text(`変更箇所: ${changes.size}件`, 20, finalY + 5);

      const pdfFileName = fileName.replace(/\.[^/.]+$/, '') + '_sheet' + (activeSheet + 1) + '.pdf';
      pdf.save(pdfFileName);

      alert('PDFファイルとして保存しました');
    } catch (error: any) {
      alert('PDF保存に失敗しました: ' + error.message);
    }
  }, [currentData, columns, fileName, activeSheet, changes, editableColumns]);

  // 4. Save as Image (screenshot)
  const saveAsImage = useCallback(async () => {
    const gridElement = document.querySelector('.rdg');
    if (!gridElement) {
      alert('グリッドが見つかりません');
      return;
    }

    try {
      const canvas = await html2canvas(gridElement as HTMLElement, {
        backgroundColor: '#ffffff',
        scale: 2 // High resolution
      });

      const link = document.createElement('a');
      link.download = fileName.replace(/\.[^/.]+$/, '') + '_screenshot.png';
      link.href = canvas.toDataURL();
      link.click();

      alert('画像として保存しました');
    } catch (error: any) {
      alert('画像保存に失敗しました: ' + error.message);
    }
  }, [fileName]);

  // 5. Save as JSON
  const saveAsJSON = useCallback(() => {
    if (!currentData.length) {
      alert('保存するデータがありません');
      return;
    }

    try {
      const exportData = {
        fileName: fileName,
        sheetName: originalWorkbook?.SheetNames[activeSheet] || 'Sheet1',
        headers: columns.map((col) => col.name),
        data: currentData.map((row) => {
          const rowData: { [key: string]: any } = {};
          columns.forEach((col) => {
            rowData[col.name] = row[col.key];
          });
          return rowData;
        }),
        editableColumns: Array.from(editableColumns),
        changes: Array.from(changes.values()),
        exportDate: new Date().toISOString()
      };

      const jsonString = JSON.stringify(exportData, null, 2);
      const blob = new Blob([jsonString], { type: 'application/json' });
      const link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = fileName.replace(/\.[^/.]+$/, '') + '_data.json';
      link.click();

      alert('JSONファイルとして保存しました');
    } catch (error: any) {
      alert('JSON保存に失敗しました: ' + error.message);
    }
  }, [currentData, columns, fileName, originalWorkbook, activeSheet, editableColumns, changes]);

  // Save options menu component
  const SaveOptionsMenu = () => {
    const [showMenu, setShowMenu] = useState(false);

    return (
      <div className="relative inline-block">
        <button
          onClick={() => setShowMenu(!showMenu)}
          className="px-4 py-2 bg-blue-500 text-white border-none rounded-md cursor-pointer flex items-center gap-1"
        >
          保存オプション ▼
        </button>

        {showMenu && (
          <div className="absolute top-full left-0 bg-white border border-gray-300 rounded-md shadow-md z-50 min-w-[200px]">
            <button
              onClick={() => {
                saveAsValuesOnly();
                setShowMenu(false);
              }}
              className="w-full px-3 py-2 text-left border-none bg-transparent cursor-pointer hover:bg-gray-100"
            >
              📊 Excel（数式→値変換）
            </button>
            <button
              onClick={() => {
                saveAsCSV();
                setShowMenu(false);
              }}
              className="w-full px-3 py-2 text-left border-none bg-transparent cursor-pointer hover:bg-gray-100"
            >
              📝 CSV形式
            </button>
            <button
              onClick={() => {
                saveAsPDF();
                setShowMenu(false);
              }}
              className="w-full px-3 py-2 text-left border-none bg-transparent cursor-pointer hover:bg-gray-100"
            >
              📄 PDF形式
            </button>
            <button
              onClick={() => {
                saveAsImage();
                setShowMenu(false);
              }}
              className="w-full px-3 py-2 text-left border-none bg-transparent cursor-pointer hover:bg-gray-100"
            >
              🖼️ 画像（PNG）
            </button>
            <button
              onClick={() => {
                saveAsJSON();
                setShowMenu(false);
              }}
              className="w-full px-3 py-2 text-left border-none bg-transparent cursor-pointer hover:bg-gray-100"
            >
              🔧 JSON（データ交換）
            </button>
          </div>
        )}
      </div>
    );
  };

  return (
    <div className="p-5 max-w-full">
      <style>{`
        .editable-cell {
          background-color: #f0f9ff;
          border: 1px solid #0ea5e9;
        }
        .readonly-cell {
          background-color: #f9fafb;
          border: 1px solid #d1d5db;
        }
        .rdg {
          height: 500px;
        }
      `}</style>

      <h1 className="text-2xl font-bold mb-5">Excel部分編集エディター（多形式保存対応）</h1>

      {/* File upload */}
      <div className="mb-5">
        <input
          type="file"
          accept=".xlsx,.xls"
          onChange={handleFileUpload}
          className="mb-2.5 block w-full text-sm text-gray-500
            file:mr-4 file:py-2 file:px-4
            file:rounded-md file:border-0
            file:text-sm file:font-semibold
            file:bg-blue-50 file:text-blue-700
            hover:file:bg-blue-100"
        />
      </div>

      {/* Sheet tabs */}
      {sheetNames.length > 0 && (
        <div className="mb-2.5 flex flex-wrap gap-1">
          {sheetNames.map((name, index) => (
            <button
              key={index}
              onClick={() => handleSheetChange(index)}
              className={`px-4 py-2 rounded-md cursor-pointer ${
                index === activeSheet
                  ? 'bg-blue-500 text-white'
                  : 'bg-gray-200 text-black hover:bg-gray-300'
              }`}
            >
              {name}
            </button>
          ))}
        </div>
      )}

      {/* Operation buttons */}
      {rows.length > 0 && (
        <div className="mb-5 flex gap-2.5 items-center">
          {/* Normal Save Button */}
          <button
            onClick={handleSave}
            disabled={changes.size === 0}
            className={`px-4 py-2 rounded-md text-white ${
              changes.size > 0
                ? 'bg-emerald-500 hover:bg-emerald-600'
                : 'bg-gray-400 cursor-not-allowed'
            }`}
          >
            通常保存 ({changes.size}件の変更)
          </button>

          {/* Save Options Menu */}
          <SaveOptionsMenu />

          {/* Discard Changes Button */}
          <button
            onClick={handleDiscardChanges}
            disabled={changes.size === 0}
            className={`px-4 py-2 rounded-md text-white ${
              changes.size > 0 ? 'bg-red-500 hover:bg-red-600' : 'bg-gray-400 cursor-not-allowed'
            }`}
          >
            変更を破棄
          </button>
        </div>
      )}

      {/* Column editing settings */}
      {columns.length > 0 && (
        <div className="mb-2.5 p-2.5 bg-gray-100 rounded-md">
          <strong className="block mb-1">編集可能カラム設定:</strong>
          <div className="flex flex-wrap gap-x-4 gap-y-2">
            {columns.map((col, index) => (
              <label key={index} className="flex items-center cursor-pointer">
                <input
                  type="checkbox"
                  checked={editableColumns.has(index)}
                  onChange={() => toggleEditableColumn(index)}
                  className="mr-1"
                />
                {col.name}
              </label>
            ))}
          </div>
        </div>
      )}

      {/* Save format description */}
      {rows.length > 0 && (
        <div className="mb-5 p-3 bg-blue-50 border border-sky-500 rounded-md text-sm">
          <strong>💾 保存形式について:</strong>
          <ul className="my-2 pl-5 list-disc">
            <li>
              <strong>通常保存:</strong> 数式・書式を保持してExcel形式で保存
            </li>
            <li>
              <strong>Excel（数式→値変換）:</strong> すべての数式を計算結果の値に置き換えて保存
            </li>
            <li>
              <strong>CSV:</strong> 現在のシートのみを値として保存（Excel以外でも開ける）
            </li>
            <li>
              <strong>PDF:</strong> 印刷用レイアウトで保存
            </li>
            <li>
              <strong>画像:</strong> 表の見た目をそのまま画像として保存
            </li>
            <li>
              <strong>JSON:</strong> プログラム連携用のデータ形式
            </li>
          </ul>
        </div>
      )}

      {/* Data Grid */}
      {/* {currentData.length > 0 && ( */}
      <DataGrid
        columns={columns}
        rows={rows}
        onRowsChange={setRows}
        className="rdg"
        selectedRows={selectedRows}
        onSelectedRowsChange={setSelectedRows}
        // rowKeyGetter={(row) => row.id.toString()}
      />
      {/* )} */}

      {/* Change History */}
      {changes.size > 0 && (
        <div className="mt-5">
          <h3 className="text-lg font-semibold mb-2">変更履歴</h3>
          <div className="max-h-[150px] overflow-y-auto bg-gray-50 p-2.5 rounded-md">
            {Array.from(changes.values()).map((change, index) => (
              <div key={index} className="text-sm mb-1">
                シート{change.sheet + 1}, 行{change.row + 1}, 列{change.col + 1}: 値を "
                {change.newValue}" に変更
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};


export const Route = createFileRoute({
  component: ExcelEditor
});