import React, {useState, useEffect, useRef, useCallback} from 'react';
import {useNavigate} from "react-router-dom";
import Handsontable from 'handsontable';
import * as XLSX from 'xlsx';
import 'handsontable/dist/handsontable.min.css';
import DropDown from "../components/DropDown.tsx";

interface MergeInterface {
  row: number,
  col: number,
  rowspan: number,
  colspan: number
}

interface TTArrayInterface {
  id: number;
  label: string;
}

const pastelColors = ['#FFB7B2', '#E2F0CB', '#C7CEEA', '#FF9AA2', '#B39EB5', '#FFDAC1', '#B5EAD7', '#FDFD96', '#FFB347', '#77DD77'];
const isLogin = true; // temp
const userId = 1; // temp

const Dashboard: React.FC = () => {
  const navigate = useNavigate();
  const hotInstanceRef = useRef<Handsontable | null>(null);
  const containerRef = useRef<HTMLDivElement>(null);
  const codeArrayRef = useRef<string[]>([]);
  const [table, setTable] = useState<string[][]>();
  const [merge, setMerge] = useState<MergeInterface[]>();
  const [isSelectTTOpen, setIsSelectTTOpen] = useState(false);
  const [ttArray, setTtArray] = useState<TTArrayInterface[]>([
    {id: 0, label: "Create New Time Table"}
  ]);

  const inputFile = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();

    const subjectSet = new Set();

    reader.onload = function (t) {
      if (t.target && t.target.result instanceof ArrayBuffer) {
        const data = new Uint8Array(t.target.result);
        const workbook = XLSX.read(data, {type: 'array'});
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const colMap: { [key: number]: number } = {0: 0, 1: 1, 3: 2, 5: 3, 7: 4, 9: 5};

        // 1. Extract raw data (A4:J37)
        const rawData: string[][] = XLSX.utils.sheet_to_json(worksheet, {header: 1, range: "A4:J37", defval: ""});

        rawData.slice(1).map((v) => v.slice(1)).flat().forEach(e => {
          if (e.trim() !== "") {
            subjectSet.add(e.trim().split("\n")[2].trim());
          }
        })

        // 2. [기본] 데이터가 존재하는 마지막 행 인덱스 찾기 (A열 제외)
        let lastContentRow = -1;
        for (let i = rawData.length - 1; i >= 0; i--) {
          const hasContent = rawData[i].slice(1).some(c => c && String(c).trim() !== "");
          if (hasContent) {
            lastContentRow = i;
            break;
          }
        }

        let finalRowIdx = lastContentRow;

        if (worksheet['!merges'] && lastContentRow !== -1) {
          const mergedCellsFinalRowIdx: number[] = [];
          worksheet['!merges'].forEach(m => {
            // 4:1 ~ 36:9
            const rStart = m.s.r - 3;
            const cStart = m.s.c;
            const rEnd = m.e.r - 3;
            // const cEnd = m.e.c;

            if (rStart >= 1 && rStart <= 33 && cStart !== 0 && String(rawData[rStart][cStart]).trim() !== "") {
              mergedCellsFinalRowIdx.push(rEnd);
            }
          });
          finalRowIdx = Math.max(finalRowIdx, ...mergedCellsFinalRowIdx);
        }

        // 4. 데이터 자르기
        finalRowIdx = Math.min(finalRowIdx, rawData.length - 1);
        const trimmedData = (finalRowIdx === -1) ? [] : rawData.slice(0, finalRowIdx + 1);

        // 4. Column Filtering (A, B, D, F, H, J)
        const keep = [0, 1, 3, 5, 7, 9];
        const jsonData = trimmedData.map((row) => {
          const newRow = keep.map(idx => row[idx] || "");
          newRow[0] = newRow[0].substring(0, 5);
          return newRow;
        });

        // 5. Merge Calculation with Clamping
        const mergeCells: MergeInterface[] = [];
        if (worksheet['!merges'] && trimmedData.length > 0) {
          worksheet['!merges'].forEach(m => {
            const rStart = m.s.r - 3;
            const rEnd = Math.min(m.e.r - 3, trimmedData.length - 1);
            if (rStart >= 0 && rStart <= rEnd && m.s.c !== 0 && Object.hasOwn(colMap, m.s.c)) {
              const rSpan = rEnd - rStart + 1;
              if (rSpan > 1) {
                mergeCells.push({row: rStart, col: colMap[m.s.c], rowspan: rSpan, colspan: 1});
              }
            }
          });
        }

        let newTT: TTArrayInterface;
        fetch("http://localhost:3000/api/timetable/post", {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
          },
          body: JSON.stringify({
            userId: userId,
            name: "test",
            timeTable: jsonData,
            merge: mergeCells,
            subjectNames: Array.from(subjectSet)
          })
        }).then(t => t.json()).then(t => {
          newTT = {
            id: t.id,
            label: t.name
          }
        })

        setTtArray(prev => [
          ...prev.slice(0, -1),
          newTT,
          ...prev.slice(-1)
        ])

        setTable(jsonData);
        setMerge(mergeCells);
      }
    }
    reader.readAsArrayBuffer(file);
  }

  const customRenderer = useCallback((instance: Handsontable, td: HTMLTableCellElement, row: number, col: number, prop: string | number, value: unknown, cellProperties: Handsontable.CellProperties) => {
    Handsontable.renderers.TextRenderer(instance, td, row, col, prop, value, cellProperties);

    td.style.whiteSpace = 'normal';
    td.style.wordBreak = 'break-all';
    td.style.fontSize = '0.7rem';
    td.style.lineHeight = '1.1';
    td.style.verticalAlign = 'middle';
    td.style.textAlign = 'center';

    if (row > 0 && col > 0 && value && String(value).trim() !== "") {
      const valueArray = String(value).split("\n");
      const code = valueArray[0]?.trim();

      if (!codeArrayRef.current.includes(code)) codeArrayRef.current.push(code);
      const colorIndex = codeArrayRef.current.indexOf(code) % pastelColors.length;

      td.style.backgroundColor = pastelColors[colorIndex];
      td.style.color = "black";
      td.style.overflow = 'hidden';

      td.innerHTML = `<div class="line-clamp-4">${valueArray[2]}</div>`;

    } else {
      td.style.backgroundColor = "#252525";
      td.style.color = "#5E5E5E";
    }
  }, [])

  function handleCellClick(data: string) {
    if (!data) return;
    const dataArray = String(data).trim().split("\n");
    console.log("Details:", {
      code: dataArray[0],
      professor: dataArray[1],
      subject: dataArray[2],
      location: dataArray[3]
    });
  }

  const showTable = useCallback(() => {
    // 1. 컨테이너가 없거나 데이터가 없으면 중단
    if (!containerRef.current || !table) return;
    if (hotInstanceRef.current) hotInstanceRef.current.destroy();
    codeArrayRef.current = [];

    // 2. 현재 브라우저가 렌더링한 부모의 '진짜' 높이와 너비를 가져옴
    const parentWidth = containerRef.current.offsetWidth;
    const parentHeight = containerRef.current.offsetHeight;
    const rowCount = table.length;

    hotInstanceRef.current = new Handsontable(containerRef.current, {
      data: table,
      mergeCells: merge,
      rowHeaders: false,
      colHeaders: false,
      stretchH: 'all',

      // 3. 고정값이 아닌 변수를 할당
      width: parentWidth,
      height: parentHeight,

      autoColumnSize: false,
      autoRowSize: false,
      wordWrap: true,

      // 4. (현재 부모 높이 / 행 개수)로 행 높이 균등 배분
      rowHeights: rowCount > 0 ? (parentHeight) / rowCount : 30,
      colWidths: parentWidth / 6,

      cells: () => ({renderer: customRenderer}),
      readOnly: true,
      disableVisualSelection: true,
      afterSelectionEnd: (row, col) => {
        const val = hotInstanceRef.current?.getDataAtCell(row, col);
        if (val) handleCellClick(val);
      },
      licenseKey: 'non-commercial-and-evaluation'
    });
  }, [table, merge, customRenderer]);


  const ttDropDownSelect = (id: number) => {
    if (id === 0) {
      ttCreate();
    } else {

    }
  }

  const ttCreate = () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.xls, .xlsx';

    input.onchange = (e: Event) => {
      inputFile(e as unknown as React.ChangeEvent<HTMLInputElement>);
    };

    input.click();
  }

  const logout = () => {

  }

  useEffect(() => {
    const getTimeTable = async () => {
      try {
        const response = await fetch(`http://localhost:3000/api/timetable/get?userId=${userId}`);
        const data = await response.json();

        setTtArray(prev => [
          ...data.map((item: { id: number; name: string; }) => ({id: item.id, label: item.name})),
          ...prev.slice(-1)
        ]);
      } catch (error) {
        console.error("데이터 로드 실패:", error);
      }
    }

    getTimeTable()

  }, []);


  useEffect(() => {
    if (table && table.length > 0) {
      showTable();
    }
  }, [table, merge, showTable]);
  useEffect(() => {
    const handleResize = () => {
      if (table) showTable();
    };
    window.addEventListener('resize', handleResize);
    return () => window.removeEventListener('resize', handleResize);
  }, [table, showTable]);
  useEffect(() => {
    if (!isLogin) {
      navigate('/login')
    }
    return () => {
      if (hotInstanceRef.current && !hotInstanceRef.current.isDestroyed) {
        hotInstanceRef.current.destroy()
      }
    }
  }, [navigate]);


  return (
      <div id="topContainer" className="flex flex-col h-dvh w-full bg-notion text-white overflow-hidden">
        <header id="containerTop" className="flex flex-row w-full h-min justify-between p-3 border border-gray-border">
          <div id="topLeft" className="flex flex-row gap-1">
            <div className="relative">
              <button
                  onClick={() => {
                    setIsSelectTTOpen(true)
                  }}
                  className="border rounded-lg px-2"
              >
                Select Time Table
              </button>
              <DropDown onSelect={ttDropDownSelect} onClose={() => {
                setIsSelectTTOpen(false)
              }} options={ttArray} isOpen={isSelectTTOpen} leftOrRight={false}/>
            </div>
            {/*<p>location</p>*/}
          </div>
          <div id="topRight" className="flex flex-row gap-1">
            <button
                onClick={logout}
                className="border rounded-lg px-2"
            >Logout
            </button>
          </div>
        </header>
        <div id="containerBottom" className="flex flex-row flex-1 overflow-hidden border border-gray-border">
          <div id="bottomLeft" className="relative flex-2 border border-gray-border h-full overflow-hidden">
            <div ref={containerRef} id="excel-grid" className="w-full h-full overflow-hidden">

            </div>
          </div>
          <div id="bottomRight" className="flex flex-7 border border-gray-border overflow-hidden">;lkj</div>
        </div>
      </div>
  )
}

export default Dashboard;