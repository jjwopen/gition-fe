import React, {useState, useEffect} from 'react';
import {useNavigate} from "react-router-dom";
import Handsontable from 'handsontable';
import * as XLSX from 'xlsx';
// import 'handsontable/dist/handsontable.min.css';

const Dashboard: React.FC = () => {
  const navigate = useNavigate();
  const isLogin = true; // temp
  let hotInstance: Handsontable | null = null;
  const pastelColors = ['#FFB7B2', '#E2F0CB', '#C7CEEA', '#FF9AA2',
    '#B39EB5', '#FFDAC1', '#B5EAD7', '#FDFD96',
    '#FFB347', '#77DD77'];
  const codeArray: string[] = [];

  function customRenderer(instance, td, row, col, prop, value, cellProperties) {
    Handsontable.renderers.TextRenderer.apply(this, arguments);

    if (row > 0 && col > 0 && value && String(value).trim() !== "") {
      const valueArray = String(value).split("\n");
      const code = valueArray[0]?.trim();

      // Color mapping logic
      if (!codeArray.includes(code)) codeArray.push(code);
      const colorIndex = codeArray.indexOf(code) % pastelColors.length;

      td.style.backgroundColor = pastelColors[colorIndex];
      td.style.verticalAlign = 'middle';
      td.style.textAlign = 'center';
      // td.style.whiteSpace = 'nowrap';
      td.style.overflow = 'hidden';

      td.innerText = valueArray[2] ? valueArray[2].trim() : "";
    } else {
      td.style.backgroundColor = "";
    }
  }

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


  interface MergeInterface {
    row: number,
    col: number,
    rowspan: number,
    colspan: number
  }

  const [table, setTable] = useState<string[][]>();
  const [merge, setMerge] = useState<MergeInterface[]>();

  useEffect(() => {
    if (!isLogin) {
      navigate('/login')
    }
  }, [navigate, isLogin]);

  const inputFile = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();

    reader.onload = function (t) {
      if (t.target && t.target.result instanceof ArrayBuffer) {
        const data = new Uint8Array(t.target.result);
        const workbook = XLSX.read(data, {type: 'array'});
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const colMap: { [key: number]: number } = {0: 0, 1: 1, 3: 2, 5: 3, 7: 4, 9: 5};

        // 1. Extract raw data (A4:J37)
        const rawData: string[][] = XLSX.utils.sheet_to_json(worksheet, {header: 1, range: "A4:J37", defval: ""});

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
        const jsonData = trimmedData.map(row => keep.map(idx => row[idx] || ""));

        // 5. Merge Calculation with Clamping
        const mergeCells: MergeInterface[] = [];
        if (worksheet['!merges'] && trimmedData.length > 0) {
          worksheet['!merges'].forEach(m => {
            const rStart = m.s.r - 3;
            const rEnd = Math.min(m.e.r - 3, trimmedData.length - 1);
            if (rStart >= 0 && rStart <= rEnd && Object.hasOwn(colMap, m.s.c)) {
              const rSpan = rEnd - rStart + 1;
              if (rSpan > 1) {
                mergeCells.push({row: rStart, col: colMap[m.s.c], rowspan: rSpan, colspan: 1});
              }
            }
          });
        }
        // jsonData, mergeCells be로 보내기
        // console.log(mergeCells);
        setTable(jsonData);
        setMerge(mergeCells);
      }
    }
    reader.readAsArrayBuffer(file);
  }
  const showTable = () => {
    const container = document.getElementById("excel-grid");
    if (hotInstance) hotInstance.destroy();
    codeArray = []; // Reset color mapping for new file

    hotInstance = new Handsontable(container, {
      data: table,
      mergeCells: merge,
      rowHeaders: false,
      colHeaders: false,
      stretchH: 'all',
      autoColumnSize: false,
      autoRowSize: true,
      wordWrap: true,
      colWidths: 100,
      rowHeights: 40,
      height: 'auto',
      cells: () => ({renderer: customRenderer}),
      afterSelectionEnd: (row, col) => {
        const val = hotInstance.getDataAtCell(row, col);
        if (val) handleCellClick(val);
      },
      licenseKey: 'non-commercial-and-evaluation'
    });
  };


}


  return (
      <div id="topContainer" className="flex flex-col min-h-dvh w-full bg-notion text-white">
        <header id="containerTop" className="flex flex-row w-full h-min justify-between p-3 border">
          <div id="topLeft" className="flex flex-row gap-1">
            <input type="file" id="inputFile" accept=".xls, .xlsx" className="hidden" onChange={inputFile}/>
            <label htmlFor="inputFile"
                   className="cursor-pointer px-4 bg-blue-600 hover:bg-blue-700 text-white rounded-lg transition-colors inline-block">
              Upload File
            </label>
            {/* button, select timetble or import timetable or delete timetable */}
            <p>location</p>
            {/*<button onClick={showTable}>showTable</button>*/}
          </div>
          <div id="topRight" className="flex flex-row gap-1">settings</div>
        </header>
        <div id="containerBottom" className="flex flex-row flex-1 border border-red-300">
          <div id="bottomLeft" className="flex flex-2 border border-yellow-300">
            <div id="excel-grid"></div>
          </div>
          <div id="bottomRight" className="flex flex-7 border border-blue-300">;lkj</div>
        </div>
      </div>
  )
}

export default Dashboard;