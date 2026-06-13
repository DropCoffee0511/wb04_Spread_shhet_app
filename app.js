/**
 * ==========================================================================
 * Premium Spread Sheet Application Logic (app.js)
 * 
 * [동작 원리]
 * 1. 2차원 배열(30행 x 26열)을 만들어 실제 데이터를 저장하는 "메모장"으로 사용합니다.
 * 2. 화면(DOM)에 테이블 격자를 그려서 사용자가 눈으로 보고 편집할 수 있도록 합니다.
 * 3. 셀을 클릭하면, 해당 셀의 좌표(예: B3)를 계산하여 헤더를 빛나게 하고 상단 수식창을 활성화합니다.
 * 4. 사용자가 값을 입력하면 메모장(2차원 배열)과 화면의 글자가 동기화됩니다.
 * 5. 'Excel 내보내기'를 누르면 메모장의 2차원 배열 데이터를 SheetJS 라이브러리를 통해 진짜 엑셀 파일로 변환하여 다운로드합니다.
 * ==========================================================================
 */

// 1. 설정 변수 선언 (동적 변경을 위해 let으로 변경)
let ROWS = 30; // 행의 개수 (세로)
let COLS = 26; // 열의 개수 (가로)

// 2차원 배열 데이터 저장소 (엑셀 데이터를 담아두는 변수)
// cellData[row][col] 형태로 접근합니다. (0-indexed)
let cellData = [];

// 현재 사용자가 클릭하여 선택(포커싱)한 셀의 위치를 기억하는 변수
let selectedRow = -1;
let selectedCol = -1;

// 2. DOM 엘리먼트 가져오기 (HTML 태그들을 JavaScript 변수로 연결)
const sheetContainer = document.getElementById('sheet-container');
const currentCellAddress = document.getElementById('current-cell-address');
const formulaInput = document.getElementById('formula-input');
const btnExport = document.getElementById('btn-export');
const statusText = document.getElementById('status-text');

// 신규 추가: 2차원 배열 보기 모달 엘리먼트
const btnViewArray = document.getElementById('btn-view-array');
const modalBackdrop = document.getElementById('modal-backdrop');
const arrayPreviewText = document.getElementById('array-preview-text');
const btnCloseModal = document.getElementById('btn-close-modal');
const btnCloseModalBottom = document.getElementById('btn-close-modal-bottom');
const btnCopyArray = document.getElementById('btn-copy-array');

/**
 * 3. 데이터 메모장(2차원 배열) 초기화 함수
 * 왜 필요한가: 이전 데이터를 복구하거나, 빈 스프레드시트를 안전하게 시작하기 위해서입니다.
 * 무엇을 하는가: 로컬 스토리지에 저장된 데이터를 복구하고, 없을 경우 기본 30x26 빈 그리드를 생성합니다.
 */
function initData() {
    const savedData = localStorage.getItem('antigravity_sheet_data');
    const savedRows = localStorage.getItem('antigravity_sheet_rows');
    const savedCols = localStorage.getItem('antigravity_sheet_cols');

    if (savedData && savedRows && savedCols) {
        try {
            cellData = JSON.parse(savedData);
            ROWS = parseInt(savedRows, 10);
            COLS = parseInt(savedCols, 10);
            
            // 로딩 완료 후 푸터에 마지막 자동저장 문구 복원
            setTimeout(() => {
                const autosaveStatus = document.getElementById('autosave-status');
                const autosaveDivider = document.getElementById('autosave-divider');
                const autosaveTime = document.getElementById('autosave-time');
                if (autosaveStatus && autosaveDivider && autosaveTime) {
                    autosaveTime.textContent = "자동 저장 활성화됨";
                    autosaveStatus.style.display = 'flex';
                    autosaveDivider.style.display = 'inline';
                }
            }, 100);
            return;
        } catch (e) {
            console.error("로컬 스토리지 데이터 파싱 실패, 초기화 진행:", e);
        }
    }

    // 저장된 데이터가 없는 경우 디폴트 30행, 26열로 초기화
    ROWS = 30;
    COLS = 26;
    cellData = [];
    for (let r = 0; r < ROWS; r++) {
        const row = [];
        for (let c = 0; c < COLS; c++) {
            row.push(""); // 모든 셀을 빈 칸으로 설정
        }
        cellData.push(row);
    }
}

/**
 * 4. 숫자를 알파벳 열 헤더 이름으로 바꾸는 도우미 함수 (예: 0 -> A, 25 -> Z, 26 -> AA)
 * 왜 필요한가: 컴퓨터는 0, 1, 2로 열을 세지만, 엑셀은 A, B, C 및 AA, AB 등으로 확장 표시하기 때문입니다.
 */
function getColName(colIndex) {
    let name = "";
    let temp = colIndex;
    while (temp >= 0) {
        name = String.fromCharCode((temp % 26) + 65) + name;
        temp = Math.floor(temp / 26) - 1;
    }
    return name;
}

/**
 * 5. 테이블(그리드)을 화면에 렌더링하는 함수
 * 왜 필요한가: 사용자에게 깔끔한 스프레드시트 테이블을 보여주고, 상호작용하게 만들기 위함입니다.
 * 무엇을 하는가: HTML <table> 태그를 동적으로 생성하여 화면에 추가하고, 각 셀에 이벤트 리스너를 답니다.
 */
function renderGrid() {
    // 뼈대가 될 테이블 엘리먼트 생성
    const table = document.createElement('table');
    table.className = 'excel-table';

    // (A) 테이블의 첫 번째 행 (열 머리글: Corner, A, B, C ... Z)
    const headerRow = document.createElement('tr');
    
    // 왼쪽 위 구석탱이 빈 셀 (Corner)
    const cornerHeader = document.createElement('th');
    cornerHeader.className = 'corner-header';
    headerRow.appendChild(cornerHeader);

    // A부터 Z까지 열 헤더(th) 추가
    for (let c = 0; c < COLS; c++) {
        const th = document.createElement('th');
        th.className = 'col-header';
        th.id = `col-header-${c}`; // 나중에 하이라이트 할 때 사용하기 위해 ID 부여
        th.textContent = getColName(c);
        headerRow.appendChild(th);
    }
    table.appendChild(headerRow);

    // (B) 실제 데이터 행들 (1 ~ 30행)
    for (let r = 0; r < ROWS; r++) {
        const tr = document.createElement('tr');

        // 왼쪽 행 헤더 (숫자 1, 2, 3...)
        const rowHeader = document.createElement('th');
        rowHeader.className = 'row-header';
        rowHeader.id = `row-header-${r}`; // 하이라이트용 ID 부여
        rowHeader.textContent = r + 1;
        tr.appendChild(rowHeader);

        // 각 행의 데이터 셀(td) 생성
        for (let c = 0; c < COLS; c++) {
            const td = document.createElement('td');
            td.className = 'data-cell';
            // 이 셀이 몇 번째 행과 열인지 기억할 수 있도록 데이터 속성 지정
            td.setAttribute('data-row', r);
            td.setAttribute('data-col', c);
            
            // 데이터 배열에 저장되어 있는 값을 셀에 보여줌
            td.textContent = cellData[r][c];

            // 셀 클릭 이벤트: 셀을 선택 상태로 전환
            td.addEventListener('click', (e) => {
                focusCell(r, c);
            });

            // 셀 더블클릭 이벤트: 편집 모드로 즉시 진입
            td.addEventListener('dblclick', (e) => {
                enterEditMode(td, r, c);
            });

            // 키보드 입력 지원 (엔터키를 눌렀을 때 편집 완료 처리)
            td.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') {
                    e.preventDefault(); // 엔터키로 인해 개행되는 것 방지
                    td.blur(); // 포커스를 해제하여 편집 완료(save) 유도
                }
            });

            // 셀에서 포커스가 나갔을 때 (입력 완료 후 다른 곳을 클릭했을 때)
            td.addEventListener('blur', (e) => {
                saveCellValue(td, r, c);
            });

            tr.appendChild(td);
        }
        table.appendChild(tr);
    }

    // 화면의 컨테이너에 생성한 테이블을 집어넣습니다.
    sheetContainer.innerHTML = '';
    sheetContainer.appendChild(table);

    // 푸터의 그리드 차원 텍스트 업데이트
    const gridDimensions = document.getElementById('grid-dimensions');
    if (gridDimensions) {
        gridDimensions.textContent = `${ROWS} Rows × ${COLS} Columns`;
    }
}

/**
 * 6. 특정 셀을 선택(포커스) 상태로 만드는 함수
 * 왜 필요한가: 사용자가 어느 셀을 선택했는지 보여주고, 수식창에 동기화하기 위함입니다.
 * 기능: 선택된 셀에 테두리를 그리고, 해당 행/열 머리글을 밝히고, 상단 툴바에 주소(예: C4)를 표시합니다.
 */
function focusCell(row, col) {
    // 1. 기존에 선택되어 있던 셀과 헤더의 하이라이트를 모두 지웁니다.
    clearHighlights();

    // 2. 현재 선택한 셀을 기록합니다.
    selectedRow = row;
    selectedCol = col;

    // 3. 화면에서 해당 셀 엘리먼트를 찾아서 테두리 강조 클래스를 넣습니다.
    const targetCell = getCellElement(row, col);
    if (targetCell) {
        targetCell.classList.add('focused-cell');
    }

    // 4. 행 헤더와 열 헤더를 찾아 노란색/파란색으로 빛나게 합니다.
    const colHeader = document.getElementById(`col-header-${col}`);
    const rowHeader = document.getElementById(`row-header-${row}`);
    if (colHeader) colHeader.classList.add('header-highlight');
    if (rowHeader) rowHeader.classList.add('header-highlight');

    // [신규 추가] 선택된 셀이 속한 행(세로줄)과 열(가로줄) 전체의 셀에 은은한 배경색 하이라이트 부여
    for (let c = 0; c < COLS; c++) {
        if (c !== col) { // 현재 선택된 셀 자체는 제외 (이미 focused-cell 스타일이 들어감)
            const cell = getCellElement(row, c);
            if (cell) cell.classList.add('row-col-highlight');
        }
    }
    for (let r = 0; r < ROWS; r++) {
        if (r !== row) { // 현재 선택된 셀 자체는 제외
            const cell = getCellElement(r, col);
            if (cell) cell.classList.add('row-col-highlight');
        }
    }

    // 5. 상단 주소창에 "B4" 같이 엑셀 주소 형식으로 변환하여 표시합니다.
    currentCellAddress.textContent = `${getColName(col)}${row + 1}`;

    // 6. 상단 수식 입력창을 활성화하고 현재 셀 값을 보여줍니다.
    formulaInput.disabled = false;
    formulaInput.value = cellData[row][col];
    
    updateStatus(`셀 선택 완료: ${getColName(col)}${row + 1}`);
}

/**
 * 7. 셀 더블클릭 시 편집 모드로 들어가는 함수
 * 왜 필요한가: 사용자가 해당 셀에 글씨를 키보드로 칠 수 있게 만들기 위함입니다.
 * 기능: td 태그를 contenteditable(편집 가능 상태)로 만들어 키보드 타이핑이 들어가게 합니다.
 */
function enterEditMode(tdElement, row, col) {
    tdElement.classList.add('editing-cell');
    tdElement.contentEditable = 'true';
    tdElement.focus();
    
    // 커서를 텍스트 맨 뒤로 이동시키는 기술적 처리
    const range = document.createRange();
    const sel = window.getSelection();
    range.selectNodeContents(tdElement);
    range.collapse(false); // 끝부분으로 축소
    sel.removeAllRanges();
    sel.addRange(range);
}

/**
 * 8. 셀 편집이 끝났을 때 값을 데이터 배열에 저장하는 함수
 * 왜 필요한가: 사용자가 셀에 쓴 텍스트를 컴퓨터 메모리(2차원 배열)에 안전하게 담아두기 위함입니다.
 * 기능: td 안의 글씨를 가져와 cellData 배열에 저장하고 편집 모드를 끝냅니다.
 */
function saveCellValue(tdElement, row, col) {
    tdElement.classList.remove('editing-cell');
    tdElement.contentEditable = 'false';

    const newValue = tdElement.textContent.trim();
    
    // 값이 변경되었을 때만 데이터 배열 업데이트
    if (cellData[row][col] !== newValue) {
        cellData[row][col] = newValue;
        
        // 만약 수식입력창에 있는 상태에서 셀의 값이 바뀌었다면 수식창도 업데이트
        if (selectedRow === row && selectedCol === col) {
            formulaInput.value = newValue;
        }
        updateStatus(`값 변경됨 -> ${getColName(col)}${row + 1}: "${newValue}"`);
        saveToLocalStorage(); // 변경 즉시 로컬 스토리지에 자동 저장
    }
}

/**
 * 9. 상단 수식창에서 글자를 수정할 때 실시간으로 현재 셀에 반영하는 함수
 * 왜 필요한가: 엑셀처럼 화면 위의 긴 입력창에서도 편하게 데이터를 수정할 수 있어야 하기 때문입니다.
 */
formulaInput.addEventListener('input', (e) => {
    if (selectedRow === -1 || selectedCol === -1) return;

    const newValue = e.target.value;
    
    // 1. 메모장의 데이터 변경
    cellData[selectedRow][selectedCol] = newValue;

    // 2. 화면에 있는 셀 엘리먼트의 글씨 변경
    const targetCell = getCellElement(selectedRow, selectedCol);
    if (targetCell) {
        targetCell.textContent = newValue;
    }
    saveToLocalStorage(); // 수식 바 타이핑 시 즉시 로컬 스토리지 자동 저장
});

/**
 * 10. 기존 하이라이트 청소 함수
 * 왜 필요한가: 다른 셀을 클릭했을 때 이전 셀의 선택 테두리와 헤더 불빛을 꺼주기 위함입니다.
 */
function clearHighlights() {
    // 이전 포커싱 셀 테두리 지우기
    const prevFocused = document.querySelector('.focused-cell');
    if (prevFocused) {
        prevFocused.classList.remove('focused-cell');
    }

    // 이전 헤더 불빛 끄기
    const activeHeaders = document.querySelectorAll('.header-highlight');
    activeHeaders.forEach(header => {
        header.classList.remove('header-highlight');
    });

    // [신규 추가] 이전 행/열 전체 셀 하이라이트 지우기
    const activeCells = document.querySelectorAll('.row-col-highlight');
    activeCells.forEach(cell => {
        cell.classList.remove('row-col-highlight');
    });
}

/**
 * 11. 행/열 번호로 실제 HTML td 엘리먼트를 찾아주는 도우미 함수
 */
function getCellElement(row, col) {
    return document.querySelector(`td.data-cell[data-row="${row}"][data-col="${col}"]`);
}

/**
 * 12. 하단 상태 표시줄 메시지 업데이트 함수
 */
function updateStatus(message) {
    statusText.textContent = message;
}

/**
 * 13. 키보드 방향키로 셀 간 이동하기 기능 (보너스 기능 - 사용자 경험 극대화)
 */
document.addEventListener('keydown', (e) => {
    // 만약 현재 텍스트를 편집 중인 상태(editing-cell)라면 키 입력을 방해하지 않고 브라우저의 기본 편집 동작에 맡깁니다.
    const editing = document.querySelector('.editing-cell');
    if (editing) return;

    if (selectedRow === -1 || selectedCol === -1) return;

    // 1. 방향키 이동 처리 (기존 기능 유지)
    if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key)) {
        let targetRow = selectedRow;
        let targetCol = selectedCol;
        switch (e.key) {
            case 'ArrowUp':
                if (selectedRow > 0) targetRow--;
                break;
            case 'ArrowDown':
                if (selectedRow < ROWS - 1) targetRow++;
                break;
            case 'ArrowLeft':
                if (selectedCol > 0) targetCol--;
                break;
            case 'ArrowRight':
                if (selectedCol < COLS - 1) targetCol++;
                break;
        }
        e.preventDefault(); // 웹 페이지 전체 스크롤 방지
        focusCell(targetRow, targetCol);
        return;
    }

    // 2. F2 키 입력: 현재 셀의 내용 뒤에서 편집 모드로 바로 진입
    if (e.key === 'F2') {
        const targetCell = getCellElement(selectedRow, selectedCol);
        if (targetCell) {
            enterEditMode(targetCell, selectedRow, selectedCol);
            e.preventDefault();
        }
        return;
    }

    // 3. Backspace 또는 Delete 키 입력: 셀 내부 데이터를 즉시 깨끗하게 비움
    if (e.key === 'Backspace' || e.key === 'Delete') {
        const targetCell = getCellElement(selectedRow, selectedCol);
        if (targetCell) {
            targetCell.textContent = '';
            cellData[selectedRow][selectedCol] = '';
            formulaInput.value = '';
            updateStatus(`셀 값 삭제됨 -> ${getColName(selectedCol)}${selectedRow + 1}`);
            saveToLocalStorage(); // 셀 내용 삭제 시 즉시 로컬 스토리지 자동 저장
            e.preventDefault();
        }
        return;
    }

    // 4. 일반 문자/숫자/한글 등 타이핑 시작 시 자동으로 편집 모드로 전환
    // Ctrl, Alt, Meta 등의 시스템 조합키나 Shift, Tab 같은 제어키는 제외합니다.
    const ignoredKeys = [
        'Shift', 'Control', 'Alt', 'Meta', 'CapsLock', 'Tab', 'Escape', 
        'Pause', 'ScrollLock', 'NumLock', 'PrintScreen', 'Insert', 'Home', 
        'PageUp', 'PageDown', 'End'
    ];

    if (!ignoredKeys.includes(e.key) && (e.key.length === 1 || e.key === 'Process') && !e.ctrlKey && !e.metaKey && !e.altKey) {
        const targetCell = getCellElement(selectedRow, selectedCol);
        if (targetCell) {
            // 셀의 기존 텍스트를 비우고 편집 모드로 전환합니다 (진짜 엑셀과 같은 동작)
            targetCell.textContent = '';
            enterEditMode(targetCell, selectedRow, selectedCol);
            
            // 만약 일반 영문/숫자 등 단일 문자일 경우, 첫 글자가 소실되지 않도록 직접 넣어주고 커서를 뒤로 보냅니다.
            if (e.key.length === 1 && e.key !== 'Process') {
                targetCell.textContent = e.key;
                
                // 커서를 입력한 글자 바로 뒤로 배치하는 처리
                const range = document.createRange();
                const sel = window.getSelection();
                range.selectNodeContents(targetCell);
                range.collapse(false);
                sel.removeAllRanges();
                sel.addRange(range);
                
                e.preventDefault(); // 글자가 중복해서 입력되지 않도록 브라우저 기본 동작 방지
            }
            // 한글 등 조합 문자(e.key === 'Process')는 e.preventDefault()를 하지 않고 그대로 흘려보내면
            // 브라우저가 포커스된 셀 안에서 조합을 온전히 처리합니다.
        }
    }
});

/**
 * 14. Excel 파일 내보내기 (Export) 기능
 * 왜 필요한가: 사용자가 표에 작성한 데이터를 컴퓨터에 엑셀 파일(.xlsx)로 저장하기 위함입니다.
 * 작동 기능: SheetJS 라이브러리를 사용해 2차원 데이터 배열을 시트 구조로 변환한 뒤 브라우저 다운로드를 실행합니다.
 */
btnExport.addEventListener('click', () => {
    try {
        updateStatus("Excel 파일 생성 중...");

        // 1. 새 엑셀 통합 문서(Workbook) 생성
        const wb = XLSX.utils.book_new();

        // 2. 2차원 배열 데이터를 SheetJS용 시트(Worksheet) 객체로 변환
        // cellData에 들어있는 30x26 배열이 A1 ~ Z30 주소에 매핑됩니다.
        const ws = XLSX.utils.aoa_to_sheet(cellData);

        // 3. 통합 문서에 시트 추가
        XLSX.utils.book_append_sheet(wb, ws, "Sheet1");

        // 4. 컴퓨터에 엑셀 파일로 쓰기 (브라우저 다운로드 팝업 실행)
        const filename = `Antigravity_Sheet_${new Date().toISOString().slice(0,10)}.xlsx`;
        XLSX.writeFile(wb, filename);

        updateStatus("Excel 파일 내보내기 성공!");
        alert("엑셀 파일이 성공적으로 생성되어 다운로드 폴더에 저장되었습니다!");
    } catch (error) {
        console.error("Excel 내보내기 오류:", error);
        updateStatus("Excel 내보내기 실패!");
        alert("엑셀 파일 생성 중 오류가 발생했습니다. 개발자 콘솔을 확인하세요.");
    }
});

/**
 * 14.5. 2차원 배열 수집 데이터 보기 모달 기능 구현
 * 왜 필요한가: 사용자가 셀들에 입력한 데이터가 실제로 2차원 배열에 완벽하게 수집되고 있는지 증명하고 시각적으로 확인하기 위해서입니다.
 * 무엇을 하나요: 수집된 2차원 배열 데이터를 행마다 줄바꿈을 적용한 JSON 텍스트 형식으로 보기좋게 출력하고 복사할 수 있게 돕습니다.
 */
// 모달 열기 버튼 이벤트
btnViewArray.addEventListener('click', () => {
    // 2차원 배열을 1행당 1줄씩 보기 좋게 예쁘게 가공합니다.
    const formatted = "[\n" + cellData.map(row => "  " + JSON.stringify(row)).join(",\n") + "\n]";
    arrayPreviewText.textContent = formatted;
    
    // 모달 활성화 (CSS의 active 클래스를 붙임)
    modalBackdrop.classList.add('active');
    updateStatus("실시간 2차원 수집 배열 데이터 조회 중");
});

// 모달 닫기 함수
function closeModal() {
    modalBackdrop.classList.remove('active');
    updateStatus("스프레드시트가 준비되었습니다.");
}

// 닫기 버튼들 클릭 시 모달 닫기
btnCloseModal.addEventListener('click', closeModal);
btnCloseModalBottom.addEventListener('click', closeModal);

// 모달 바깥의 어두운 배경을 눌러도 닫히도록 설정
modalBackdrop.addEventListener('click', (e) => {
    if (e.target === modalBackdrop) {
        closeModal();
    }
});

// 클립보드 복사 버튼 이벤트
btnCopyArray.addEventListener('click', () => {
    const textToCopy = arrayPreviewText.textContent;
    navigator.clipboard.writeText(textToCopy).then(() => {
        const originalText = btnCopyArray.textContent;
        btnCopyArray.textContent = "복사 성공! ✓";
        btnCopyArray.style.backgroundColor = "#10b981";
        btnCopyArray.style.color = "#fff";
        btnCopyArray.style.borderColor = "#10b981";
        
        setTimeout(() => {
            btnCopyArray.textContent = originalText;
            btnCopyArray.style.backgroundColor = "";
            btnCopyArray.style.color = "";
            btnCopyArray.style.borderColor = "";
        }, 1500);
    }).catch(err => {
        console.error("복사 실패:", err);
        alert("복사에 실패했습니다. 직접 복사해 주세요.");
    });
});

// 15. 앱 구동 시작
initData();
renderGrid();
updateStatus("스프레드시트가 준비되었습니다.");

/**
 * 16. 로컬 스토리지 데이터 자동 저장 시스템
 * 왜 필요한가: 브라우저가 예기치 않게 새로고침되더라도 사용자의 노고가 담긴 시트 데이터를 유실하지 않기 위함입니다.
 * 무엇을 하나요: cellData 배열과 현재 행/열 크기를 로컬 스토리지에 저장하고, 하단 푸터에 저장 완료 상태와 저장 시각을 표시합니다.
 */
function saveToLocalStorage() {
    try {
        localStorage.setItem('antigravity_sheet_data', JSON.stringify(cellData));
        localStorage.setItem('antigravity_sheet_rows', ROWS.toString());
        localStorage.setItem('antigravity_sheet_cols', COLS.toString());
        
        const autosaveStatus = document.getElementById('autosave-status');
        const autosaveDivider = document.getElementById('autosave-divider');
        const autosaveTime = document.getElementById('autosave-time');
        
        if (autosaveStatus && autosaveDivider && autosaveTime) {
            const now = new Date();
            const hours = String(now.getHours()).padStart(2, '0');
            const minutes = String(now.getMinutes()).padStart(2, '0');
            const seconds = String(now.getSeconds()).padStart(2, '0');
            
            autosaveTime.textContent = `자동 저장 완료 (${hours}:${minutes}:${seconds})`;
            autosaveStatus.style.display = 'flex';
            autosaveDivider.style.display = 'inline';
        }
    } catch (error) {
        console.error("로컬 스토리지 자동 저장 실패:", error);
    }
}

/**
 * 17. 행 및 열 동적 추가/삭제 기능 구현
 * 왜 필요한가: 사용자가 표의 크기를 유동적으로 확장하거나 필요 없는 영역을 지워 데이터를 정돈할 수 있게 하기 위함입니다.
 * 무엇을 하나요: 선택된 셀의 위치(없을 경우 맨 끝)를 기준으로 2차원 배열 요소를 splice 처리하고 화면을 갱신합니다.
 */
const btnAddRow = document.getElementById('btn-add-row');
const btnDeleteRow = document.getElementById('btn-delete-row');
const btnAddCol = document.getElementById('btn-add-col');
const btnDeleteCol = document.getElementById('btn-delete-col');

// (A) 행 추가
function insertRow() {
    let insertIndex = ROWS; // 선택이 없으면 맨 마지막에 추가
    if (selectedRow !== -1) {
        insertIndex = selectedRow + 1; // 선택된 셀 바로 아래에 추가
    }
    
    const newRow = new Array(COLS).fill("");
    cellData.splice(insertIndex, 0, newRow);
    ROWS++;
    
    renderGrid();
    
    // 행 삽입 후 삽입된 행 위치로 포커스 이동하여 계속 작업하도록 편의 제공
    if (selectedRow !== -1) {
        focusCell(insertIndex, selectedCol);
    }
    
    saveToLocalStorage();
    updateStatus(`새로운 행이 추가되었습니다. (위치: ${insertIndex + 1}행)`);
}

// (B) 행 삭제
function deleteRow() {
    if (ROWS <= 1) {
        alert("더 이상 삭제할 수 없습니다. 최소 1개 이상의 행이 필요합니다.");
        return;
    }

    let targetIndex = ROWS - 1; // 기본적으로 맨 마지막 행 삭제
    if (selectedRow !== -1) {
        targetIndex = selectedRow;
    }
    
    // 해당 행에 데이터가 존재하는지 안전 검사 수행
    const hasData = cellData[targetIndex].some(cell => cell !== "");
    if (hasData) {
        const confirmDelete = confirm(`${targetIndex + 1}행에 기존 작성 데이터가 존재합니다. 정말로 이 행을 완전히 삭제하시겠습니까?`);
        if (!confirmDelete) return;
    }
    
    cellData.splice(targetIndex, 1);
    ROWS--;
    
    // 삭제 후 포커싱 초기화
    clearHighlights();
    selectedRow = -1;
    selectedCol = -1;
    formulaInput.disabled = true;
    formulaInput.value = "";
    currentCellAddress.textContent = "--";
    
    renderGrid();
    saveToLocalStorage();
    updateStatus(`행이 성공적으로 삭제되었습니다. (위치: ${targetIndex + 1}행)`);
}

// (C) 열 추가
function insertCol() {
    let insertIndex = COLS; // 선택이 없으면 맨 오른쪽에 추가
    if (selectedCol !== -1) {
        insertIndex = selectedCol + 1; // 선택된 셀 바로 오른쪽에 추가
    }
    
    // 각 행 데이터 리스트 순회하며 지정된 열 인덱스 위치에 빈칸 삽입
    for (let r = 0; r < ROWS; r++) {
        cellData[r].splice(insertIndex, 0, "");
    }
    COLS++;
    
    renderGrid();
    
    // 열 삽입 후 포커스 이동하여 자연스러운 흐름 유지
    if (selectedCol !== -1) {
        focusCell(selectedRow, insertIndex);
    }
    
    saveToLocalStorage();
    updateStatus(`새로운 열이 추가되었습니다. (위치: ${getColName(insertIndex)}열)`);
}

// (D) 열 삭제
function deleteCol() {
    if (COLS <= 1) {
        alert("더 이상 삭제할 수 없습니다. 최소 1개 이상의 열이 필요합니다.");
        return;
    }

    let targetIndex = COLS - 1; // 기본적으로 맨 마지막 열 삭제
    if (selectedCol !== -1) {
        targetIndex = selectedCol;
    }
    
    // 해당 열에 데이터가 존재하는지 안전 검사 수행
    let hasData = false;
    for (let r = 0; r < ROWS; r++) {
        if (cellData[r][targetIndex] !== "") {
            hasData = true;
            break;
        }
    }
    
    if (hasData) {
        const confirmDelete = confirm(`${getColName(targetIndex)}열에 기존 작성 데이터가 존재합니다. 정말로 이 열을 완전히 삭제하시겠습니까?`);
        if (!confirmDelete) return;
    }
    
    // 각 행에서 지정된 인덱스의 열 데이터 제거
    for (let r = 0; r < ROWS; r++) {
        cellData[r].splice(targetIndex, 1);
    }
    COLS--;
    
    // 삭제 후 포커싱 초기화
    clearHighlights();
    selectedRow = -1;
    selectedCol = -1;
    formulaInput.disabled = true;
    formulaInput.value = "";
    currentCellAddress.textContent = "--";
    
    renderGrid();
    saveToLocalStorage();
    updateStatus(`열이 성공적으로 삭제되었습니다. (위치: ${getColName(targetIndex)}열)`);
}

// 이벤트 바인딩
btnAddRow.addEventListener('click', insertRow);
btnDeleteRow.addEventListener('click', deleteRow);
btnAddCol.addEventListener('click', insertCol);
btnDeleteCol.addEventListener('click', deleteCol);
