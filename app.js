import '@grapecity-software/spread-sheets/styles/gc.spread.sheets.excel2013white.css';
import * as GC from '@grapecity-software/spread-sheets';
import '@grapecity-software/spread-sheets-tablesheet';
import '@grapecity-software/spread-sheets-collaboration-addon';
import { Client } from '@grapecity-software/js-collaboration-client';
import { OTError, SharedDoc, TypesManager } from '@grapecity-software/js-collaboration-ot-client';
import { bind, OpType, type } from '@grapecity-software/spread-sheets-collaboration-client';

const { Events, Range, Style, Workbook } = GC.Spread.Sheets;
const fields = ['ID', 'Name', 'Age'];
const tableName = 'dataRangePeople';
const viewName = 'dataRangePeopleView';
const rangeName = 'DataRangeName';
const startRow = 2;
const startCol = 2;
const headerStyle = new Style('#234D78', '#FFFFFF');
headerStyle.fontWeight = 'bold';
const oddRowStyle = new Style('#F3F8FE');
const evenRowStyle = new Style('#E3EFFB');
const recordOpTypes = new Set([OpType.updateLocalRecord, OpType.insertLocalRecord, OpType.removeLocalRecord]);

TypesManager.register(type);

async function bindRoom(workbook, doc) {
    await doc.fetch();
    if (!doc.type) {
        const table = workbook.dataManager().addTable(tableName, {
            data: [
                { ID: '1', Name: 'Mike', Age: '18' },
                { ID: '2', Name: 'Joe', Age: '19' },
                { ID: '3', Name: 'Nick', Age: '30' },
                { ID: '4', Name: 'Sam', Age: '26' }
            ]
        });
        await table.addView(viewName, fields).fetch();
        try {
            await doc.create(workbook.collaboration.toSnapshot(), type.uri, {});
        } catch (error) {
            if (error.code !== Number(OTError.CODES.ERR_DOC_ALREADY_CREATED)) throw error;
        }
        await doc.hardRollback();
    }
    await bind(workbook, doc);
}

async function mountClient(panel, room, user) {
    const host = panel.querySelector('.workbook');
    const status = panel.querySelector('.status');
    const count = panel.querySelector('.record-count');
    const addButton = panel.querySelector('.add-record');
    const deleteButton = panel.querySelector('.delete-record');
    const workbook = new Workbook(host);
    const connection = new Client().connect(room);
    const doc = new SharedDoc(connection);
    let sheet;
    let view;
    let dataRange;
    let refresh = Promise.resolve();

    function selectedRecordIndex() {
        const row = sheet.getActiveRowIndex() - startRow - 1;
        const col = sheet.getActiveColumnIndex() - startCol;
        const rowSelected = sheet.getSelections().some(selection => selection.col === -1 && selection.row >= 0);
        return row >= 0 && row < view.length() && (rowSelected || (col >= 0 && col < fields.length)) ? row : -1;
    }

    function updateActions() {
        addButton.disabled = !connection.connected || !view;
        deleteButton.disabled = addButton.disabled || selectedRecordIndex() < 0;
    }

    function showStatus(state, message) {
        status.dataset.state = state;
        status.textContent = message;
        updateActions();
    }

    function updateRange() {
        const recordCount = view.length();
        if (dataRange.range().rowCount !== recordCount + 1) {
            dataRange.range(new Range(startRow, startCol, recordCount + 1, fields.length));
        } else {
            dataRange.repaint();
        }
        count.textContent = `${recordCount} 条记录`;
        updateActions();
    }

    function focusRecord(index) {
        sheet.setActiveCell(startRow + index + 1, startCol + 1);
        updateActions();
        workbook.focus();
    }

    const provider = {
        getStyle(row) {
            if (row === 0) return headerStyle;
            return row % 2 === 1 ? oddRowStyle : evenRowStyle;
        },
        getValue(row, col) {
            const field = fields[col];
            if (row === 0) return field;
            return view.getRowData(row - 1)?.[field] ?? null;
        },
        setValue(row, col, value) {
            const index = row - 1;
            const field = fields[col];
            if (index < 0 || index >= view.length() || !field) return true;
            const data = { ...view.getRowData(index) };
            if (Object.is(data[field], value)) return true;
            data[field] = value;
            view.updateItem(index, data);
            this.host.repaint();
            return true;
        },
        onClear(row, col, rowCount, colCount) {
            for (let r = Math.max(1, row); r < row + rowCount; r++) {
                for (let c = col; c < col + colCount; c++) {
                    this.setValue(r, c, null);
                }
            }
            return false;
        }
    };

    async function loadRange() {
        const nextView = workbook.dataManager().tables[tableName].views[viewName];
        await nextView.fetch(true);
        const nextSheet = workbook.getActiveSheet();
        if (sheet !== nextSheet) {
            sheet?.unbind(Events.SelectionChanged, updateActions);
            sheet = nextSheet;
            sheet.bind(Events.SelectionChanged, updateActions);
        }
        view = nextView;
        dataRange = sheet.dataRanges.get(rangeName) ?? sheet.dataRanges.add(
            rangeName, provider, new Range(startRow, startCol, view.length() + 1, fields.length)
        );
        updateRange();
    }

    function queueRefresh() {
        refresh = refresh.then(loadRange).catch(error => {
            console.error('View 数据刷新失败', user, error);
        });
    }

    try {
        connection.on('disconnect', () => showStatus('offline', '连接中断'));
        connection.on('reconnectAttempts', () => showStatus('loading', '正在重连'));
        connection.on('reconnect', () => {
            if (view) showStatus('ready', '已连接');
        });
        await bindRoom(workbook, doc);
        await loadRange();
        showStatus(connection.connected ? 'ready' : 'offline', connection.connected ? '已连接' : '连接中断');
    } catch (error) {
        connection.close();
        showStatus('error', '连接失败');
        console.error('View 协同初始化失败', user, error);
        return;
    }

    addButton.addEventListener('click', () => {
        const index = view.length();
        view.insertItem(index, { ID: null, Name: null, Age: null });
        updateRange();
        focusRecord(index);
    });

    deleteButton.addEventListener('click', () => {
        const index = selectedRecordIndex();
        if (index < 0) return;
        view.removeItem(index, 1);
        updateRange();
        focusRecord(Math.min(index, view.length() - 1));
    });

    doc.on('op', (changeSet, source) => {
        const ops = changeSet.ops.filter(op => recordOpTypes.has(op.type));
        if (ops.length === 0) return;
        const isLocal = source === connection.id;
        console.log('[View 协同 op]', user, isLocal ? '本地' : '远端', ops);
        if (!isLocal || ops.some(op => op.type !== OpType.updateLocalRecord)) queueRefresh();
    });
    doc.on('hardRollback', queueRefresh);
    doc.on('restore', queueRefresh);
}

const room = 'view-api-' + (new URLSearchParams(location.search).get('room')?.trim() || 'demo');
document.querySelector('#room-name').textContent = room;
const template = document.querySelector('#client-template');
const clients = document.querySelector('#clients');
for (const user of ['A', 'B']) {
    const panel = template.content.firstElementChild.cloneNode(true);
    panel.querySelector('h2').textContent = `客户端 ${user}`;
    clients.append(panel);
    void mountClient(panel, room, user);
}
