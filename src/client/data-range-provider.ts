import * as GC from '@grapecity-software/spread-sheets';

const fields = ['ID', 'Name', 'Age'];
export const peopleTableName = 'dataRangePeople';
const peopleViewName = 'dataRangePeopleView';
const rangeName = 'DataRangeName';
const headerStyle = new GC.Spread.Sheets.Style('#234D78', '#FFFFFF');
headerStyle.fontWeight = 'bold';
const oddRowStyle = new GC.Spread.Sheets.Style('#F3F8FE');
const evenRowStyle = new GC.Spread.Sheets.Style('#E3EFFB');
const workbooksPreservingValues = new WeakSet<GC.Spread.Sheets.Workbook>();

export function preserveDataRangeValues<T>(workbook: GC.Spread.Sheets.Workbook, execute: () => T): T {
    if (workbooksPreservingValues.has(workbook)) return execute();
    workbooksPreservingValues.add(workbook);
    try {
        return execute();
    } finally {
        workbooksPreservingValues.delete(workbook);
    }
}

// 19.2.0 本地 View 的行操作由运行时提供，尚未列在 View 声明中。
type LocalPeopleView = GC.Data.View & {
    insertItem(index: number, item: Record<string, null>, onSuccess: () => void): void;
    saveItem(index: number): void;
    removeItem(index: number, count: number): void;
};

function resizeDataRange(dataRange: GC.Spread.Sheets.DataRange.DataRange, recordCount: number) {
    const { row, col, rowCount, colCount } = dataRange.range();
    // 表为空时留一行，以便通过工作表的插入行命令重新添加记录。
    const requiredRows = Math.max(1, recordCount) + 1;
    if (rowCount !== requiredRows) {
        dataRange.range(new GC.Spread.Sheets.Range(row, col, requiredRows, colCount));
    } else {
        dataRange.repaint();
    }
}

export async function refreshPeopleDataRange(workbook: GC.Spread.Sheets.Workbook) {
    const view = workbook.dataManager().tables[peopleTableName]?.views[peopleViewName];
    if (!view) return;
    await view.fetch(true);
    for (let i = 0; i < workbook.getSheetCount(); i++) {
        const dataRange = workbook.getSheet(i).dataRanges.get(rangeName);
        if (dataRange) resizeDataRange(dataRange, view.length());
    }
}

// DataRange 只负责显示；实际数据始终由当前工作簿的 DataManager 管理。
export class CustomDataProvider implements GC.Spread.Sheets.DataRange.IDataProvider {
    host: GC.Spread.Sheets.DataRange.DataRange;
    readonly typeName = 'CustomDataProvider';
    private tableName = peopleTableName;
    private viewName = peopleViewName;
    private view: GC.Data.View | null = null;
    private source: GC.Spread.Sheets.Bindings.CellBindingSource | null = null;

    constructor(private workbook: GC.Spread.Sheets.Workbook) {}

    private getSource() {
        const table = this.workbook.dataManager().tables[this.tableName];
        const view = table?.views[this.viewName];
        if (!view) return null;
        if (view !== this.view) {
            this.view = view;
            // 19.2.0 已验证支持以 View 创建绑定源，无需创建 TableSheet。
            this.source = new GC.Spread.Sheets.Bindings.CellBindingSource(view);
        }
        return this.source;
    }

    getStyle(row: number) {
        if (row === 0) return headerStyle;
        return row % 2 === 1 ? oddRowStyle : evenRowStyle;
    }

    getValue(row: number, col: number) {
        const field = fields[col];
        if (!field) return null;
        if (row === 0) return field;
        const source = this.getSource();
        if (!source || row < 1 || row > this.view.length()) return null;
        source.activeRecordIndex(row - 1);
        return source.getValue(field) ?? null;
    }

    setValue(row: number, col: number, value: unknown, changes?: any[]) {
        const field = fields[col];
        const source = this.getSource();
        // 表头和无效坐标不写入底层工作表，避免产生两份不同的数据。
        if (!source || !field || row < 1 || row > this.view.length()) return true;
        source.activeRecordIndex(row - 1);
        const oldValue = source.getValue(field);
        if (Object.is(oldValue, value)) return true;
        changes?.push({ row, col, oldValue });
        source.setValue(field, value as Object);
        this.host?.repaint();
        return true;
    }

    undo(change: { row: number; col: number; oldValue: unknown }) {
        this.setValue(change.row, change.col, change.oldValue);
    }

    onClear(row: number, col: number, rowCount: number, colCount: number, changes: any[]) {
        if (workbooksPreservingValues.has(this.workbook)) return false;
        for (let r = Math.max(1, row); r < row + rowCount; r++) {
            for (let c = col; c < col + colCount; c++) {
                this.setValue(r, c, null, changes);
            }
        }
        // 允许同一选区内的普通工作表单元格继续清除。
        return false;
    }

    onRowChange(row: number, rowCount: number, changeType: 'add' | 'delete') {
        if (!this.getSource() || row < 1) return;
        const view = this.view as LocalPeopleView;
        const index = row - 1;
        if (changeType === 'add') {
            for (let i = 0; i < rowCount; i++) {
                const position = index + i;
                view.insertItem(position, { ID: null, Name: null, Age: null }, () => view.saveItem(position));
            }
        } else {
            const count = Math.min(rowCount, view.length() - index);
            if (count > 0) view.removeItem(index, count);
        }
        resizeDataRange(this.host, view.length());
    }

    toJSON() {
        // 只保存连接信息，DataManager 数据由工作簿快照统一保存。
        return { typeName: this.typeName, tableName: this.tableName, viewName: this.viewName };
    }

    fromJSON(json: { typeName: string; [key: string]: any }) {
        this.tableName = json.tableName;
        this.viewName = json.viewName;
        this.view = null;
        this.source = null;
    }
}

export function registerDataRangeProvider(workbook: GC.Spread.Sheets.Workbook) {
    // 每个 iframe 都必须注册，供协同快照反序列化时创建 Provider。
    (window as any).CustomDataProvider = class extends CustomDataProvider {
        constructor() { super(workbook); }
    };
}

export async function initializeDataRange(workbook: GC.Spread.Sheets.Workbook) {
    const dataManager = workbook.dataManager();
    let table = dataManager.tables[peopleTableName];
    if (!table) {
        table = dataManager.addTable(peopleTableName, {
            data: [
                { ID: '1', Name: 'Mike', Age: '18' },
                { ID: '2', Name: 'Joe', Age: '19' },
                { ID: '3', Name: 'Nick', Age: '30' },
                { ID: '4', Name: 'Sam', Age: '26' }
            ]
        });
    }
    const view = table.views[peopleViewName] || table.addView(peopleViewName, fields);
    await view.fetch();

    const sheet = workbook.getActiveSheet();
    const dataRange = sheet.dataRanges.get(rangeName) ?? sheet.dataRanges.add(
        rangeName, new CustomDataProvider(workbook), new GC.Spread.Sheets.Range(2, 2, 2, fields.length)
    );
    resizeDataRange(dataRange, view.length());
    console.log('DataRange 已连接 DataManager:', peopleTableName, await table.fetch());
}
