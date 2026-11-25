import * as GC from '@grapecity-software/spread-sheets';

const fields = ['ID', 'Name', 'Age'];
export const peopleTableName = 'dataRangePeople';
const peopleViewName = 'dataRangePeopleView';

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
    if (!sheet.dataRanges.get('DataRangeName')) {
        sheet.dataRanges.add('DataRangeName', new CustomDataProvider(workbook),
            new GC.Spread.Sheets.Range(2, 2, view.length() + 1, fields.length));
    }
    sheet.dataRanges.get('DataRangeName').repaint();
    console.log('DataRange 已连接 DataManager:', peopleTableName, await table.fetch());
}
