// 在项目根目录执行 npm exec -- webpack --entry-reset --entry ./app.js --output-filename view-api.js。
// 在同源 HTML 中以 defer 加载生成的 view-api.js，再用项目的协同服务打开页面。
import '@grapecity-software/spread-sheets/styles/gc.spread.sheets.excel2013white.css';
import * as GC from '@grapecity-software/spread-sheets';
import '@grapecity-software/spread-sheets-tablesheet';
import '@grapecity-software/spread-sheets-collaboration-addon';
import { Client } from '@grapecity-software/js-collaboration-client';
import { SharedDoc, TypesManager } from '@grapecity-software/js-collaboration-ot-client';
import { bind, OpType, type } from '@grapecity-software/spread-sheets-collaboration-client';

const { Workbook, Range, Style } = GC.Spread.Sheets;
const fields = ['ID', 'Name', 'Age'];
const tableName = 'dataRangePeople';
const viewName = 'dataRangePeopleView';
const headerStyle = new Style('#234D78', '#FFFFFF');
headerStyle.fontWeight = 'bold';
const rowStyle = new Style('#F3F8FE');

TypesManager.register(type);

async function connectWorkbook(host, room) {
    const workbook = new Workbook(host);
    const doc = new SharedDoc(new Client().connect(room));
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
        await doc.create(workbook.collaboration.toSnapshot(), type.uri, {});
        await doc.hardRollback();
    }

    await bind(workbook, doc);
    const view = workbook.dataManager().tables[tableName].views[viewName];
    await view.fetch();
    return { workbook, doc, view };
}

async function mountClient(host, saveButton, room, user) {
    const { workbook, doc, view } = await connectWorkbook(host, room);
    const editedRows = new Set();
    const dataRange = workbook.getActiveSheet().dataRanges.add('DataRangeName', {
        getStyle(row) {
            return row === 0 ? headerStyle : rowStyle;
        },
        getValue(row, col) {
            const field = fields[col];
            return row === 0 ? fields[col] : (view.getRowData(row - 1)?.[field] ?? null);
        },
        setValue(row, col, value) {
            const index = row - 1;
            const field = fields[col];
            if (index < 0 || index >= view.length() || !field) return true;
            const data = { ...view.getRowData(index) };
            if (Object.is(data[field], value)) return true;
            data[field] = value;
            // A 单独调用 updateItem，B 紧接着调用 saveItem，作为对照。
            view.updateItem(index, data);
            console.log('[View updateItem]', user, index, field, value);
            if (saveButton) {
                editedRows.add(index);
                saveButton.disabled = false;
            } else {
                view.saveItem(index);
            }
            dataRange.repaint();
            return true;
        }
    }, new Range(2, 2, view.length() + 1, fields.length));

    saveButton?.addEventListener('click', () => {
        for (const index of editedRows) view.saveItem(index);
        editedRows.clear();
        saveButton.disabled = true;
    });

    let refresh = Promise.resolve();
    doc.on('op', (changeSet, source) => {
        const updates = changeSet.ops.filter(op => op.type === OpType.updateLocalRecord);
        if (updates.length === 0) return;
        const isLocal = source === doc.connection.id;
        console.log('[View 协同 op]', user, isLocal ? '本地' : '远端', updates);
        if (!isLocal) {
            refresh = refresh.then(async () => {
                await view.fetch(true);
                dataRange.repaint();
            }).catch(error => console.error('View 刷新失败', error));
        }
    });
}

async function main() {
    const room = 'view-api-' + (new URLSearchParams(location.search).get('room') || 'demo');
    const layout = document.createElement('main');
    layout.style.cssText = 'display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;font:14px system-ui';
    layout.innerHTML = `
        <section>
            <p style="height:26px">客户端 A · 仅 updateItem <button type="button" disabled>调用 saveItem 对照</button></p>
            <div id="view-api-left" style="height:75vh"></div>
        </section>
        <section>
            <p style="height:26px">客户端 B · updateItem + saveItem</p>
            <div id="view-api-right" style="height:75vh"></div>
        </section>
    `;
    document.body.append(layout);
    await mountClient(layout.querySelector('#view-api-left'), layout.querySelector('button'), room, 'A');
    await mountClient(layout.querySelector('#view-api-right'), null, room, 'B');
}

main().catch(error => console.error('View 协同示例初始化失败', error));
