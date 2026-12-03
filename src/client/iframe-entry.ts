import "@grapecity-software/spread-sheets/styles/gc.spread.sheets.excel2013white.css";
import "@grapecity-software/spread-sheets-designer/styles/gc.spread.sheets.designer.light.min.css";

import * as GC from '@grapecity-software/spread-sheets';
import '@grapecity-software/spread-sheets-shapes';
import '@grapecity-software/spread-sheets-charts';
import '@grapecity-software/spread-sheets-slicers';
import '@grapecity-software/spread-sheets-barcode';
import '@grapecity-software/spread-sheets-print';
import '@grapecity-software/spread-sheets-pdf';
import '@grapecity-software/spread-sheets-formula-panel';
import '@grapecity-software/spread-sheets-pivot-addon';
import '@grapecity-software/spread-sheets-tablesheet';

// import resources
import '@grapecity-software/spread-sheets-designer-resources-cn';

import * as GCD from "@grapecity-software/spread-sheets-designer";
import '@grapecity-software/spread-sheets-collaboration-addon';
import "@grapecity-software/spread-sheets-resources-zh";

import { Client, Connection } from "@grapecity-software/js-collaboration-client";
import * as OT from "@grapecity-software/js-collaboration-ot-client";
import { Presence } from "@grapecity-software/js-collaboration-presence-client";
import { bind, bindPresence, IChangeSet, IPresence, OpType, type } from "@grapecity-software/spread-sheets-collaboration-client";
import { SharedDoc } from "@grapecity-software/js-collaboration-ot-client";

// add license
// GCD.Spread.Sheets.Designer.LicenseKey = '';
// GC.Spread.Sheets.LicenseKey = '';

import {
    MessageType,
    ICreateSpreadMessage,
    IUser
} from './message-protocol';

import {
    initializeDataRange,
    preserveDataRangeValues,
    refreshPeopleDataRange,
    registerDataRangeProvider
} from './data-range-provider';

// switch culture
GC.Spread.Common.CultureManager.culture('zh-cn');

OT.TypesManager.register(type);

let currentDesigner: GCD.Spread.Sheets.Designer.Designer | null = null;
let currentDoc: SharedDoc<any, IChangeSet> | null = null;
let currentConn: Connection | null = null;

interface IDom extends HTMLElement {
    _mouseoverHandler: () => void;
    _mouseoutHandler: () => void;
}

function clearUserPresence() {
    const presenceDiv = document.getElementById('user-presence');
    if (!presenceDiv) return;

    while (presenceDiv.firstChild) {
        const child = presenceDiv.firstChild as IDom;
        if (child._mouseoverHandler) {
            child.removeEventListener('mouseover', child._mouseoverHandler);
        }
        if (child._mouseoutHandler) {
            child.removeEventListener('mouseout', child._mouseoutHandler);
        }
        presenceDiv.removeChild(child);
    }
}

function renderPresences(presences: IPresence[]) {
    const presenceDiv = document.getElementById('user-presence');
    if (!presenceDiv) return;

    clearUserPresence();

    presences.forEach(presence => {
        const user = presence.user;
        const circle = document.createElement('div') as unknown as IDom;
        circle.className = 'presence-item';
        circle.style.backgroundColor = user.color || '#007bff';
        circle.textContent = user.name.charAt(0).toUpperCase();

        const mouseoverHandler = () => {
            circle.style.width = '97px';
            circle.style.padding = "0px 5px";
            circle.textContent = user.name.charAt(0).toUpperCase() + user.name.slice(1);
        };

        const mouseoutHandler = () => {
            circle.style.width = '24px';
            circle.style.padding = "0px";
            circle.textContent = user.name.charAt(0).toUpperCase();
        };

        circle._mouseoverHandler = mouseoverHandler;
        circle._mouseoutHandler = mouseoutHandler;

        circle.addEventListener('mouseover', mouseoverHandler);
        circle.addEventListener('mouseout', mouseoutHandler);

        presenceDiv.appendChild(circle);
    });
}

function createConfig(GC: any) {
    const config = GC.Spread.Sheets.Designer.DefaultConfig;

    delete config.fileMenu;
    disableSchemaCommands(config, GC);
    preserveValuesForDesignerClearCommands(config);
    return config;
}

function preserveValuesForDesignerClearCommands(config: any) {
    const { CommandNames, getCommand } = GCD.Spread.Sheets.Designer;
    // 19.2.0 的 onClear 未区分清除内容、格式及批注。
    for (const name of [CommandNames.ClearFormat, CommandNames.ClearComments]) {
        const command = getCommand(name);
        if (!command?.execute) continue;
        config.commandMap[name] = {
            ...command,
            execute: function (context, propertyName, args) {
                return preserveDataRangeValues(context.Spread, () =>
                    command.execute.call(this, context, propertyName, args)
                );
            }
        };
    }
}

function disableSchemaCommands(config: any, designerNS: any) {
    const commands = ['loadSchema', 'saveSchema'];
    config.commandMap ||= {};

    commands.forEach((commandName) => {
        const command = designerNS.Spread.Sheets.Designer.getCommand(commandName);
        if (!command) {
            return;
        }
        config.commandMap[commandName] = {
            ...command,
            enableContext: 'false'
        };
    });
}

const mockUsers = [
    { id: '1', name: 'User1', color: 'red' },
    { id: '2', name: 'User2', color: 'green' },
    { id: '3', name: 'User3', color: 'blue' },
    { id: '4', name: 'User4', color: 'purple' },
];

async function createSpread(user: IUser, roomId: string) {
    const hostId = 'spread-host';
    const designer = new GCD.Spread.Sheets.Designer.Designer(hostId);
    GC.Spread.Common.UserManager.configure({
        get: async (id: string) => {
            return mockUsers.find((item) => item.id === id);
        },
        search: async (query: string) => {
            return mockUsers.filter((item) => item.name.indexOf(query) > -1);
        },
    });
    const config = createConfig(GCD);
    designer.setConfig(config);

    const workbook = designer.getWorkbook() as any;
    registerDataRangeProvider(workbook);
    const conn = new Client().connect(roomId);
    const doc = new OT.SharedDoc<any, IChangeSet>(conn);
    const presence = new Presence<IPresence>(conn);
    console.log('Creating spread for user:', user, 'in room:', roomId);
    console.log(doc.type);

    await doc.fetch();
    if (!doc.type) {
        await initializeDataRange(workbook);
        workbook.getActiveSheet().setValue(0, 0, 'This is a collaborative spreadsheet. Start editing!');
        try {
            await doc.create(workbook.collaboration.toSnapshot(), type.uri, {});
        } catch (error) {
            if ((error as { code?: number }).code !== Number(OT.OTError.CODES.ERR_DOC_ALREADY_CREATED)) {
                throw error;
            }
        }

        // 并发创建时，本地可能仍保有为 create 生成的表 ID。
        // 清除本地创建状态，再按服务端保存的快照绑定工作簿。
        await doc.hardRollback();
        if (!doc.type || !doc.data || !doc.version) {
            throw new Error(`未能加载房间 ${roomId} 的服务端快照`);
        }
    }

    await bind(workbook, doc);
    // bind 会从快照重建 DataManager；重新获取表和视图，兼容已有房间。
    await initializeDataRange(workbook);
    // DataManager 的远端记录已回放，但 View 可能仍缓存旧值；仅 repaint 不足以更新。
    // 串行刷新，避免连续编辑触发的多次 fetch 相互交错。
    let refreshDataRange = Promise.resolve();
    doc.on('op', (changeSet, source) => {
        const isLocal = source === doc.connection.id;
        const needsRefresh = changeSet.ops.some(op =>
            op.type === OpType.insertLocalRecord || op.type === OpType.removeLocalRecord ||
            (!isLocal && (op as { module?: string }).module === 'dataManager')
        );
        if (!needsRefresh) return;

        // 本地记录增删的撤销和重做也通过协同 op 回放。
        refreshDataRange = refreshDataRange.then(() => refreshPeopleDataRange(workbook))
            .catch(error => console.error('DataRange 数据刷新失败:', error));
    });
    await bindPresence(workbook, presence, user, {
        onPresencesUpdate: (presences) => {
            renderPresences(presences);
        }
    });

    currentDesigner = designer;
    currentDoc = doc;
    currentConn = conn;

    window.parent.postMessage({
        type: MessageType.SPREAD_READY,
        payload: { userId: user.id }
    }, '*');
}

function destroySpread() {
    if (currentConn) {
        currentConn.close();
    }
    if (currentDoc) {
        currentDoc.destroy();
    }
    if (currentDesigner) {
        currentDesigner.destroy();
    }

    clearUserPresence();

    currentDesigner = null;
    currentDoc = null;
    currentConn = null;
}

window.addEventListener('message', (event) => {
    const message = event.data;
    console.log('Received message:', message);
    switch (message.type) {

        case MessageType.CREATE_SPREAD:
            createSpread((message as ICreateSpreadMessage).payload.user, (message as ICreateSpreadMessage).payload.roomId).catch(console.error);
            break;

        case MessageType.DESTROY_SPREAD:
            destroySpread();
            break;
    }
});

window.parent.postMessage({ type: MessageType.IFRAME_READY }, '*');
