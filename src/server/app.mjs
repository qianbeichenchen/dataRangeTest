import express from 'express';
import http from 'http';
import { Server } from '@grapecity-software/js-collaboration';
import * as OT from '@grapecity-software/js-collaboration-ot';
import { type } from '@grapecity-software/spread-sheets-collaboration';
import { presenceFeature } from '@grapecity-software/js-collaboration-presence';

import sqlite3 from 'sqlite3';
import { SqliteDb } from '@grapecity-software/js-collaboration-ot-sqlite';

OT.TypesManager.register(type);

const app = express();
const httpServer = http.createServer(app);
const server = new Server({ httpServer });
const port = 8081;

// add licenseKey
// server.licenseKey = '';
// server.serverLicenseKey = '';

app.use(express.static('public'));

const db = new sqlite3.Database("./docs.db");
// 全新克隆时创建必要表；已有房间数据保持原样。
await new Promise((resolve, reject) => db.exec(`
    CREATE TABLE IF NOT EXISTS documents (
        id TEXT PRIMARY KEY, type TEXT NOT NULL,
        version INTEGER NOT NULL, snapshot_version INTEGER NOT NULL
    );
    CREATE TABLE IF NOT EXISTS operations (
        doc_id TEXT NOT NULL, version INTEGER NOT NULL, operation TEXT NOT NULL,
        PRIMARY KEY (doc_id, version),
        FOREIGN KEY (doc_id) REFERENCES documents (id) ON DELETE CASCADE
    );
    CREATE TABLE IF NOT EXISTS snapshot_fragments (
        doc_id TEXT NOT NULL, fragment_id TEXT NOT NULL, data TEXT NOT NULL,
        PRIMARY KEY (doc_id, fragment_id),
        FOREIGN KEY (doc_id) REFERENCES documents (id) ON DELETE CASCADE
    );
`, error => error ? reject(error) : resolve()));
const documentServices = new OT.DocumentServices({ db: new SqliteDb(db) });

server.useFeature(OT.documentFeature(documentServices));
server.useFeature(presenceFeature());

httpServer.listen(port, () => {
    console.log(`Server listening on port ${port}`);
    console.log(`http://127.0.0.1:${port}/index.html`);
});
