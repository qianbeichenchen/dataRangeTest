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
const documentServices = new OT.DocumentServices({ db: new SqliteDb(db) });

server.useFeature(OT.documentFeature(documentServices));
server.useFeature(presenceFeature());

httpServer.listen(port, () => {
    console.log(`Server listening on port ${port}`);
    console.log(`http://127.0.0.1:${port}/index.html`);
});
