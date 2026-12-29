// Runs claims.mjs inside workerd (Cloudflare Workers), without nodejs_compat. GET / answers with the results.
import * as lib from '../../dist/index.mjs';
import { run } from './claims.mjs';
import xls from '../../test/fixtures/excel-made.xls';
import ods from '../../test/fixtures/excel-made.ods';
import xlsx from '../../test/fixtures/excel-made.xlsx';
import png from '../../test/fixtures/red-40x20.png';
import jpg from '../../test/fixtures/blue-30x60.jpg';
import gif from '../../test/fixtures/12x7.gif';
import encrypted from '../../test/fixtures/encrypted.xlsx';
import xlsb from '../../test/fixtures/excel-made-dense.xlsb';
import xlsbTwin from '../../test/fixtures/excel-made-dense.xlsx';

export default {
  async fetch() {
    const fx = Object.fromEntries(Object.entries({ xls, ods, xlsx, png, jpg, gif, encrypted, xlsb, xlsbTwin }).map(([k, v]) => [k, new Uint8Array(v)]));
    return Response.json(await run(lib, fx));
  },
};
