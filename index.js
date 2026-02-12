#!/usr/bin/env node
/**
 * Импорт кратких описаний из Excel в таблицу products_description.
 * По умолчанию ожидается, что в Excel первый лист содержит два столбца:
 * - Артикул (сопоставляется с products_description.products_name при language_id = LANGUAGE_ID)
 * - Краткое описание (записывается в products_description.products_short_description при language_id = LANGUAGE_ID)
 *
 * Настройки можно задать через .env:
 *   host, user, password, database   - доступ к MySQL
 *   EXCEL_PATH                       - путь до файла (по умолчанию "МАТРИЦА США артикулы.xlsx")
 *   SHEET_NAME                       - имя листа (если не указано, берётся первый)
 *   SKU_HEADER                       - заголовок столбца с артикулом (по умолчанию "Артикул")
 *   DESC_HEADER                      - заголовок столбца с описанием (по умолчанию "Краткое описание")
 *   LANGUAGE_ID                      - id языка в products_description (по умолчанию 2)
 */

const path = require('path');
const fs = require('fs');
const xlsx = require('xlsx');
const mysql = require('mysql2/promise');
require('dotenv').config();

const EXCEL_PATH = process.argv[2] || process.env.EXCEL_PATH || 'МАТРИЦА США артикулы.xlsx';
const SHEET_NAME = process.env.SHEET_NAME;
const SKU_HEADER = process.env.SKU_HEADER || 'Артикул';
const DESC_HEADER = process.env.DESC_HEADER || 'Краткое описание';
const LANGUAGE_ID = Number(process.env.LANGUAGE_ID ?? 2);
const HTML_WRAP = process.env.HTML_WRAP !== '0'; // включено по умолчанию

function ensureFileExists(filePath) {
  if (!fs.existsSync(filePath)) {
    console.error(`Файл не найден: ${filePath}`);
    process.exit(1);
  }
}

function readExcel(filePath) {
  ensureFileExists(filePath);
  const workbook = xlsx.readFile(filePath);
  const sheetName = SHEET_NAME || workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) {
    console.error(`Лист "${sheetName}" не найден в файле ${filePath}`);
    process.exit(1);
  }
  const rows = xlsx.utils.sheet_to_json(sheet, { defval: '', raw: true });
  return rows;
}

function escapeHtml(str) {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function buildDescription(text) {
  const trimmed = text.trim();
  if (!HTML_WRAP) return trimmed;
  // Если уже HTML — не трогаем
  if (/<[a-z][\s\S]*>/i.test(trimmed)) return trimmed;

  const lines = trimmed
    .split(/\r?\n/)
    .map((l) => escapeHtml(l.trim()))
    .filter(Boolean);

  if (lines.length === 0) return '';

  const body = lines.join('<br />\n');
  return `<p>\n${body}\n</p>`;
}

async function getConnection() {
  const { host, user, password, database, port } = process.env;
  if (!host || !user || !database) {
    console.error('Проверьте переменные окружения host, user и database (password при необходимости).');
    process.exit(1);
  }
  return mysql.createConnection({
    host,
    user,
    password,
    database,
    port: port ? Number(port) : 3306,
    timezone: 'Z',
  });
}

async function findProductsByName(connection, name) {
  const [rows] = await connection.execute(
    `
      SELECT products_id, products_name
      FROM products_description
      WHERE language_id = ? AND products_name = ?
    `,
    [LANGUAGE_ID, name]
  );
  return rows;
}

async function updateShortDescription(connection, productId, text) {
  const [result] = await connection.execute(
    `UPDATE products_description SET products_short_description = ? WHERE products_id = ? AND language_id = ?`,
    [text, productId, LANGUAGE_ID]
  );
  return result.affectedRows;
}

async function main() {
  console.log(`Чтение Excel: ${EXCEL_PATH}`);
  const rows = readExcel(path.resolve(EXCEL_PATH));
  console.log(`Найдено строк: ${rows.length}`);

  const connection = await getConnection();

  let updated = 0;
  let notFound = 0;
  let skipped = 0;

  for (const row of rows) {
    const rawSku = row[SKU_HEADER];
    const rawDesc = row[DESC_HEADER];

    const sku = (rawSku ?? '').toString().trim();
    const shortDesc = buildDescription((rawDesc ?? '').toString());

    if (!sku) {
      skipped += 1;
      continue;
    }
    if (!shortDesc) {
      console.warn(`Пропущено: для артикула "${sku}" нет текста описания.`);
      skipped += 1;
      continue;
    }

    const products = await findProductsByName(connection, sku);
    if (products.length === 0) {
      console.warn(`Не найден product_name="${sku}" при language_id=${LANGUAGE_ID}`);
      notFound += 1;
      continue;
    }

    for (const product of products) {
      const affected = await updateShortDescription(connection, product.products_id, shortDesc);
      updated += affected;
      console.log(
        `Обновлено: product_id=${product.products_id}` +
          (product.products_name ? ` (${product.products_name})` : '') +
          ` ← ${sku}`
      );
    }
  }

  await connection.end();
  console.log('Готово.');
  console.log(`Обновлено записей: ${updated}`);
  console.log(`Не найдены артикула: ${notFound}`);
  console.log(`Пропущены из-за пустых данных: ${skipped}`);
}

main().catch((err) => {
  console.error('Ошибка:', err);
  process.exit(1);
});
