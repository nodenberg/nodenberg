#!/usr/bin/env node

/**
 * LibreOffice初期化スクリプト
 *
 * LibreOfficeのheadless変換が利用可能かを確認するスモークテスト。
 * Dockerfileのビルド時、またはローカル診断で実行する。
 */

const { execFile } = require('child_process');
const { promisify } = require('util');
const fs = require('fs');
const path = require('path');
const os = require('os');
const { pathToFileURL } = require('url');

const execFileAsync = promisify(execFile);

async function initializeLibreOffice() {
  console.log('[LibreOffice Init] Starting LibreOffice conversion smoke test...');

  try {
    // LibreOfficeがインストールされているか確認
    const { stdout } = await execFileAsync('soffice', ['--version'], { timeout: 5000 });

    if (!stdout.includes('LibreOffice')) {
      throw new Error('LibreOffice was not detected');
    }

    console.log('[LibreOffice Init] LibreOffice detected:', stdout.trim());

    // ダミーのExcelファイルを作成（最小限のxlsxファイル）
    const workDir = path.join(os.tmpdir(), `libreoffice-init-${Date.now()}`);
    fs.mkdirSync(workDir, { recursive: true });

    try {
      const dummyXlsx = path.join(workDir, 'dummy.xlsx');
      const profileDir = path.join(workDir, 'profile');
      fs.mkdirSync(profileDir, { recursive: true });

      // 最小限の有効なxlsxファイルを作成
      // （実際のxlsxファイルの代わりに、シンプルなExcelJSで生成）
      const ExcelJS = require('exceljs');
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Sheet1');
      worksheet.getCell('A1').value = 'Init';
      await workbook.xlsx.writeFile(dummyXlsx);

      // LibreOfficeでPDFに変換（これで初期化される）
      console.log('[LibreOffice Init] Running initialization command...');

      const { stderr } = await execFileAsync('soffice', [
        '--headless',
        '--nologo',
        '--nodefault',
        '--nofirststartwizard',
        `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
        '--convert-to',
        'pdf',
        '--outdir',
        workDir,
        dummyXlsx,
      ], {
        timeout: 30000,
        maxBuffer: 10 * 1024 * 1024,
      });

      if (stderr && !stderr.includes('Warning: failed to launch javaldx')) {
        console.warn('[LibreOffice Init] stderr:', stderr);
      }

      console.log('[LibreOffice Init] Smoke conversion complete');

    } finally {
      // 一時ファイルを削除
      fs.rmSync(workDir, { recursive: true, force: true });
    }

  } catch (error) {
    console.error('[LibreOffice Init] Initialization failed:', error.message);
    throw error;
  }
}

// スクリプトとして直接実行された場合のみ実行
if (require.main === module) {
  initializeLibreOffice()
    .then(() => {
      console.log('[LibreOffice Init] Done');
      process.exit(0);
    })
    .catch((error) => {
      console.error('[LibreOffice Init] Fatal error:', error);
      process.exit(1);
    });
}

module.exports = { initializeLibreOffice };
