import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { createServer } from 'node:net';

const testApiKey = 'status-test-api-key';

async function reservePort(): Promise<number> {
  return new Promise((resolve, reject) => {
    const server = createServer();
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => {
      const address = server.address();
      if (!address || typeof address === 'string') {
        server.close();
        reject(new Error('Failed to reserve an integration-test port'));
        return;
      }
      server.close((error) => error ? reject(error) : resolve(address.port));
    });
  });
}

async function waitForHealth(url: string): Promise<void> {
  const deadline = Date.now() + 10_000;
  while (Date.now() < deadline) {
    try {
      const response = await fetch(url);
      if (response.ok) return;
    } catch {
      // The child server may still be starting.
    }
    await new Promise((resolve) => setTimeout(resolve, 50));
  }
  throw new Error('Timed out waiting for the test server');
}

async function verifyStatusAuthentication(): Promise<void> {
  const port = await reservePort();
  const baseUrl = `http://127.0.0.1:${port}`;
  const child = spawn(process.execPath, [require.resolve('tsx/cli'), 'src/server.ts'], {
    env: {
      ...process.env,
      API_KEY: testApiKey,
      CORS_ALLOWED_ORIGINS: 'https://trusted.example',
      PORT: String(port),
      API_MAX_CONCURRENCY: '2',
      API_MAX_QUEUE: '4',
      API_MAX_REQUEST_MB: '1',
      PDF_MAX_CONCURRENCY: '1',
      PDF_MAX_QUEUE: '2',
      PDF_MAX_REQUEST_MB: '1',
      PDF_MAX_TIMEOUT_MS: '60000',
    },
    stdio: 'ignore',
  });

  try {
    await waitForHealth(`${baseUrl}/health`);

    const healthResponse = await fetch(`${baseUrl}/health`);
    assert.equal(healthResponse.status, 200);
    const health = await healthResponse.json() as Record<string, unknown>;
    assert.deepEqual(Object.keys(health), ['status', 'timestamp', 'service', 'version']);
    assert.equal(health.status, 'ok');

    assert.equal((await fetch(`${baseUrl}/status`)).status, 401);
    assert.equal((await fetch(`${baseUrl}/status`, {
      headers: { 'X-API-Key': 'wrong-key' },
    })).status, 401);

    const statusResponse = await fetch(`${baseUrl}/status`, {
      headers: {
        'X-API-Key': testApiKey,
        Origin: 'https://trusted.example',
      },
    });
    assert.equal(statusResponse.status, 200);
    assert.equal(statusResponse.headers.get('access-control-allow-origin'), 'https://trusted.example');
    const status = await statusResponse.json() as Record<string, unknown>;
    assert.ok(status.apiRequests);
    assert.ok(status.pdfRequests);
    assert.ok(status.pdfConversion);

    const untrustedOriginResponse = await fetch(`${baseUrl}/status`, {
      headers: {
        'X-API-Key': testApiKey,
        Origin: 'https://untrusted.example',
      },
    });
    assert.equal(untrustedOriginResponse.status, 200);
    assert.equal(untrustedOriginResponse.headers.get('access-control-allow-origin'), null);

    const oversizedResponse = await fetch(`${baseUrl}/template/info`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-API-Key': testApiKey,
      },
      body: JSON.stringify({ templateBase64: 'A'.repeat(1024 * 1024) }),
    });
    assert.equal(oversizedResponse.status, 413);

    const timeoutResponse = await fetch(`${baseUrl}/generate/pdf`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-API-Key': testApiKey,
      },
      body: JSON.stringify({
        templateBase64: 'AA==',
        data: {},
        options: { timeout: 60_001 },
      }),
    });
    assert.equal(timeoutResponse.status, 400);

    const unknownPostResponse = await fetch(`${baseUrl}/unknown`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-API-Key': testApiKey,
      },
      body: '{}',
    });
    assert.equal(unknownPostResponse.status, 404);

    const finalStatusResponse = await fetch(`${baseUrl}/status`, {
      headers: { 'X-API-Key': testApiKey },
    });
    const finalStatus = await finalStatusResponse.json() as {
      apiRequests: { active: number; queued: number };
      pdfRequests: { active: number; queued: number };
    };
    assert.deepEqual(
      { api: finalStatus.apiRequests, pdf: finalStatus.pdfRequests },
      {
        api: { active: 0, queued: 0, maxConcurrent: 2, maxQueue: 4 },
        pdf: { active: 0, queued: 0, maxConcurrent: 1, maxQueue: 2 },
      }
    );
  } finally {
    child.kill('SIGTERM');
    await new Promise<void>((resolve) => {
      child.once('exit', () => resolve());
      setTimeout(() => {
        child.kill('SIGKILL');
        resolve();
      }, 12_000).unref();
    });
  }
}


async function verifyResourceLimitClassification(): Promise<void> {
  const port = await reservePort();
  const baseUrl = `http://127.0.0.1:${port}`;
  const child = spawn(process.execPath, [require.resolve('tsx/cli'), 'src/server.ts'], {
    env: {
      ...process.env,
      API_KEY: testApiKey,
      PORT: String(port),
      API_MAX_RSS_MB: '64',
    },
    stdio: 'ignore',
  });

  try {
    await waitForHealth(`${baseUrl}/health`);

    const response = await fetch(`${baseUrl}/template/info`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-API-Key': testApiKey,
      },
      body: JSON.stringify({ templateBase64: 'AA==' }),
    });
    assert.equal(response.status, 503);
    const body = await response.json() as Record<string, unknown>;
    assert.equal(body.error, 'Resource limit exceeded');
    assert.equal(body.code, 'RESOURCE_LIMIT_EXCEEDED');
    assert.equal(body.message, 'Server resource limits rejected the request. Retry later or contact the server administrator.');
    assert.equal(Object.hasOwn(body, 'details'), false);
  } finally {
    child.kill('SIGTERM');
    await new Promise<void>((resolve) => {
      child.once('exit', () => resolve());
      setTimeout(() => {
        child.kill('SIGKILL');
        resolve();
      }, 12_000).unref();
    });
  }
}

verifyStatusAuthentication()
  .then(verifyResourceLimitClassification)
  .then(() => console.log('status authentication verification passed'))
  .catch((error: unknown) => {
    console.error(error);
    process.exitCode = 1;
  });
