import OneDriveApi from './onedrive-api';
import FileApiDriverOneDrive from './file-api-driver-onedrive';
import shim from './shim';
import { GetOptionsTarget } from './file-api';
import { createTempDir } from './testing/test-utils';
import fsExtra from 'fs-extra';
import Setting from './models/Setting';

describe('onedrive-api', () => {
	test.each([200, 404])('only replaces the attachment after a successful OneDrive download (HTTP %s)', async status => {
		const fs = shim.fsDriver();
		const dir = await createTempDir();
		const path = `${dir}/attachment`;
		const previousAttachmentPath = `${path}.download`;
		const stagedPath = `${Setting.value('tempDir')}/onedrive/attachment.download`;
		const fetchBlob = jest.spyOn(shim, 'fetchBlob').mockImplementation(async (_url, options) => {
			expect(options.path).toBe(stagedPath);
			await fs.writeFile(options.path, status === 200 ? 'new attachment' : '{"error":"Not Found"}', 'utf8');
			return { ok: status === 200, status, text: async () => 'Not Found' };
		});
		try {
			const driver = new FileApiDriverOneDrive(new OneDriveApi('testID', 'secret', true));
			await fs.writeFile(path, 'old attachment', 'utf8');
			await fs.writeFile(previousAttachmentPath, 'attachment with previous extension', 'utf8');
			const response = await driver.get('/.resource/attachment', { target: GetOptionsTarget.File, path });
			if (status === 404) {
				expect(response).toBeNull();
			} else {
				expect(response.path).toBe(path);
			}
			expect(fetchBlob).toHaveBeenCalledTimes(1);
			expect(await fs.readFile(path, 'utf8')).toBe(status === 200 ? 'new attachment' : 'old attachment');
			expect(await fs.readFile(previousAttachmentPath, 'utf8')).toBe('attachment with previous extension');
			expect(await fs.exists(stagedPath)).toBe(false);
		} finally {
			fetchBlob.mockRestore();
			await fs.remove(dir);
		}
	});

	test('keeps the existing attachment when OneDrive file replacement fails', async () => {
		const fs = shim.fsDriver();
		const dir = await createTempDir();
		const path = `${dir}/attachment.txt`;
		const fetchBlob = jest.spyOn(shim, 'fetchBlob').mockImplementation(async (_url, options) => {
			await fs.writeFile(options.path, 'new attachment', 'utf8');
			return { ok: true, status: 200 };
		});
		const rename = jest.spyOn(fsExtra, 'rename').mockImplementationOnce(() => {
			throw new Error('Rename failed');
		});
		try {
			const driver = new FileApiDriverOneDrive(new OneDriveApi('testID', 'secret', true));
			await fs.writeFile(path, 'old attachment', 'utf8');
			await expect(driver.get('/.resource/attachment', { target: GetOptionsTarget.File, path })).rejects.toThrow('Rename failed');
			expect(await fs.readFile(path, 'utf8')).toBe('old attachment');
			expect((await fs.readDirStats(dir)).map(item => item.path)).toEqual(['attachment.txt']);
		} finally {
			rename.mockRestore();
			fetchBlob.mockRestore();
			await fs.remove(dir);
		}
	});

	test('uses the existing file download path on mobile', async () => {
		const path = 'attachment.txt';
		const isNode = jest.spyOn(shim, 'isNode').mockReturnValue(false);
		const fetchBlob = jest.spyOn(shim, 'fetchBlob').mockResolvedValue({ ok: true, status: 200, path });
		try {
			const driver = new FileApiDriverOneDrive(new OneDriveApi('testID', 'secret', true));
			const response = await driver.get('/.resource/attachment', { target: GetOptionsTarget.File, path });
			expect(response.path).toBe(path);
			expect(fetchBlob).toHaveBeenCalledWith(expect.any(String), expect.objectContaining({ path }));
		} finally {
			fetchBlob.mockRestore();
			isNode.mockRestore();
		}
	});

	test('large uploads send string header values', async () => {
		const fetchMock = jest.spyOn(shim, 'fetch')
			.mockResolvedValueOnce({ ok: true, json: async () => ({ uploadUrl: 'https://example.com/upload' }) } as Response)
			.mockResolvedValue({ ok: true } as Response);

		try {
			const api = new OneDriveApi('testID', 'secret', true);
			await api.uploadBigFile('https://example.com/createUploadSession', {
				body: Buffer.alloc(4 * 1024 * 1024 + 1),
				headers: { Authorization: 'testing' },
			});

			const chunkHeaders = fetchMock.mock.calls[1][1].headers;
			expect(chunkHeaders['Content-Length']).toBe(`${4 * 1024 * 1024 + 1}`);
			expect(Object.values(chunkHeaders).every(value => typeof value === 'string')).toBe(true);
		} finally {
			fetchMock.mockRestore();
		}
	});

	test.each([
		[{ Authorization: 'testing' }, { Authorization: '[[DELETED]]' }],
		[{ headers: { Authorization: 'testing' } }, { headers: { Authorization: '[[DELETED]]' } }],
		[
			{ foo: { Authorization: 'testing', bar: 'test' }, baz: 'test2', Authorization: 'testing' },
			{ foo: { Authorization: '[[DELETED]]', bar: 'test' }, baz: 'test2', Authorization: '[[DELETED]]' },
		],
		[
			{ a: { b: { c: { d: { e: { f: { g: 'Test' } } } }, Authorization: 'bearer someidhere' } } },
			{ a: { b: { c: { d: { e: { f: '[[depth-exceeded]]' } } }, Authorization: '[[DELETED]]' } } },
		],
	])('authorizationTokenRemoved should remove Authorization field', (object, expected) => {
		const api = new OneDriveApi('testID', 'secret', true);
		expect(api.authorizationTokenRemoved(object)).toMatchObject(expected);
	});
});
