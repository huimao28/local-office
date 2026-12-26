import { describe, expect, it } from 'vitest';
import { createBlankDocx, createBlankPptx, createBlankXlsx } from '../src/engine/blankOoxml';
import { AvsFileType, extensionToAvsFormat, extensionToBinFormat } from '../src/engine/types';
import { MockSocket } from '../src/engine/mockSocket';
import { detectDocType } from '../src/services/fileSystem';

describe('blankOoxml ZIP generator', () => {
  it('generates valid ZIP headers and required OOXML entries for docx/xlsx/pptx', () => {
    const cases: Array<[string, ArrayBuffer, string]> = [
      ['docx', createBlankDocx(), 'word/document.xml'],
      ['xlsx', createBlankXlsx(), 'xl/workbook.xml'],
      ['pptx', createBlankPptx(), 'ppt/presentation.xml'],
    ];

    for (const [, buf, expectedPart] of cases) {
      const bytes = new Uint8Array(buf);
      // Local file header magic: PK\x03\x04
      expect(bytes[0]).toBe(0x50);
      expect(bytes[1]).toBe(0x4b);
      expect(bytes[2]).toBe(0x03);
      expect(bytes[3]).toBe(0x04);

      const text = new TextDecoder().decode(bytes);
      expect(text).toContain('[Content_Types].xml');
      expect(text).toContain('_rels/.rels');
      expect(text).toContain(expectedPart);
    }
  });
});

describe('AVS format & file type detection', () => {
  it('maps common Office extensions accurately', () => {
    expect(extensionToAvsFormat('docx')).toBe(AvsFileType.DOCX);
    expect(extensionToAvsFormat('xlsx')).toBe(AvsFileType.XLSX);
    expect(extensionToAvsFormat('pptx')).toBe(AvsFileType.PPTX);
    expect(extensionToAvsFormat('csv')).toBe(AvsFileType.CSV);
    expect(extensionToBinFormat('xlsx')).toBe(AvsFileType.XLSY_BIN);
    expect(extensionToBinFormat('pptx')).toBe(AvsFileType.PPTY_BIN);
    expect(extensionToBinFormat('docx')).toBe(AvsFileType.DOCY_BIN);

    expect(detectDocType('report.DOCX')).toEqual({ type: 'word', extension: 'docx' });
    expect(detectDocType('budget.xlsx')).toEqual({ type: 'excel', extension: 'xlsx' });
    expect(detectDocType('deck.pptx')).toEqual({ type: 'ppt', extension: 'pptx' });
    expect(detectDocType('contract.pdf')).toEqual({ type: 'pdf', extension: 'pdf' });
  });
});

describe('MockSocket in-memory bridge', () => {
  it('connects and routes bidirectional client/server messages', async () => {
    let connected = false;
    const receivedOnServer: unknown[] = [];
    const receivedOnClient: unknown[] = [];

    const socket = new MockSocket((s) => {
      s.server.on('message', (payload) => {
        receivedOnServer.push(payload);
        s.server.emit('message', { type: 'saveLock', saveLock: false });
      });
    });

    socket.on('connect', () => {
      connected = true;
    });
    socket.on('message', (payload) => {
      receivedOnClient.push(payload);
    });

    await Promise.resolve();
    expect(connected).toBe(true);

    socket.emit('message', { type: 'isSaveLock' });
    expect(receivedOnServer).toEqual([{ type: 'isSaveLock' }]);
    expect(receivedOnClient).toEqual([{ type: 'saveLock', saveLock: false }]);
  });
});
