import { afterEach, beforeEach, describe, expect, it } from 'bun:test'
import { existsSync, mkdirSync, readdirSync, rmdirSync, unlinkSync, writeFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { csvToContent, spreadsheet } from '../src/index'

const testDir = resolve(__dirname, 'test-csv-1171')

async function parse(csv: string) {
  const path = resolve(testDir, 'input.csv')
  writeFileSync(path, csv)
  return csvToContent(path)
}

describe('CSV negative numbers and quoted fields (#1171)', () => {
  beforeEach(() => {
    mkdirSync(testDir, { recursive: true })
  })

  afterEach(() => {
    if (existsSync(testDir)) {
      readdirSync(testDir).forEach((file) => {
        unlinkSync(resolve(testDir, file))
      })
      rmdirSync(testDir)
    }
  })

  it('writes finite negative numbers without a tab prefix', () => {
    const csv = spreadsheet({
      headings: ['Name', 'Delta'],
      data: [['Alice', -5], ['Bob', -0.5]],
    }).csv().getContent() as string

    expect(csv).toBe('Name,Delta\nAlice,-5\nBob,-0.5')
  })

  it('still prefixes strings that start with a formula character', () => {
    const csv = spreadsheet({
      headings: ['A'],
      data: [['-1'], ['+1'], ['=1+1'], ['@SUM(A1)']],
    }).csv().getContent() as string

    expect(csv).toBe('A\n"\t-1"\n"\t+1"\n"\t=1+1"\n"\t@SUM(A1)"')
  })

  it('keeps quoted commas inside one field when reading', async () => {
    const content = await parse('Name,City\n"Smith, John",Paris\n')

    expect(content.headings).toEqual(['Name', 'City'])
    expect(content.data).toEqual([['Smith, John', 'Paris'], ['']])
  })

  it('keeps quoted line breaks inside one field when reading', async () => {
    const content = await parse('Name,Note\nAlice,"multi\nline"\nBob,"crlf\r\nline"')

    expect(content.data).toEqual([['Alice', 'multi\nline'], ['Bob', 'crlf\r\nline']])
  })

  it('unescapes doubled quotes inside quoted fields', async () => {
    const content = await parse('A\n"say ""hi"", please"')

    expect(content.data).toEqual([['say "hi", please']])
  })

  it('round-trips CSV written by spreadsheet()', async () => {
    const csv = spreadsheet({
      headings: ['Name', 'Delta'],
      data: [
        ['Alice', -5],
        ['Smith, John', 'multi\nline'],
      ],
    }).csv().getContent() as string

    expect(csv).toBe('Name,Delta\nAlice,-5\n"Smith, John","multi\nline"')

    const path = resolve(testDir, 'roundtrip.csv')
    writeFileSync(path, csv)
    const content = await csvToContent(path)

    expect(content.headings).toEqual(['Name', 'Delta'])
    expect(content.data).toEqual([['Alice', -5], ['Smith, John', 'multi\nline']])
  })
})
