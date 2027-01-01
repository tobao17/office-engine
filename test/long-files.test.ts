/**
 * Files of more lines, or more rows in a table, than a call takes arguments. A list spread into a call
 * (`push(...lines)`, `Math.max(...widths)`) is too much for the stack from some 60,000 on in a worker of Chromium, here
 * only near a million: what the calls are given is counted instead, and may not grow with the file.
 */
import { expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block } from '../src/core/docx/types'
import { OpcPackage } from '../src/core/opc'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { spliceIn } from '../src/core/splice'
import { opDelete, opInsert } from '../src/react/edit/input'
import { docxToMarkdown } from '../src/react/file/text'
import { bareDocx, para } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'
import { msgFile, utf8 } from './mail-builder'

const MANY = 2000
const lines = (line: (i: number) => string, by = '') => Array.from({ length: MANY }, (_, i) => line(i)).join(by)

/** the most arguments a call was given while `run` ran */
async function mostArguments(run: () => Promise<unknown>): Promise<number> {
  let most = 0
  const back: (() => void)[] = []
  const count = (on: object, names: string[]) => {
    for (const name of names) {
      const own = Object.getOwnPropertyDescriptor(on, name)!
      const value = function (this: unknown, ...a: unknown[]) {
        if (a.length > most) most = a.length
        return own.value.apply(this, a)
      }
      Object.defineProperty(on, name, { ...own, value })
      back.push(() => Object.defineProperty(on, name, own))
    }
  }
  count(Array.prototype, ['push', 'unshift', 'splice', 'concat'])
  count(Math, ['max', 'min'])
  try {
    await run()
  } finally {
    for (const b of back) b()
  }
  return most
}

const headers = 'From: a@example.org\r\nSubject: Log\r\nMIME-Version: 1.0\r\n'
const FILES: [what: string, name: string, bytes: () => Uint8Array][] = [
  ['a plain-text message', 'a.eml', () => utf8(`${headers}\r\n${lines((i) => `line ${i}`, '\r\n')}`)],
  ['an HTML message', 'a.eml', () => utf8(`${headers}Content-Type: text/html\r\n\r\n${lines((i) => `<p>line ${i}</p>`)}`)],
  ['a message attached to another', 'a.eml', () => utf8(`${headers}Content-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\n\r\nSee it\r\n--b\r\nContent-Type: message/rfc822\r\n\r\n${headers}\r\n${lines((i) => `line ${i}`, '\r\n')}\r\n--b--`)],
  ['an Outlook message', 'a.msg', () => msgFile({ subject: 'Log', fromSmtp: 'a@example.org', body: lines((i) => `line ${i}`, '\r\n') })],
  ['a table in a web page', 'a.html', () => utf8(`<p>x</p><table>${lines((i) => `<tr><td>line ${i}</td><td>b</td></tr>`)}</table>`)],
  ['a table in Markdown', 'a.md', () => utf8(`| a | b |\n| - | - |\n${lines((i) => `| line ${i} | b |\n`)}`)],
]

for (const [what, name, bytes] of FILES) {
  test(`${what} of many lines opens, and is written as Markdown, without a call given them all`, async () => {
    const file = new Blob([bytes() as Uint8Array<ArrayBuffer>])
    let text = ''
    const most = await mostArguments(async () => {
      const blocks: Block[] = []
      const engine = new Engine((event, data) => event === 'docx:blocks' && (data as Block[]).forEach((b) => blocks.push(b)))
      await engine.open(file, { name })
      await engine.call('docx.start', [])
      text = docxToMarkdown(blocks)
    })
    expect(Array.from(text.matchAll(/\bline \d+\b/g), (m) => m[0])).toEqual(Array.from({ length: MANY }, (_, i) => `line ${i}`))
    expect(most).toBeLessThan(MANY / 4)
  })
}

// (`docx:blocks` is an event of the API: who listens adds each part to a list, often with `push(...blocks)`)
test('the blocks of a document come in parts that a call takes as its arguments, however many one content control holds', async () => {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(`<w:sdt><w:sdtContent>${para('x').repeat(25_000)}</w:sdtContent></w:sdt>`))))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const parts: number[] = []
  await doc.stream({ onBlocks: (b) => parts.push(b.length), onMeta: () => {} })
  expect(parts.reduce((n, k) => n + k, 0)).toBe(25_000)
  expect(Math.max(...parts)).toBeLessThanOrEqual(10_000)
})

const all = (n: number) => Array.from({ length: n }, (_, i) => `line ${i}`)
const LONG: [what: string, name: string, file: () => Blob | Promise<Blob>][] = [
  ['a text file', 'a.txt', () => new Blob([lines((i) => `line ${i}`, '\n')])],
  ['a document', 'a.docx', () => bareDocx(lines((i) => para(`line ${i}`)))],
  ['a content control', 'a.docx', () => bareDocx(`<w:sdt><w:sdtContent>${lines((i) => para(`line ${i}`))}</w:sdtContent></w:sdt>`)],
]
for (const [what, name, file] of LONG) {
  test(`${what} of many lines selected whole: bold, deleted, back with Undo and saved, without a call given them all`, async () => {
    const d = await load(await file(), name)
    const whole = () => (d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: String(MANY - 1), o: `line ${MANY - 1}`.length } })
    d.ed.input.sel = () => d.ed.input.lastSel
    const most = await mostArguments(async () => {
      whole()
      d.ed.toggle('b')
      await d.save()
      opDelete(d.ed, whole())
      await d.settle()
      expect(d.blocks.map(textOf)).toEqual([''])
      d.ed.undo()
      await d.save()
    })
    expect(d.blocks.map(textOf)).toEqual(all(MANY))
    expect(most).toBeLessThan(MANY / 4)
    const saved = await load(await d.save(), name)
    expect(saved.blocks.map(textOf)).toEqual(all(MANY))
    for (const x of [d, saved]) x.close()
  })
}

test('a table of many cells is typed in, gets a row and is saved, without a call given them all', async () => {
  const cell = (t: string) => `<w:tc>${para(t)}</w:tc>`
  const rows = Array.from({ length: MANY / 2 }, (_, i) => `<w:tr>${cell(`line ${i}`)}${cell('b')}</w:tr>`).join('')
  const d = await load(await bareDocx(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="700"/><w:gridCol w:w="700"/></w:tblGrid>${rows}</w:tbl>${para('end')}`))
  d.ed.input.sel = () => d.ed.input.lastSel
  const most = await mostArguments(async () => {
    opInsert(d.ed, (d.ed.input.lastSel = caret('0.1.0.0')), 'X')
    d.ed.tableOp('rowBelow')
    await d.save()
  })
  const table = d.blocks[0] as Block & { t: 'tbl' }
  expect(table.rows.map((r) => textOf(r.cells[0].blocks[0]))).toEqual(['line 0', 'Xline 1', '', ...all(MANY / 2).slice(2)])
  expect(most).toBeLessThan(MANY / 4)
  d.close()
})

test('a splice of few items and of many gives the same list and the same items taken out', () => {
  for (const length of [0, 3, 99, 100, 5000])
    for (const [at, count] of [[0, 0], [0, 4], [4, 2], [4, 99], [10, 0]]) {
      const items = Array.from({ length }, (_, i) => -i)
      const [a, b] = [Array.from({ length: 10 }, (_, i) => i), Array.from({ length: 10 }, (_, i) => i)]
      expect(spliceIn(a, at, count, items)).toEqual(b.splice(at, count, ...items))
      expect(a).toEqual(b)
    }
})
