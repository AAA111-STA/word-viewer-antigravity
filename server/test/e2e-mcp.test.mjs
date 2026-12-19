import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import JSZip from '../node_modules/jszip/lib/index.js';
import { Client } from '../node_modules/@modelcontextprotocol/sdk/dist/esm/client/index.js';
import { StdioClientTransport } from '../node_modules/@modelcontextprotocol/sdk/dist/esm/client/stdio.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..', '..');
const serverBundle = path.join(rootDir, 'plugin', 'dist', 'server.mjs');

async function createSampleDocx(filePath, extraParagraph = '') {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`
  );

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
</Relationships>`
  );

  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="2">
    <w:name w:val="heading 2"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
  </w:style>
</w:styles>`
  );

  zip.file(
    'word/comments.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="Reviewer" w:date="2026-12-19T08:00:00Z">
    <w:p><w:r><w:t>请补充实验数据的误差分析。</w:t></w:r></w:p>
  </w:comment>
</w:comments>`
  );

  zip.file(
    'docProps/core.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>科研实验报告</dc:title>
  <dc:creator>Antigravity Tester</dc:creator>
</cp:coreProperties>`
  );

  zip.file(
    'docProps/app.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Pages>2</Pages>
</Properties>`
  );

  const extraXml = extraParagraph
    ? `<w:p><w:r><w:t>${extraParagraph}</w:t></w:r></w:p>`
    : '';

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>第一章 引言</w:t></w:r></w:p>
    <w:p><w:r><w:t>这是一份用于测试 Word Viewer 插件的样例文档。</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="2"/></w:pPr><w:r><w:t>1.1 研究背景与方法</w:t></w:r></w:p>
    <w:p>
      <w:r><w:t>本文提出了</w:t></w:r>
      <w:ins w:id="10" w:author="Alice" w:date="2026-12-19T08:10:00Z"><w:r><w:t>全新的实时预览方案</w:t></w:r></w:ins>
      <w:del w:id="11" w:author="Alice" w:date="2026-12-19T08:11:00Z"><w:r><w:delText>旧方案</w:delText></w:r></w:del>
    </w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>指标</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    ${extraXml}
  </w:body>
</w:document>`
  );

  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  await fs.writeFile(filePath, buf);
  return buf;
}

test('Word Viewer bundled MCP server E2E protocol, UI resource, chunking, browsing, and live-change detection', async () => {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-viewer-test-'));
  const dataDir = path.join(tmpDir, 'data');
  const samplePath = path.join(tmpDir, 'sample-report.docx');
  const originalBuffer = await createSampleDocx(samplePath);

  const transport = new StdioClientTransport({
    command: 'node',
    args: [serverBundle, `--data-dir=${dataDir}`],
  });

  const client = new Client(
    { name: 'word-viewer-e2e-test', version: '1.0.0' },
    { capabilities: {} }
  );

  try {
    await client.connect(transport);

    // 1. Verify UI resource registration and HTML payload
    const resources = await client.listResources();
    const uiRes = resources.resources.find((r) => r.uri === 'ui://word-viewer/app.html');
    assert.ok(uiRes, 'ui://word-viewer/app.html resource should be listed');
    assert.equal(uiRes.mimeType, 'text/html;profile=mcp-app');

    const readRes = await client.readResource({ uri: 'ui://word-viewer/app.html' });
    assert.equal(readRes.contents.length, 1);
    const htmlContent = readRes.contents[0];
    assert.equal(htmlContent.mimeType, 'text/html;profile=mcp-app');
    assert.ok('text' in htmlContent && htmlContent.text.includes('<!doctype html>'));
    assert.ok(Buffer.byteLength(htmlContent.text, 'utf-8') < 10 * 1024 * 1024);

    // 2. Verify tools & Antigravity entrypoints metadata
    const tools = await client.listTools();
    const openTool = tools.tools.find((t) => t.name === 'open_word_document');
    assert.ok(openTool, 'open_word_document tool must exist');
    assert.equal(openTool._meta?.ui?.resourceUri, 'ui://word-viewer/app.html');
    assert.ok(
      Array.isArray(openTool._meta?.['com.google.antigravity/ui']?.entrypoints),
      'aux_pane and global entrypoints must be declared'
    );

    const appOpenTool = tools.tools.find((t) => t.name === 'app_open_file');
    assert.deepEqual(appOpenTool?._meta?.ui?.visibility, ['app']);

    // 3. Verify empty-input home entrypoint call
    const homeRes = await client.callTool({ name: 'open_word_document', arguments: {} });
    assert.equal(homeRes.structuredContent?.mode, 'home');

    // 4. Verify opening sample .docx parses outline, comments, revisions, stats
    const docRes = await client.callTool({
      name: 'open_word_document',
      arguments: { filePath: samplePath },
    });
    assert.equal(docRes.structuredContent?.mode, 'document');
    const doc = docRes.structuredContent?.document;
    assert.equal(doc.fileName, 'sample-report.docx');
    assert.equal(doc.properties.title, '科研实验报告');
    assert.equal(doc.outline.length, 2);
    assert.equal(doc.outline[0].level, 1);
    assert.equal(doc.outline[0].text, '第一章 引言');
    assert.equal(doc.outline[1].level, 2);
    assert.equal(doc.outline[1].text, '1.1 研究背景与方法');
    assert.equal(doc.comments.length, 1);
    assert.equal(doc.revisions.length, 2);
    assert.equal(doc.stats.tables, 1);

    // 5. Verify chunked binary reading reconstructs exact original bytes
    const chunks = [];
    let offset = 0;
    while (true) {
      const chunkRes = await client.callTool({
        name: 'app_read_docx_chunk',
        arguments: { filePath: samplePath, offset, chunkSize: 16384 },
      });
      const sc = chunkRes.structuredContent;
      assert.equal(sc.ok, true);
      if (sc.chunkBase64) {
        chunks.push(Buffer.from(sc.chunkBase64, 'base64'));
      }
      offset += sc.bytesRead;
      if (sc.done) break;
    }
    const reconstructed = Buffer.concat(chunks);
    assert.equal(Buffer.compare(reconstructed, originalBuffer), 0);

    // 6. Verify live-change detection picks up edits on disk
    const statusBefore = await client.callTool({
      name: 'app_check_file_status',
      arguments: { filePath: samplePath, lastFingerprint: doc.fingerprint },
    });
    assert.equal(statusBefore.structuredContent?.changed, false);

    await createSampleDocx(samplePath, '这是外部编辑器刚刚保存的新段落。');
    const statusAfter = await client.callTool({
      name: 'app_check_file_status',
      arguments: { filePath: samplePath, lastFingerprint: doc.fingerprint },
    });
    assert.equal(statusAfter.structuredContent?.changed, true);

    // 7. Verify directory browsing lists our .docx
    const browseRes = await client.callTool({
      name: 'app_browse_directory',
      arguments: { dirPath: tmpDir },
    });
    assert.equal(browseRes.structuredContent?.ok, true);
    assert.ok(
      browseRes.structuredContent?.entries.some(
        (e) => e.isDocx && e.name === 'sample-report.docx'
      )
    );

    // 8. Verify Markdown + LaTeX math -> native OMML .docx generation
    const generatedDocxPath = path.join(tmpDir, 'generated-paper.docx');
    const mdToDocxRes = await client.callTool({
      name: 'export_markdown_to_docx',
      arguments: {
        title: '公式与三线表测试',
        preset: 'academic',
        outputPath: generatedDocxPath,
        markdown: [
          '# 1. 模型定义',
          '',
          '预测值 $\\hat{y}_i$ 的均方根误差为：',
          '',
          '$$',
          '\\mathrm{RMSE} = \\sqrt{\\frac{1}{N} \\sum_{i=1}^{N} (\\hat{y}_i - y_i)^2} \\tag{1}',
          '$$',
          '',
          '| 方法 | RMSE |',
          '| --- | --- |',
          '| 基线 | 0.18 |',
          '| 融合 | 0.10 |',
        ].join('\n'),
      },
    });
    assert.equal(mdToDocxRes.structuredContent?.mode, 'document');
    const genZip = await JSZip.loadAsync(await fs.readFile(generatedDocxPath));
    const genXml = await genZip.file('word/document.xml').async('string');
    assert.ok(genXml.includes('<m:oMath>'), 'Generated .docx should contain native OMML <m:oMath>');
    assert.ok(genXml.includes('<m:rad>'), 'Generated .docx should contain OMML <m:rad> for \\sqrt');
    assert.ok(genXml.includes('<m:f>'), 'Generated .docx should contain OMML <m:f> for \\frac');
    assert.ok(genXml.includes('<m:nary>'), 'Generated .docx should contain OMML <m:nary> for \\sum');
    assert.ok(genXml.includes('<w:insideH w:val="none"/>'), 'Academic preset should use true three-line table');

    // 9. Verify exporting existing .docx -> Markdown preserves math & table
    const exportedMdPath = path.join(tmpDir, 'exported.md');
    const exportMdRes = await client.callTool({
      name: 'export_word_as',
      arguments: {
        filePath: generatedDocxPath,
        format: 'md',
        outputPath: exportedMdPath,
      },
    });
    assert.equal(exportMdRes.structuredContent?.ok, true);
    const exportedMd = await fs.readFile(exportedMdPath, 'utf-8');
    assert.ok(exportedMd.includes('# 1. 模型定义'), 'Exported Markdown should keep headings');
    assert.ok(exportedMd.includes('\\frac{1}{N}'), 'Exported Markdown should convert OMML back to LaTeX');
    assert.ok(
      /\|\s*\*{0,2}方法\*{0,2}\s*\|\s*\*{0,2}RMSE\*{0,2}\s*\|/.test(exportedMd),
      `Exported Markdown should keep GFM tables, got:\n${exportedMd}`
    );

    // 10. Verify exporting review report (.md and .docx)
    const reviewMdPath = path.join(tmpDir, 'review-report.md');
    const reviewDocxPath = path.join(tmpDir, 'review-report.docx');
    const revMdRes = await client.callTool({
      name: 'export_word_review_report',
      arguments: { filePath: samplePath, format: 'md', outputPath: reviewMdPath },
    });
    assert.equal(revMdRes.structuredContent?.ok, true);
    const revMd = await fs.readFile(reviewMdPath, 'utf-8');
    assert.ok(revMd.includes('请补充实验数据的误差分析'), 'Review report should include comments');
    assert.ok(revMd.includes('全新的实时预览方案'), 'Review report should include tracked insertions');

    const revDocxRes = await client.callTool({
      name: 'export_word_review_report',
      arguments: { filePath: samplePath, format: 'docx', outputPath: reviewDocxPath },
    });
    assert.equal(revDocxRes.structuredContent?.ok, true);
    const revDocxStat = await fs.stat(reviewDocxPath);
    assert.ok(revDocxStat.size > 1000, 'Review report .docx should be non-empty');
  } finally {
    await client.close();
    await fs.rm(tmpDir, { recursive: true, force: true });
  }
});
