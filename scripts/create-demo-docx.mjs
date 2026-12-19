import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from '../server/node_modules/jszip/lib/index.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const demoDir = path.resolve(__dirname, '..', 'demo');
const outPath = path.join(demoDir, 'WordViewer_功能演示.docx');

await fs.mkdir(demoDir, { recursive: true });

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
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:eastAsia="Microsoft YaHei" w:hAnsi="Calibri"/>
      <w:sz w:val="22"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1D4ED8"/><w:sz w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:pPr><w:spacing w:before="180" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1E293B"/><w:sz w:val="26"/></w:rPr>
  </w:style>
</w:styles>`
);

zip.file(
  'word/comments.xml',
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="审稿人" w:date="2026-12-19T09:00:00Z">
    <w:p><w:r><w:t>这里可以在左侧“审阅”面板中查看批注，并一键发给 AI 协助修改。</w:t></w:r></w:p>
  </w:comment>
</w:comments>`
);

zip.file(
  'docProps/core.xml',
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>Word Viewer for Antigravity 功能演示</dc:title>
  <dc:creator>Word Viewer Plugin</dc:creator>
</cp:coreProperties>`
);

zip.file(
  'docProps/app.xml',
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Pages>1</Pages>
</Properties>`
);

zip.file(
  'word/document.xml',
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Word Viewer for Antigravity 功能演示</w:t></w:r></w:p>
    <w:p><w:r><w:t>恭喜！如果你能在 Antigravity 右侧边栏看到这份排版清晰的 Word 文档，说明点击胶囊直达右侧预览已经完全跑通。</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1. 核心特性一览</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="8600" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="CBD5E1"/>
          <w:left w:val="single" w:sz="6" w:color="CBD5E1"/>
          <w:bottom w:val="single" w:sz="6" w:color="CBD5E1"/>
          <w:right w:val="single" w:sz="6" w:color="CBD5E1"/>
          <w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/>
          <w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>功能模块</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>说明</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>高保真分页 / 流式视图</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>顶部可一键切换 Word 真实纸张排版与窄栏流式阅读模式，两种模式均完整支持科研公式。</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>编辑实时热刷新</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>当 AI 或外部 Word/WPS 保存该文件后，右侧自动无感刷新。</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>划词联动 AI</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>在右侧选中任意文字，即可附加给 AI 或直接让 AI 解读/润色。</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>2. 学术公式渲染演示（OMML → MathML）</w:t></w:r></w:p>
    <w:p><w:r><w:t>下面演示上下分式、求和上下限、同时上下标与顶标（如预测值</w:t></w:r><m:oMath><m:sSub><m:e><m:acc><m:accPr><m:chr m:val="&#x0302;"/></m:accPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:acc></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub></m:oMath><w:r><w:t>）：</w:t></w:r></w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <m:oMath>
        <m:r><m:t>G</m:t></m:r><m:r><m:t>=</m:t></m:r>
        <m:f>
          <m:num>
            <m:nary>
              <m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>
              <m:sub><m:r><m:t>k=1</m:t></m:r></m:sub>
              <m:sup><m:r><m:t>N</m:t></m:r></m:sup>
              <m:e>
                <m:sSub><m:e><m:r><m:t>u</m:t></m:r></m:e><m:sub><m:r><m:t>k</m:t></m:r></m:sub></m:sSub>
                <m:d>
                  <m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr>
                  <m:e>
                    <m:sSub><m:e><m:r><m:t>a</m:t></m:r></m:e><m:sub><m:r><m:t>k</m:t></m:r></m:sub></m:sSub>
                    <m:r><m:t>+</m:t></m:r>
                    <m:sSub><m:e><m:r><m:t>b</m:t></m:r></m:e><m:sub><m:r><m:t>k</m:t></m:r></m:sub></m:sSub>
                    <m:sSubSup>
                      <m:e><m:r><m:t>M</m:t></m:r></m:e>
                      <m:sub><m:r><m:t>k</m:t></m:r></m:sub>
                      <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
                    </m:sSubSup>
                  </m:e>
                </m:d>
              </m:e>
            </m:nary>
          </m:num>
          <m:den>
            <m:nary>
              <m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/><m:supHide m:val="1"/></m:naryPr>
              <m:sub><m:r><m:t>k</m:t></m:r></m:sub>
              <m:sup/>
              <m:e><m:sSub><m:e><m:r><m:t>u</m:t></m:r></m:e><m:sub><m:r><m:t>k</m:t></m:r></m:sub></m:sSub></m:e>
            </m:nary>
          </m:den>
        </m:f>
      </m:oMath>
      <w:r><w:t xml:space="preserve">      (1)</w:t></w:r>
    </w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>3. 修订与批注展示</w:t></w:r></w:p>
    <w:p>
      <w:r><w:t>本段包含一条修订示例：</w:t></w:r>
      <w:ins w:id="2" w:author="作者" w:date="2026-12-19T09:05:00Z"><w:r><w:t>新增了完整 OMML 数学公式渲染与流式视图公式支持。</w:t></w:r></w:ins>
      <w:del w:id="3" w:author="作者" w:date="2026-12-19T09:06:00Z"><w:r><w:delText>旧版流式视图不显示公式。</w:delText></w:r></w:del>
    </w:p>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>`
);

const buf = await zip.generateAsync({ type: 'nodebuffer' });
await fs.writeFile(outPath, buf);
console.log(`Created demo docx: ${outPath}`);
