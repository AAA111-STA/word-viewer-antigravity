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
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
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
    <w:pPr><w:spacing w:line="340" w:lineRule="auto" w:after="100"/></w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Times New Roman" w:eastAsia="Microsoft YaHei" w:hAnsi="Times New Roman"/>
      <w:color w:val="1E293B"/>
      <w:sz w:val="21"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:spacing w:before="120" w:after="160"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="0F172A"/><w:sz w:val="34"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:pPr><w:spacing w:before="240" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1D4ED8"/><w:sz w:val="26"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:pPr><w:spacing w:before="160" w:after="60"/><w:outlineLvl w:val="2"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="334155"/><w:sz w:val="23"/></w:rPr>
  </w:style>
</w:styles>`
);

zip.file(
  'word/comments.xml',
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="审稿人 A" w:date="2026-12-19T09:00:00Z">
    <w:p><w:r><w:t>建议在表 1 中补充加权融合方案与基线模型在置信区间上的对比说明。</w:t></w:r></w:p>
  </w:comment>
  <w:comment w:id="2" w:author="合作者 B" w:date="2026-12-19T09:15:00Z">
    <w:p><w:r><w:t>公式 (1) 与公式 (2) 的符号命名已统一，可以直接点击右侧“发给 AI 处理”协助润色讨论段。</w:t></w:r></w:p>
  </w:comment>
</w:comments>`
);

zip.file(
  'docProps/core.xml',
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>多源观测加权融合与稳健性评估（示例文档）</dc:title>
  <dc:creator>Word Viewer Demo</dc:creator>
</cp:coreProperties>`
);

zip.file(
  'docProps/app.xml',
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Pages>2</Pages>
</Properties>`
);

zip.file(
  'word/document.xml',
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>多源观测加权融合与稳健性评估（Word Viewer 演示文档）</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="180"/></w:pPr><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="19"/></w:rPr><w:t>Word Viewer for Antigravity · 高保真排版 / OMML 数学公式 / 批注修订 / 实时预览演示</w:t></w:r></w:p>

    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1. 摘要与核心能力</w:t></w:r></w:p>
    <w:p><w:r><w:t>本文档为公开演示样例，展示 Word Viewer 插件在 Antigravity 侧边栏中对科研论文与技术报告的完整排版还原能力。用户可以在不离开 Antigravity 的情况下，直接核对章节层级、三线表、Word 原生 OMML 数学公式、批注与修订记录，并支持划选任意正文段落一键添加到聊天对话框进行解读或润色。</w:t></w:r></w:p>

    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>2. 加权融合与误差评估模型</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>2.1 归一化加权估计</w:t></w:r></w:p>
    <w:p><w:r><w:t>设第 k 组观测样本的权重为 </w:t></w:r><m:oMath><m:sSub><m:e><m:r><m:t>u</m:t></m:r></m:e><m:sub><m:r><m:t>k</m:t></m:r></m:sub></m:sSub></m:oMath><w:r><w:t>，预测估计值记为 </w:t></w:r><m:oMath><m:sSub><m:e><m:acc><m:accPr><m:chr m:val="&#x0302;"/></m:accPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:acc></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub></m:oMath><w:r><w:t>，综合融合指标 G 的计算式如式 (1) 所示：</w:t></w:r></w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="120"/></w:pPr>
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
              <m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>
              <m:sub><m:r><m:t>k=1</m:t></m:r></m:sub>
              <m:sup><m:r><m:t>N</m:t></m:r></m:sup>
              <m:e><m:sSub><m:e><m:r><m:t>u</m:t></m:r></m:e><m:sub><m:r><m:t>k</m:t></m:r></m:sub></m:sSub></m:e>
            </m:nary>
          </m:den>
        </m:f>
      </m:oMath>
      <w:r><w:t xml:space="preserve">          (1)</w:t></w:r>
    </w:p>

    <w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>2.2 均方根误差检验</w:t></w:r></w:p>
    <w:p><w:r><w:t>为了评估不同融合策略的稳健性，采用均方根误差（RMSE）衡量预测值与真值之间的总体偏差：</w:t></w:r></w:p>
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="100" w:after="140"/></w:pPr>
      <m:oMath>
        <m:r><m:rPr><m:nor/></m:rPr><m:t>RMSE</m:t></m:r>
        <m:r><m:t>=</m:t></m:r>
        <m:rad>
          <m:radPr><m:degHide m:val="1"/></m:radPr>
          <m:deg/>
          <m:e>
            <m:f>
              <m:num><m:r><m:t>1</m:t></m:r></m:num>
              <m:den><m:r><m:t>N</m:t></m:r></m:den>
            </m:f>
            <m:nary>
              <m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>
              <m:sub><m:r><m:t>i=1</m:t></m:r></m:sub>
              <m:sup><m:r><m:t>N</m:t></m:r></m:sup>
              <m:e>
                <m:sSup>
                  <m:e>
                    <m:d>
                      <m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr>
                      <m:e>
                        <m:sSub><m:e><m:acc><m:accPr><m:chr m:val="&#x0302;"/></m:accPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:acc></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub>
                        <m:r><m:t>-</m:t></m:r>
                        <m:sSub><m:e><m:r><m:t>y</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub>
                      </m:e>
                    </m:d>
                  </m:e>
                  <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
                </m:sSup>
              </m:e>
            </m:nary>
          </m:e>
        </m:rad>
      </m:oMath>
      <w:r><w:t xml:space="preserve">          (2)</w:t></w:r>
    </w:p>

    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>3. 实验对比结果（学术三线表示例）</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="60"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="19"/></w:rPr><w:t>表 1  不同融合策略在验证集上的精度对比（模拟样例数据）</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9000" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="12" w:color="0F172A"/>
          <w:bottom w:val="single" w:sz="12" w:color="0F172A"/>
          <w:left w:val="none"/>
          <w:right w:val="none"/>
          <w:insideH w:val="none"/>
          <w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="6" w:color="0F172A"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>方案名称</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="6" w:color="0F172A"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>RMSE</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="6" w:color="0F172A"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>决定系数 R²</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="6" w:color="0F172A"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>稳健性评级</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>单一基线模型</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>0.184</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>0.812</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>中等</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>等权平均融合</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>0.141</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>0.879</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>良好</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>质量加权融合（本文）</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>0.106</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>0.934</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>优秀</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>4. 批注与修订审阅示例</w:t></w:r></w:p>
    <w:p>
      <w:r><w:t>展开左侧“审阅”标签页即可查看本文档的 2 条批注与以下修订记录：</w:t></w:r>
      <w:ins w:id="2" w:author="第一作者" w:date="2026-12-19T09:05:00Z"><w:r><w:t>实验表明，质量加权融合在复杂场景下可将均方根误差降低约 42.4%，同时显著提升了跨区域泛化稳定性。</w:t></w:r></w:ins>
      <w:del w:id="3" w:author="第一作者" w:date="2026-12-19T09:06:00Z"><w:r><w:delText>旧版本仅给出了单一区域的定性描述。</w:delText></w:r></w:del>
    </w:p>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1300" w:right="1300" w:bottom="1300" w:left="1300"/>
    </w:sectPr>
  </w:body>
</w:document>`
);

const buf = await zip.generateAsync({ type: 'nodebuffer' });
await fs.writeFile(outPath, buf);
console.log(`Created enhanced demo docx: ${outPath}`);
