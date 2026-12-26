import { buildZipStore } from '@/engine/blankOoxml';
import type { EditableDocType } from '@/types/office';

export interface OfficeTemplateMeta {
  id: string;
  type: Exclude<EditableDocType, 'pdf'>;
  title: string;
  fileName: string;
  extension: 'docx' | 'xlsx' | 'pptx';
  badge: string;
  description: string;
}

export const OFFICE_TEMPLATES: OfficeTemplateMeta[] = [
  {
    id: 'meeting-notes',
    type: 'word',
    title: '会议纪要',
    fileName: '会议纪要.docx',
    extension: 'docx',
    badge: 'Word',
    description: '含会议信息、核心议题与待办行动项清单',
  },
  {
    id: 'tech-spec',
    type: 'word',
    title: '技术方案设计',
    fileName: '技术方案设计.docx',
    extension: 'docx',
    badge: 'Word',
    description: '背景目标、系统架构、风险评估与里程碑',
  },
  {
    id: 'clean-resume',
    type: 'word',
    title: '简洁个人简历',
    fileName: '简洁个人简历.docx',
    extension: 'docx',
    badge: 'Word',
    description: '个人简介、工作经历、项目亮点与技能栈',
  },
  {
    id: 'monthly-budget',
    type: 'excel',
    title: '月度预算表',
    fileName: '月度预算表.xlsx',
    extension: 'xlsx',
    badge: 'Excel',
    description: '内置真实 SUM / 差额公式，打开即可自动重算',
  },
  {
    id: 'project-tracker',
    type: 'excel',
    title: '项目任务排期表',
    fileName: '项目任务排期表.xlsx',
    extension: 'xlsx',
    badge: 'Excel',
    description: '任务分解、负责人、优先级与 AVERAGE 完成率',
  },
  {
    id: 'pitch-deck',
    type: 'ppt',
    title: '项目路演汇报',
    fileName: '项目路演汇报.pptx',
    extension: 'pptx',
    badge: 'PPT',
    description: '3 页 16:9 宽屏演示文稿：封面、核心方案与路线图',
  },
];

function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

interface DocxParagraph {
  text: string;
  bold?: boolean;
  sizePt?: number;
  colorHex?: string;
  spacingAfter?: number;
}

function buildDocxFromParagraphs(paragraphs: DocxParagraph[]): ArrayBuffer {
  const bodyXml = paragraphs
    .map((p) => {
      const szHalfPt = (p.sizePt ?? 11) * 2;
      const rPrParts = [
        p.bold ? '<w:b/>' : '',
        `<w:sz w:val="${szHalfPt}"/><w:szCs w:val="${szHalfPt}"/>`,
        p.colorHex ? `<w:color w:val="${p.colorHex}"/>` : '',
      ]
        .filter(Boolean)
        .join('');
      const pPr = `<w:pPr><w:spacing w:after="${p.spacingAfter ?? 140}" w:line="276" w:lineRule="auto"/></w:pPr>`;
      return `<w:p>${pPr}<w:r><w:rPr>${rPrParts}</w:rPr><w:t xml:space="preserve">${escapeXml(p.text)}</w:t></w:r></w:p>`;
    })
    .join('\n    ');

  return buildZipStore({
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyXml}
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>`,
  });
}

type CellSpec =
  | { kind: 'str'; value: string }
  | { kind: 'num'; value: number }
  | { kind: 'formula'; formula: string; cached: number };

function colLetter(indexZeroBased: number): string {
  return String.fromCharCode(65 + indexZeroBased);
}

function buildXlsxSheet(sheetName: string, colWidths: number[], rows: CellSpec[][]): ArrayBuffer {
  const colsXml = colWidths
    .map(
      (width, i) =>
        `<col min="${i + 1}" max="${i + 1}" width="${width}" customWidth="1"/>`,
    )
    .join('');

  const rowsXml = rows
    .map((row, rowIdx) => {
      const rNum = rowIdx + 1;
      const cellsXml = row
        .map((cell, colIdx) => {
          const ref = `${colLetter(colIdx)}${rNum}`;
          if (cell.kind === 'str') {
            return `<c r="${ref}" t="inlineStr"><is><t>${escapeXml(cell.value)}</t></is></c>`;
          }
          if (cell.kind === 'num') {
            return `<c r="${ref}"><v>${cell.value}</v></c>`;
          }
          return `<c r="${ref}"><f>${escapeXml(cell.formula)}</f><v>${cell.cached}</v></c>`;
        })
        .join('');
      return `<row r="${rNum}">${cellsXml}</row>`;
    })
    .join('\n    ');

  return buildZipStore({
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="${escapeXml(sheetName)}" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
    'xl/worksheets/sheet1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>${colsXml}</cols>
  <sheetData>
    ${rowsXml}
  </sheetData>
</worksheet>`,
  });
}

interface SlideSpec {
  title: string;
  subtitle?: string;
  bullets: string[];
}

function buildSlideXml(slide: SlideSpec): string {
  const subtitleXml = slide.subtitle
    ? `<a:p><a:r><a:rPr lang="zh-CN" sz="1800"><a:solidFill><a:srgbClr val="5F6368"/></a:solidFill></a:rPr><a:t>${escapeXml(slide.subtitle)}</a:t></a:r></a:p>`
    : '';

  const bulletsXml = slide.bullets
    .map(
      (b) =>
        `<a:p><a:r><a:rPr lang="zh-CN" sz="2000"><a:solidFill><a:srgbClr val="1F2937"/></a:solidFill></a:rPr><a:t>• ${escapeXml(b)}</a:t></a:r></a:p>`,
    )
    .join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="685800" y="548640"/><a:ext cx="10820400" cy="1200000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="zh-CN" sz="3600" b="1"><a:solidFill><a:srgbClr val="C43E1C"/></a:solidFill></a:rPr><a:t>${escapeXml(slide.title)}</a:t></a:r></a:p>
          ${subtitleXml}
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Content"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="685800" y="1950000"/><a:ext cx="10820400" cy="4200000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          ${bulletsXml}
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`;
}

function buildPptxDeck(slides: SlideSpec[]): ArrayBuffer {
  const entries: Record<string, string> = {};

  const slideOverrides = slides
    .map(
      (_, i) =>
        `  <Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    )
    .join('\n');

  const slideIds = slides
    .map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`)
    .join('');

  const slideRels = slides
    .map(
      (_, i) =>
        `  <Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`,
    )
    .join('\n');

  entries['[Content_Types].xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
${slideOverrides}
</Types>`;

  entries['_rels/.rels'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

  entries['ppt/presentation.xml'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst>${slideIds}</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;

  entries['ppt/_rels/presentation.xml.rels'] = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${slideRels}
</Relationships>`;

  slides.forEach((slide, i) => {
    entries[`ppt/slides/slide${i + 1}.xml`] = buildSlideXml(slide);
  });

  return buildZipStore(entries);
}

export function createTemplateBuffer(templateId: string): ArrayBuffer | null {
  switch (templateId) {
    case 'meeting-notes':
      return buildDocxFromParagraphs([
        { text: '产品与技术例会纪要', bold: true, sizePt: 20, colorHex: '185ABD', spacingAfter: 200 },
        { text: '日期：2026-12-26    主持人：项目负责人    参会人：产品、研发、设计', sizePt: 10, colorHex: '5F6368', spacingAfter: 240 },
        { text: '一、核心议题同步', bold: true, sizePt: 14, colorHex: '1F2937', spacingAfter: 140 },
        { text: '1. 完成 Huimao Docs 纯本地离线办公套件核心架构与 PWA 缓存策略。', sizePt: 11 },
        { text: '2. 确认 Googlebook / Chromebook 本地文件系统（FS Access + OPFS）读写与崩溃恢复流程。', sizePt: 11 },
        { text: '3. 跟进 huimaodocs.com 域名备案进度与 HTTPS 自动证书配置。', sizePt: 11, spacingAfter: 220 },
        { text: '二、行动项（Action Items）', bold: true, sizePt: 14, colorHex: '1F2937', spacingAfter: 140 },
        { text: '[ ] 研发：完善 ONLYOFFICE 9.3 分块保存协议单元测试（截止：本周五）', sizePt: 11 },
        { text: '[ ] 设计：校对 Material 3 Expressive 深浅色 Ribbon 对比度（截止：下周一）', sizePt: 11 },
        { text: '[ ] 运维：域名备案通过后在 GitHub Secrets 配置 DEPLOY_DOMAIN 并触发发布', sizePt: 11 },
      ]);

    case 'tech-spec':
      return buildDocxFromParagraphs([
        { text: '纯本地离线 Web Office 技术方案设计', bold: true, sizePt: 20, colorHex: '185ABD', spacingAfter: 200 },
        { text: '版本：v1.0    作者：系统架构组    文档状态：评审中', sizePt: 10, colorHex: '5F6368', spacingAfter: 240 },
        { text: '1. 背景与目标', bold: true, sizePt: 14, colorHex: '1F2937', spacingAfter: 120 },
        { text: '面向 Googlebook、Chromebook 及桌面 Chromium 浏览器，提供 100% 本地执行的 Word / Excel / PowerPoint / PDF 编辑体验，确保所有文档零上传、断网可用。', sizePt: 11, spacingAfter: 200 },
        { text: '2. 核心架构分层', bold: true, sizePt: 14, colorHex: '1F2937', spacingAfter: 120 },
        { text: '• UI 壳层：React 19 + Tailwind CSS v4 + Material 3 Expressive 动态配色系统。', sizePt: 11 },
        { text: '• 本地桥接层：LocalDocumentServer 拦截 Editor iframe 的 WebSocket/XHR/Fetch，路由至本地 x2t-wasm Worker。', sizePt: 11 },
        { text: '• 持久存储层：File System Access API 原地覆写 + OPFS 崩溃草稿保护 + Workbox 离线缓存。', sizePt: 11, spacingAfter: 200 },
        { text: '3. 性能与安全约束', bold: true, sizePt: 14, colorHex: '1F2937', spacingAfter: 120 },
        { text: '• 内存基线：8GB+ 设备流畅运行多标签大文档，单文档转换在独立 Web Worker 内完成。', sizePt: 11 },
        { text: '• 数据安全：纯静态站点部署，服务端不接收任何用户文件字节流。', sizePt: 11 },
      ]);

    case 'clean-resume':
      return buildDocxFromParagraphs([
        { text: '张三 — 高级前端与跨端架构工程师', bold: true, sizePt: 20, colorHex: '185ABD', spacingAfter: 120 },
        { text: '邮箱：hello@huimaodocs.com  |  GitHub：github.com/huimao28  |  城市：上海', sizePt: 10, colorHex: '5F6368', spacingAfter: 240 },
        { text: '个人简介', bold: true, sizePt: 14, colorHex: '1F2937', spacingAfter: 100 },
        { text: '专注于 WebAssembly 本地计算、PWA 离线架构、复杂文档编辑器与设计系统工程化，具备从 0 到 1 交付桌面级 Web 应用的实战经验。', sizePt: 11, spacingAfter: 200 },
        { text: '核心项目经历', bold: true, sizePt: 14, colorHex: '1F2937', spacingAfter: 100 },
        { text: 'Huimao Docs（纯本地离线 Web Office 套件） · 核心作者', bold: true, sizePt: 11.5 },
        { text: '• 基于 ONLYOFFICE Web SDK 与 x2t-wasm 构建 100% 本地文档转换与编辑引擎。', sizePt: 11 },
        { text: '• 实现 File System Access 原地保存、OPFS 崩溃草稿恢复及 Material 3 Expressive 主题系统。', sizePt: 11, spacingAfter: 200 },
        { text: '专业技能', bold: true, sizePt: 14, colorHex: '1F2937', spacingAfter: 100 },
        { text: 'TypeScript / React / Vite / WebAssembly / Service Worker / Linux / Nginx / GitHub Actions', sizePt: 11 },
      ]);

    case 'monthly-budget':
      return buildXlsxSheet(
        '月度预算',
        [20, 14, 14, 14, 24],
        [
          [
            { kind: 'str', value: '支出类目' },
            { kind: 'str', value: '月度预算(元)' },
            { kind: 'str', value: '实际支出(元)' },
            { kind: 'str', value: '结余(元)' },
            { kind: 'str', value: '备注说明' },
          ],
          [
            { kind: 'str', value: '云服务器与域名' },
            { kind: 'num', value: 120 },
            { kind: 'num', value: 98 },
            { kind: 'formula', formula: 'B2-C2', cached: 22 },
            { kind: 'str', value: '腾讯云轻量 + huimaodocs.com' },
          ],
          [
            { kind: 'str', value: 'AI 与开发工具' },
            { kind: 'num', value: 300 },
            { kind: 'num', value: 240 },
            { kind: 'formula', formula: 'B3-C3', cached: 60 },
            { kind: 'str', value: 'IDE / API 额度' },
          ],
          [
            { kind: 'str', value: '硬件与外设维护' },
            { kind: 'num', value: 500 },
            { kind: 'num', value: 320 },
            { kind: 'formula', formula: 'B4-C4', cached: 180 },
            { kind: 'str', value: 'Googlebook 配件与存储' },
          ],
          [
            { kind: 'str', value: '日常餐饮与交通' },
            { kind: 'num', value: 3200 },
            { kind: 'num', value: 2850 },
            { kind: 'formula', formula: 'B5-C5', cached: 350 },
            { kind: 'str', value: '常规生活开支' },
          ],
          [
            { kind: 'str', value: '学习与技术书籍' },
            { kind: 'num', value: 400 },
            { kind: 'num', value: 280 },
            { kind: 'formula', formula: 'B6-C6', cached: 120 },
            { kind: 'str', value: '专业图书与课程' },
          ],
          [
            { kind: 'str', value: '合计' },
            { kind: 'formula', formula: 'SUM(B2:B6)', cached: 4520 },
            { kind: 'formula', formula: 'SUM(C2:C6)', cached: 3788 },
            { kind: 'formula', formula: 'SUM(D2:D6)', cached: 732 },
            { kind: 'str', value: '支持 Excel / ONLYOFFICE 实时重算' },
          ],
        ],
      );

    case 'project-tracker':
      return buildXlsxSheet(
        '任务排期',
        [28, 12, 10, 12, 14],
        [
          [
            { kind: 'str', value: '任务名称' },
            { kind: 'str', value: '负责人' },
            { kind: 'str', value: '优先级' },
            { kind: 'str', value: '当前状态' },
            { kind: 'str', value: '完成进度(%)' },
          ],
          [
            { kind: 'str', value: 'Material 3 Expressive 壳层与多标签栏' },
            { kind: 'str', value: '前端组' },
            { kind: 'str', value: 'P0' },
            { kind: 'str', value: '已完成' },
            { kind: 'num', value: 100 },
          ],
          [
            { kind: 'str', value: 'ONLYOFFICE 9.3 + x2t-wasm 本地桥接' },
            { kind: 'str', value: '引擎组' },
            { kind: 'str', value: 'P0' },
            { kind: 'str', value: '已完成' },
            { kind: 'num', value: 100 },
          ],
          [
            { kind: 'str', value: 'OPFS 崩溃草稿恢复与本地模板库' },
            { kind: 'str', value: '前端组' },
            { kind: 'str', value: 'P1' },
            { kind: 'str', value: '已完成' },
            { kind: 'num', value: 100 },
          ],
          [
            { kind: 'str', value: 'Chrome Built-in AI 端侧离线写作助手' },
            { kind: 'str', value: 'AI 组' },
            { kind: 'str', value: 'P1' },
            { kind: 'str', value: '进行中' },
            { kind: 'num', value: 85 },
          ],
          [
            { kind: 'str', value: 'huimaodocs.com 备案与腾讯云上线' },
            { kind: 'str', value: '运维组' },
            { kind: 'str', value: 'P0' },
            { kind: 'str', value: '等待备案' },
            { kind: 'num', value: 60 },
          ],
          [
            { kind: 'str', value: '整体平均进度' },
            { kind: 'str', value: '-' },
            { kind: 'str', value: '-' },
            { kind: 'str', value: '自动统计' },
            { kind: 'formula', formula: 'AVERAGE(E2:E6)', cached: 89 },
          ],
        ],
      );

    case 'pitch-deck':
      return buildPptxDeck([
        {
          title: 'Huimao Docs · 纯本地离线 Web Office',
          subtitle: '面向 Googlebook、Chromebook 与全平台 Chromium 的新一代隐私办公套件',
          bullets: [
            '100% 浏览器本地运行：文档零上传，断网照常编辑与导出',
            'MS Office Ribbon 肌肉记忆 × Material 3 Expressive 现代质感',
            '开源可自托管：纯静态产物部署，零后端运维负担',
          ],
        },
        {
          title: '核心技术架构',
          subtitle: 'ONLYOFFICE 9.3 Web SDK + x2t-wasm + PWA 本地文件系统',
          bullets: [
            'x2t-wasm 在独立 Web Worker 内完成 DOCX/XLSX/PPTX/PDF 双向转换',
            'LocalDocumentServer 完整模拟后端分块保存协议，拦截所有编辑器网络调用',
            'File System Access 原地覆写 + OPFS 崩溃保护 + 本机系统字体直读',
          ],
        },
        {
          title: '2026 发布与演进路线图',
          subtitle: '从可用到极致的本地创作体验',
          bullets: [
            'Phase 1：完成全套件壳层、6 套标准模板与 GitHub Actions 自动部署流水线',
            'Phase 2：接入 Chrome Built-in AI（Gemini Nano）端侧离线润色与公式辅助',
            'Phase 3：huimaodocs.com 备案上线，启用 HTTPS + Service Worker 完整离线缓存',
          ],
        },
      ]);

    default:
      return null;
  }
}
