const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat, HeadingLevel, BorderStyle,
  WidthType, ShadingType, PageNumber, PageBreak
} = require("docx");

const FONT = "Arial";
const NAVY = "1F3864";
const LIGHTBLUE = "D9E6F2";
const GREY = "CCCCCC";

const border = { style: BorderStyle.SINGLE, size: 1, color: GREY };
const borders = { top: border, bottom: border, left: border, right: border };

function headerCell(text, width) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: { fill: NAVY, type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: [new Paragraph({ children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 20 })] })]
  });
}
function bodyCell(text, width, opts = {}) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: Array.isArray(text)
      ? text.map(t => new Paragraph({ children: [new TextRun({ text: t, size: 20, bold: opts.bold || false })] }) )
      : [new Paragraph({ children: [new TextRun({ text, size: 20, bold: opts.bold || false })] })]
  });
}

function h1(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] });
}
function h2(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] });
}
function p(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 160 },
    children: [new TextRun({ text, size: 22, italics: opts.italics || false, bold: opts.bold || false })]
  });
}
function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    spacing: { after: 80 },
    children: [new TextRun({ text, size: 22 })]
  });
}
function numbered(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "numbers", level },
    spacing: { after: 80 },
    children: [new TextRun({ text, size: 22 })]
  });
}

// ---------- Section 1: Brand / Domain table ----------
const brandColW = [1700, 2000, 3160, 2500]; // sum 9360
const brandTableHeader = new TableRow({
  tableHeader: true,
  children: [
    headerCell("候选品牌名", brandColW[0]),
    headerCell("建议域名", brandColW[1]),
    headerCell("命名逻辑", brandColW[2]),
    headerCell("备注", brandColW[3]),
  ]
});

const brandData = [
  ["DTB Heavy Parts", "dtbheavyparts.com", "取自公司中文名“达途霸”拼音首字母DTB,与营业执照、报关单位、银行流水名称一致", "优先推荐:便于海关/银行单据对应,也方便后续单独注册英文商标"],
  ["Tuoba Machinery", "tuobaparts.com", "“达途霸”拼音全称,辨识度高,便于老客户口碑传播", "拼音类品牌在欧美市场需配合清晰的英文产品描述"],
  ["IronTrack Parts", "irontrackparts.com", "Track(履带)为重型机械通用词,Iron强调耐用,无品牌指向", "通用词命名,SEO友好,扩展性强(可做多设备品牌)"],
  ["TerraForce Parts", "terraforceparts.com", "Terra(土地/工程)+ Force(动力),贴合工程机械场景", "声音洪亮、易记,适合做独立品牌长期经营"],
  ["Hydratrac Parts", "hydratracparts.com", "Hydra(液压)+ Trac(牵引/履带),突出液压件优势品类", "若主打液压件/油缸/油泵可优先考虑"],
  ["PowerDig Supply", "powerdigsupply.com", "Power + Dig(挖掘),直白传达“挖掘动力部件供应商”", "Supply结尾更偏贸易/批发定位,适合B2B批发买家"],
];

const brandRows = [brandTableHeader].concat(
  brandData.map((row, i) => new TableRow({
    children: row.map((cell, idx) => bodyCell(cell, brandColW[idx], { fill: i % 2 === 0 ? "FFFFFF" : "F2F6FA" }))
  }))
);

const brandTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: brandColW,
  rows: brandRows
});

// ---------- Section 3: Product page template table ----------
const ppColW = [2400, 6960];
const ppHeader = new TableRow({
  tableHeader: true,
  children: [headerCell("模块", ppColW[0]), headerCell("内容要求", ppColW[1])]
});
const ppData = [
  ["产品标题", "通用描述 + 对照号,如“Hydraulic Main Pump Assembly – Replacement for CAT® 320D Excavator (Ref. No. XXX-XXXX)”。避免单独使用CAT logo或字体样式"],
  ["产品图片", "多角度实物图、包装实拍图、铭牌/批号特写(增强买家对副厂件来源的信任)"],
  ["关键信息条", "MOQ起订量 / 现货或定制交期 / 可接受付款方式 / 质保期限,放在页面首屏"],
  ["型号对照表", "表格列出:本厂货号 | 对应OEM/CAT参考号 | 适配机型 | 适配年份或序列号区间"],
  ["技术规格表", "材质、尺寸、重量、压力/扭矩等关键参数,做成结构化表格而非段落文字"],
  ["适配机型清单", "逐个型号列出(可折叠),每个型号都是潜在的长尾搜索词,对SEO很有价值"],
  ["质保与售后", "质保期限、退换货条件、是否提供安装指导视频或图纸"],
  ["包装与物流", "单件重量/体积、包装方式、HS编码、可发运港口,便于买家估算运费"],
  ["资质文件", "质检报告、出口资质、第三方检测证书缩略图,可点击放大查看"],
  ["商标免责声明", "页面底部固定一句:“CAT® is a registered trademark of Caterpillar Inc. We are an independent aftermarket supplier and are not affiliated with, endorsed by, or sponsored by Caterpillar Inc. This part is offered as a compatible replacement.”"],
  ["询盘与联系", "“Get a Quote”按钮 + WhatsApp直聊入口,降低买家询盘门槛"],
  ["关联推荐", "展示同机型常用搭配零件,提升客单价"],
  ["FAQ", "收录高频问题(如安装是否需专业工具、是否支持OEM定制包装等),兼顾SEO长尾词"],
];
const ppRows = [ppHeader].concat(
  ppData.map((row, i) => new TableRow({
    children: [
      bodyCell(row[0], ppColW[0], { fill: i % 2 === 0 ? "FFFFFF" : "F2F6FA", bold: true }),
      bodyCell(row[1], ppColW[1], { fill: i % 2 === 0 ? "FFFFFF" : "F2F6FA" }),
    ]
  }))
);
const ppTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: ppColW,
  rows: ppRows
});

// ---------- Document ----------
const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: FONT, color: NAVY },
        paragraph: { spacing: { before: 360, after: 200 }, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: NAVY, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: FONT, color: NAVY },
        paragraph: { spacing: { before: 240, after: 140 }, outlineLevel: 1 } },
    ]
  },
  numbering: {
    config: [
      { reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
          { level: 1, format: LevelFormat.BULLET, text: "◦", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }] },
      { reference: "numbers",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    headers: {
      default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT,
        children: [new TextRun({ text: "达途霸(上海)贸易有限公司 — 副厂配件外贸独立站方案", size: 16, color: "888888" })] })] })
    },
    footers: {
      default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "第 ", size: 18, color: "888888" }), new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "888888" }), new TextRun({ text: " 页", size: 18, color: "888888" })] })] })
    },
    children: [
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 },
        children: [new TextRun({ text: "副厂配件外贸独立站", bold: true, size: 44, color: NAVY })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 360 },
        children: [new TextRun({ text: "品牌/域名方案 · 网站结构 · 产品详情页模板", size: 24, color: "666666" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 400 },
        children: [new TextRun({ text: "达途霸(上海)贸易有限公司  |  2026年7月", size: 20, color: "999999" })] }),

      h1("一、品牌名 / 域名方案"),
      p("以下候选名均不含 cat / caterpillar / cater 等字符串,避免在域名和品牌层面与卡特彼勒商标产生混淆。建议在确定最终方案前,用 WIPO Global Brand Database(全球商标查重,免费)和目标出口国商标局官网各查重一次,并到 Namecheap / GoDaddy 等平台核实域名是否可注册。"),
      brandTable,
      new Paragraph({ spacing: { before: 280, after: 120 }, children: [new TextRun({ text: "命名与使用注意事项:", bold: true, size: 22 })] }),
      bullet("品牌名、域名、网站Logo一律不出现 CAT / Caterpillar 字样及其专属黄黑配色和字体样式。"),
      bullet("产品宣传统一使用“Compatible with / Replacement for / Aftermarket for CAT®”等描述性表述,不暗示官方授权或经销关系。"),
      bullet("域名后缀优先 .com;若主攻某一国别市场(如俄语区、阿语区),可加购对应国别域名做301跳转,不必另起新品牌。"),
      bullet("品牌名确定后,建议在主要出口目的国(如尼日利亚、阿联酋、巴西等)同步申请当地商标注册,防止被抢注。"),
      bullet("可选用与公司法定中文名(达途霸)发音或缩写关联的品牌(如DTB、Tuoba),便于报关单据、银行流水、官网信息三方一致,降低跨境收款和资质审核时的沟通成本。"),

      new Paragraph({ children: [new PageBreak()] }),

      h1("二、网站结构(Sitemap)"),
      p("整体参照 mmtcn.com 等同行外贸独立站的逻辑:多语言切换 + 双维度产品分类(按适配品牌/设备类型、按零件品类)+ 强信任背书板块 + 便捷询盘入口。"),

      h2("1. 顶部功能区(全站通用)"),
      bullet("Logo"),
      bullet("语言切换:英语(主) / 西班牙语 / 俄语 / 阿拉伯语,可按重点市场逐步增加"),
      bullet("搜索框:支持按零件型号、OEM参考号直接搜索"),
      bullet("询盘车图标(Inquiry List,买家可多选零件后一次性发询盘)"),
      bullet("联系方式:WhatsApp悬浮按钮、邮箱、电话"),

      h2("2. 主导航"),
      numbered("Home 首页"),
      numbered("About Us:公司简介、达途霸贸易资质与出口备案展示、合作工厂与质检流程"),
      numbered("Products 产品中心(双维度二级菜单):"),
      bullet("维度一 — 按适配设备:CAT Excavator Parts / CAT Wheel Loader Parts / CAT Bulldozer Parts / CAT Engine Parts …", 1),
      bullet("维度二 — 按零件品类:Hydraulic Parts(液压件)/ Undercarriage(底盘件)/ Engine Parts(发动机件)/ Electrical Parts(电气件)/ Filters(滤芯)…", 1),
      numbered("Quality & Certification:质检流程、出口资质证书、第三方检测报告"),
      numbered("Factory Tour:工厂实拍图集或短视频"),
      numbered("Resources / Blog:型号对照表、保养知识、行业资讯(用于SEO长尾引流,建立专业形象)"),
      numbered("Get a Quote:询盘/RFQ表单入口"),
      numbered("Contact Us"),

      h2("3. 首页模块(从上到下)"),
      numbered("Hero Banner:核心卖点(价格优势 + 品质保障 + 全球发货经验)"),
      numbered("适配品牌/设备类型图标导航"),
      numbered("热销零件 / 推荐型号"),
      numbered("公司优势区:质检体系、合作工厂、出口年限、已服务市场数量"),
      numbered("客户案例 / 发货国家地图(可视化展示已覆盖市场,增强信任)"),
      numbered("快速询盘表单(Quick RFQ,字段越少越好)"),
      numbered("最新资讯/博客摘要"),
      numbered("认证与合作伙伴 Logo 墙"),

      h2("4. 页脚"),
      bullet("公司信息、出口备案号"),
      bullet("社媒/即时通讯链接(WhatsApp、领英等)"),
      bullet("可接受付款方式图标"),
      bullet("隐私政策"),
      bullet("商标免责声明链接(指向统一的法律声明页)"),

      new Paragraph({ children: [new PageBreak()] }),

      h1("三、产品详情页模板"),
      p("B2B买家(尤其是熟悉OEM号的采购/维修人员)更看重“技术说明书”式的信息密度,而非营销话术。以下模块建议作为每个产品页的标准结构:"),
      ppTable,

      new Paragraph({ spacing: { before: 280, after: 120 }, children: [new TextRun({ text: "商标免责声明(建议放入独立法律声明页,并在每个产品页底部摘要引用):", bold: true, size: 22 })] }),
      new Paragraph({
        spacing: { after: 200 },
        shading: { fill: "F2F6FA", type: ShadingType.CLEAR },
        children: [new TextRun({ text: "“CAT®, Caterpillar® and related marks are registered trademarks of Caterpillar Inc. [公司名称] is an independent manufacturer/supplier of aftermarket replacement parts and is not affiliated with, endorsed by, sponsored by, or in any way officially connected with Caterpillar Inc. Any reference to CAT® or OEM part numbers is made solely for the purpose of identifying compatibility, in accordance with applicable fair use principles.”", italics: true, size: 20 })]
      }),
      p("建议正式上线前,请熟悉跨境知识产权的律师审阅一遍网站文案、域名和该声明的具体措辞,确认符合目标出口国(尤其是欧美)的商标合理使用标准。"),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/sessions/gallant-admiring-brahmagupta/mnt/outputs/副厂配件外贸独立站方案.docx", buffer);
  console.log("done");
});
