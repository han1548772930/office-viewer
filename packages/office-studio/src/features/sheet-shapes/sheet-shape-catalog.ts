import type { SheetShapeArrow, SheetShapeData } from '../../domain/sheet-shapes.ts'

export type SheetShapePickerGroupId = 'line' | 'rectangle' | 'basicShape' | 'blockArrow' | 'equationShape' | 'flowchart' | 'starAndBanner' | 'callout' | 'other'
export interface SheetShapeCatalogEntry { id: string; preset: string; label: string; group: SheetShapePickerGroupId; textDirection?: 'horizontal' | 'vertical'; startArrow?: SheetShapeArrow; endArrow?: SheetShapeArrow }
export interface SheetShapeCatalogGroup { id: SheetShapePickerGroupId; label: string; entries: SheetShapeCatalogEntry[] }
const arrow: SheetShapeArrow = { kind: 'triangle', width: 'medium', length: 'medium' }
function entries(group: SheetShapePickerGroupId, source: string): SheetShapeCatalogEntry[] {
  return source.trim().split('\n').map(row => { const [preset, label] = row.trim().split('|'); return { id: preset!, preset: preset!, label: label!, group } })
}
/** Public picker ordering pinned to shape-editor-ui v1.6.0. The 188 rows
 * include connector arrow and text-box variants, not 188 unique geometries. */
export const SHEET_SHAPE_CATALOG: readonly SheetShapeCatalogGroup[] = [
  { id: 'line', label: '线条', entries: [
    { id: 'line', preset: 'line', label: '直线', group: 'line' },
    ...(['straightConnector1', 'bentConnector3', 'curvedConnector3'] as const).flatMap((preset, index) => {
      const label = ['直线连接符', '肘形连接符', '曲线连接符'][index]!
      return (preset === 'straightConnector1' ? [1, 2] : [0, 1, 2]).map(count => ({ id: `${preset}-${count}`, preset, label: `${count === 2 ? '双向箭头' : count === 1 ? '箭头' : ''}${label}`, group: 'line' as const,
        ...(count >= 1 ? { endArrow: { ...arrow } } : {}), ...(count === 2 ? { startArrow: { ...arrow } } : {}) }))
    }),
  ] },
  { id: 'rectangle', label: '矩形', entries: entries('rectangle', `
rect|矩形
roundRect|圆角矩形
snip1Rect|单角剪切矩形
snip2SameRect|同侧双角剪切矩形
snip2DiagRect|对角剪切矩形
snipRoundRect|剪切圆角矩形
round1Rect|单圆角矩形
round2SameRect|同侧双圆角矩形
round2DiagRect|对角圆角矩形`) },
  { id: 'basicShape', label: '基本形状', entries: [
    { id: 'rect-textbox-horizontal', preset: 'rect', label: '横排文本框', group: 'basicShape', textDirection: 'horizontal' },
    { id: 'rect-textbox-vertical', preset: 'rect', label: '竖排文本框', group: 'basicShape', textDirection: 'vertical' },
    ...entries('basicShape', `
ellipse|椭圆
triangle|等腰三角形
rtTriangle|直角三角形
parallelogram|平行四边形
trapezoid|梯形
diamond|菱形
pentagon|五边形
hexagon|六边形
heptagon|七边形
octagon|八边形
decagon|十边形
dodecagon|十二边形
pie|饼形
chord|弦形
teardrop|泪滴
frame|空心框
halfFrame|半框
corner|直角
diagStripe|斜纹
plus|十字形
plaque|缺角矩形
can|圆柱体
cube|立方体
bevel|棱台
donut|圆环
noSmoking|禁止符
blockArc|空心弧
foldedCorner|折角矩形
smileyFace|笑脸
heart|心形
lightningBolt|闪电
sun|太阳
moon|新月
cloud|云
arc|弧线
bracketPair|双中括号
bracePair|双大括号
leftBracket|左中括号
rightBracket|右中括号
leftBrace|左大括号
rightBrace|右大括号`),
  ] },
  { id: 'blockArrow', label: '箭头总汇', entries: entries('blockArrow', `
rightArrow|右箭头
leftArrow|左箭头
upArrow|上箭头
downArrow|下箭头
leftRightArrow|左右箭头
upDownArrow|上下箭头
quadArrow|四向箭头
leftRightUpArrow|丁字箭头
bentArrow|直角箭头
uturnArrow|U形箭头
leftUpArrow|左上箭头
bentUpArrow|折线向上箭头
curvedRightArrow|向右弯曲箭头
curvedLeftArrow|向左弯曲箭头
curvedUpArrow|向上弯曲箭头
curvedDownArrow|向下弯曲箭头
stripedRightArrow|虚尾箭头
notchedRightArrow|燕尾箭头
homePlate|五边形箭头
chevron|燕尾形
rightArrowCallout|右箭头标注
downArrowCallout|下箭头标注
leftArrowCallout|左箭头标注
upArrowCallout|上箭头标注
leftRightArrowCallout|左右箭头标注
quadArrowCallout|四向箭头标注
circularArrow|环形箭头`) },
  { id: 'equationShape', label: '公式形状', entries: entries('equationShape', `
mathPlus|加号
mathMinus|减号
mathMultiply|乘号
mathDivide|除号
mathEqual|等号
mathNotEqual|不等号`) },
  { id: 'flowchart', label: '流程图', entries: entries('flowchart', `
flowChartProcess|流程图：过程
flowChartAlternateProcess|流程图：可选过程
flowChartDecision|流程图：决策
flowChartInputOutput|流程图：数据
flowChartPredefinedProcess|流程图：预定义过程
flowChartInternalStorage|流程图：内部存储
flowChartDocument|流程图：文档
flowChartMultidocument|流程图：多文档
flowChartTerminator|流程图：终止
flowChartPreparation|流程图：准备
flowChartManualInput|流程图：手动输入
flowChartManualOperation|流程图：手动操作
flowChartConnector|流程图：连接符
flowChartOffpageConnector|流程图：离页连接符
flowChartPunchedCard|流程图：卡片
flowChartPunchedTape|流程图：纸带
flowChartSummingJunction|流程图：汇总连接
flowChartOr|流程图：或
flowChartCollate|流程图：对照
flowChartSort|流程图：排序
flowChartExtract|流程图：提取
flowChartMerge|流程图：合并
flowChartOnlineStorage|流程图：联机存储
flowChartDelay|流程图：延迟
flowChartMagneticTape|流程图：顺序访问存储
flowChartMagneticDisk|流程图：磁盘
flowChartMagneticDrum|流程图：直接访问存储
flowChartDisplay|流程图：显示`) },
  { id: 'starAndBanner', label: '星与旗帜', entries: entries('starAndBanner', `
irregularSeal1|爆炸形一
irregularSeal2|爆炸形二
star4|四角星
star5|五角星
star6|六角星
star7|七角星
star8|八角星
star10|十角星
star12|十二角星
star16|十六角星
star24|二十四角星
star32|三十二角星
ribbon2|上凸带形
ribbon|下凸带形
ellipseRibbon2|上凸弧形带
ellipseRibbon|下凸弧形带
verticalScroll|竖卷形
horizontalScroll|横卷形
wave|波形
doubleWave|双波形`) },
  { id: 'callout', label: '标注', entries: entries('callout', `
wedgeRectCallout|矩形标注
wedgeRoundRectCallout|圆角矩形标注
wedgeEllipseCallout|椭圆标注
cloudCallout|云形标注
borderCallout1|单线带框标注
borderCallout2|双线带框标注
borderCallout3|三线带框标注
accentCallout1|单线带强调线标注
accentCallout2|双线带强调线标注
accentCallout3|三线带强调线标注
callout1|单线标注
callout2|双线标注
callout3|三线标注
accentBorderCallout1|单线带框与强调线标注
accentBorderCallout2|双线带框与强调线标注
accentBorderCallout3|三线带框与强调线标注`) },
  { id: 'other', label: '其他形状', entries: entries('other', `
leftCircularArrow|向左环形箭头
leftRightCircularArrow|双向环形箭头
swooshArrow|飞掠箭头
leftRightRibbon|左右带形
pieWedge|扇形
funnel|漏斗
gear6|六齿齿轮
gear9|九齿齿轮
cornerTabs|角部标签
actionButtonBackPrevious|动作按钮：后退
actionButtonForwardNext|动作按钮：前进
actionButtonBeginning|动作按钮：开始
actionButtonEnd|动作按钮：结束
actionButtonHome|动作按钮：主页
actionButtonInformation|动作按钮：信息
actionButtonReturn|动作按钮：返回
actionButtonMovie|动作按钮：影片
actionButtonDocument|动作按钮：文档
actionButtonSound|动作按钮：声音
actionButtonHelp|动作按钮：帮助
actionButtonBlank|动作按钮：空白
chartPlus|图表加号
chartStar|图表星号
chartX|图表叉号
flowChartOfflineStorage|流程图：脱机存储
lineInv|反向直线
plaqueTabs|缺角标签
squareTabs|方角标签
upDownArrowCallout|上下箭头标注
nonIsoscelesTrapezoid|非等腰梯形`) },
]
export const SHEET_SHAPE_PICKER_ENTRIES: readonly SheetShapeCatalogEntry[] = SHEET_SHAPE_CATALOG.flatMap(group => group.entries)
export function sheetShapeCatalogEntry(id: string): SheetShapeCatalogEntry | undefined { return SHEET_SHAPE_PICKER_ENTRIES.find(entry => entry.id === id) }
export function sheetShapeDefaultData(entry: Pick<SheetShapeCatalogEntry, 'preset' | 'group' | 'textDirection' | 'startArrow' | 'endArrow'>): SheetShapeData {
  const line = entry.group === 'line' || entry.preset === 'lineInv'
  return { version: 1, fill: { kind: line || entry.textDirection ? 'none' : 'solid', ...(line || entry.textDirection ? {} : { color: '#156082' }) },
    stroke: { fill: { kind: 'solid', color: line ? '#156082' : '#0E4560' }, width: 1.3333333333333333,
      ...(entry.startArrow ? { startArrow: { ...entry.startArrow } } : {}), ...(entry.endArrow ? { endArrow: { ...entry.endArrow } } : {}) },
    ...(!line ? { text: { text: '', fontFamily: 'Arial', fontSize: 14, color: entry.textDirection ? '#000000' : '#FFFFFF', align: 'center' as const, verticalAlign: 'middle' as const,
      ...(entry.textDirection ? { direction: entry.textDirection } : {}) } } : {}), ...(entry.textDirection ? { isTextBox: true } : {}) }
}
