const CONTRACT_TYPES = [
    "设备采购合同",
    "技术服务合同",
    "工程施工合同",
    "物流运输合同",
    "软件开发合同",
    "房屋租赁合同",
    "劳务分包合同",
    "年度框架采购合同",
];

const CLAUSE_TITLES = [
    "定义与解释",
    "合同标的",
    "交付与验收",
    "价款与支付",
    "质量保证",
    "售后服务",
    "保密义务",
    "知识产权",
    "违约责任",
    "不可抗力",
    "争议解决",
    "其他约定",
];

const CLAUSE_COUNTS = [26, 28, 30, 32, 34, 36, 38, 40];

const ITEMS = [
    "工业控制模块",
    "高精度传感器",
    "不锈钢连接件",
    "伺服驱动单元",
    "数据采集终端",
    "安全联锁组件",
    "耐磨密封圈",
    "远程监控网关",
];

const paragraphOne =
    "双方经友好协商，就本合同项下货物和服务的范围、标准、交付、验收、付款、质量保证及争议解决等事项达成一致，并同意严格按照本合同约定履行各自义务。";
const paragraphTwo = "本条未尽事宜，双方应另行协商并签订书面补充协议；补充协议与本合同具有同等法律效力，如与本合同不一致，以补充协议为准。";

/**
 * Builds the eight contract shapes used by the acceptance tests. Every sheet has a 41-row price table with a repeating
 * header and whole rows, enough clauses to exercise page breaks, and a two-sided signature block.
 *
 * @returns {readonly import("../../src/contracts/contract-layout").ContractSheet[]}
 */
export const makeContractSheets = () =>
    CONTRACT_TYPES.map((title, sheetIndex) => {
        const clauseCount = CLAUSE_COUNTS[sheetIndex];
        return {
            id: `contract-${sheetIndex + 1}`,
            title,
            contractNumber: `HT-2026-${String(sheetIndex + 1).padStart(3, "0")}`,
            parties: [
                { label: "甲方", value: `${["华东", "北方", "滨海", "中原", "南方", "西部", "江南", "海河"][sheetIndex]}科技有限公司` },
                { label: "乙方", value: `${["精工", "智造", "远航", "恒信", "华通", "新源", "汇智", "启明"][sheetIndex]}设备制造有限公司` },
            ],
            clauses: Array.from({ length: clauseCount }, (_, clauseIndex) => ({
                heading: `第${clauseIndex + 1}条 ${CLAUSE_TITLES[clauseIndex % CLAUSE_TITLES.length]}`,
                paragraphs: [
                    paragraphOne,
                    `${paragraphTwo}${clauseIndex % 4 === 0 ? "双方确认本条款适用于本合同全部附件及后续补充文件。" : ""}`,
                ],
            })),
            priceTable: {
                caption: "附件一：合同价目表",
                columns: ["序号", "货物或服务名称", "数量", "单价（元）", "金额（元）"],
                widths: [7, 45, 9, 18, 21],
                rows: Array.from({ length: 41 }, (_, rowIndex) => {
                    const quantity = (rowIndex % 6) + 1;
                    const unitPrice = 118 + rowIndex * 37.5;
                    const item = ITEMS[rowIndex % ITEMS.length];
                    return [
                        String(rowIndex + 1),
                        `${item}${rowIndex % 9 === 0 ? "（含安装调试、运输及质保期内备件供应）" : ""}`,
                        String(quantity),
                        unitPrice.toFixed(2),
                        (quantity * unitPrice).toFixed(2),
                    ];
                }),
                note: "以上单价为含税价，金额以人民币结算。价目表为本合同不可分割的组成部分。",
            },
            signature: {
                heading: "签署页",
                left: ["甲方（盖章）：", "法定代表人或授权代表：", "日期：    年   月   日"],
                right: ["乙方（盖章）：", "法定代表人或授权代表：", "日期：    年   月   日"],
            },
        };
    });
