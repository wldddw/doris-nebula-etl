/**
 * Doris 标签数据检查报告生成器
 * 从 Excel 配置表生成 Python 脚本，逐个检查每个标签在 Doris 库中是否有数据
 *
 * 用法:
 *   node generate_check_report.js [选项]
 *
 * 选项:
 *   <excel_path>   指定 Excel 路径（默认 ../data/图库配置文件.xlsx）
 *   --source, -s   筛选数据源（默认 CM_DEVICE）
 *   --tag, -t      指定单个标签
 *   -o             自定义输出路径（默认 check_report_cm_device.py）
 *   --list, -l     列出所有标签
 */

/**
 * 表级 SQL 配置（与 generate_etl.js 保持一致）
 */
const TABLE_SQL_CONFIG = {
    CM_DEVICE: {
        alias: 'cd',
        from: 'cm_device cd',
        joins: [
            'left outer join rm_area ra on ra.id = cd.region_id',
            'left outer join rm_area ra1 on ra1.id = cd.leaf_region_id',
        ],
    },
};

const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const args = process.argv.slice(2);
const optionValues = new Set();
for (let i = 0; i < args.length; i++) {
    if (args[i].startsWith('-') && i + 1 < args.length && !args[i+1].startsWith('-')) {
        optionValues.add(args[i+1]);
    }
}
const positionalArgs = args.filter((a, i) => !a.startsWith('-') && !optionValues.has(a));
const excelPath = positionalArgs[0] || path.join(__dirname, '..', 'data', '图库配置文件.xlsx');
const listMode = args.includes('--list') || args.includes('-l');
let sourceIdx = args.indexOf('--source'); if (sourceIdx < 0) sourceIdx = args.indexOf('-s');
let tagIdx = args.indexOf('--tag'); if (tagIdx < 0) tagIdx = args.indexOf('-t');
const outputIdx = args.indexOf('-o');
const targetSource = sourceIdx >= 0 ? args[sourceIdx + 1] : 'CM_DEVICE';
const targetTag = tagIdx >= 0 ? args[tagIdx + 1] : null;
const outputPath = outputIdx >= 0 ? args[outputIdx + 1] : null;

const CONDITION_FIELDS = [
    { col: 12, key: 'spec_id' },
    { col: 13, key: 'network_role_id' },
    { col: 14, key: 'device_type_id' },
    { col: 15, key: 'apply_net_id' },
    { col: 16, key: 'owner_net_id' },
    { col: 17, key: 'use_type_id' },
    { col: 18, key: 'virtual_real_id' },
    { col: 19, key: 'pool_type_id' },
];

if (!fs.existsSync(excelPath)) {
    console.error(`❌ 文件不存在: ${excelPath}`);
    process.exit(1);
}

const wb = XLSX.readFile(excelPath);
const results = [];
let sourceTable = null;

for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    for (let r = 3; r < data.length; r++) {
        const row = data[r];
        if (!row || row.length < 19) continue;
        const tagName = String(row[6] || '').trim();
        const dataSource = String(row[7] || '').trim();
        if (!tagName || !dataSource) continue;
        if (targetSource && dataSource.toUpperCase() !== targetSource.toUpperCase()) continue;
        if (targetTag && tagName !== targetTag) continue;
        sourceTable = dataSource;
        const item = { name: tagName };
        for (const { col, key } of CONDITION_FIELDS) {
            const val = row[col - 1];
            if (val !== undefined && val !== null && String(val).trim() !== '') {
                const strVal = String(val).trim();
                const numMatch = strVal.match(/^(\d+)/);
                if (numMatch) item[key] = parseInt(numMatch[1], 10);
            }
        }
        results.push(item);
    }
}

if (results.length === 0) {
    console.error(`❌ 未找到匹配的数据行 (source=${targetSource}, tag=${targetTag})`);
    process.exit(1);
}

if (listMode) {
    console.log(`\n📋 数据源 [${sourceTable}] 共 ${results.length} 个标签:\n`);
    for (const item of results) {
        const conditions = Object.entries(item).filter(([k]) => k !== 'name').map(([k, v]) => `${k}=${v}`).join(', ');
        console.log(`  • ${item.name}${conditions ? ' (' + conditions + ')' : ''}`);
    }
    process.exit(0);
}

// 获取 SQL 配置
const upperSource = sourceTable.toUpperCase();
const sqlConfig = TABLE_SQL_CONFIG[upperSource] || null;
const alias = sqlConfig ? sqlConfig.alias : null;

const sourceLower = sourceTable.toLowerCase();
const outFile = outputPath || `check_report_${sourceLower}.py`;

const now = new Date();
const timeStr = `${now.getFullYear()}/${now.getMonth()+1}/${now.getDate()} ${now.getHours()}:${String(now.getMinutes()).padStart(2,'0')}`;

const lines = [];
lines.push('#!/usr/bin/env python3');
lines.push('# --*-- conding:utf-8 --*--');
lines.push(`# @Time : ${timeStr}`);
lines.push('# @Author : auto-gen by generate_check_report.js');
lines.push(`# @File : check_report_${sourceLower}.py`);
lines.push(`# @Desc : 检查每个 ${sourceTable} 标签在 Doris 库中是否有数据`);
lines.push('');
lines.push('import sys');
lines.push('from doris_to_nebula import *');
lines.push('from doris_query_helper import init_doris_pool, query_doris, close_doris_pool');
lines.push('');
lines.push('');

// 生成标签配置列表
lines.push(`check_tags_${sourceLower}=[`);
for (let i = 0; i < results.length; i++) {
    const item = results[i];
    const comma = i < results.length - 1 ? ',' : '';
    const parts = [`"name": "${item.name}"`];
    for (const [k, v] of Object.entries(item)) { if (k !== 'name') parts.push(`"${k}": ${v}`); }
    lines.push(`    {${parts.join(', ')}}${comma}`);
}
lines.push(']');
lines.push('');
lines.push('');

// 主逻辑
lines.push('def check_tags():');
lines.push('    """逐个检查每个标签在 Doris 中是否有数据"""');
lines.push('    init_doris_pool()  # 初始化 Doris 连接池');
lines.push('    results = []');
lines.push('    total = len(check_tags_' + sourceLower + ')');
lines.push('    print(f"\\n🔍 开始检查 {total} 个标签在 Doris 库中的数据情况...\\n")');
lines.push('    print("-" * 80)');
lines.push('    print(f"{"序号":>4}  {"标签名":<45} {"条件数":>4}  {"记录数":>8}  {"状态"}")');
lines.push('    print("-" * 80)');
lines.push('');
lines.push(`    for idx, dataDict in enumerate(check_tags_${sourceLower}, 1):`);

// 构建 COUNT SQL
lines.push('        # 构建 COUNT 查询 SQL');
if (sqlConfig) {
    lines.push(`        countSql = f'''select count(*) as cnt from ${sqlConfig.from}`);
    for (const j of sqlConfig.joins) {
        lines.push(`                   ${j}`);
    }
    lines.push(`                   where ${alias}.spec_id = {dataDict['spec_id']} '''`);
} else {
    lines.push(`        countSql = f'''select count(*) as cnt from ${sourceTable}`);
    lines.push(`                   where spec_id = {dataDict['spec_id']} '''`);
}

// WHERE 条件拼接
lines.push('        cond_count = 1  # spec_id 已算一个');
lines.push('        for key in ["network_role_id", "device_type_id", "apply_net_id", "owner_net_id", "use_type_id", "virtual_real_id", "pool_type_id"]:');
lines.push('            if dataDict.get(key, ""):');
if (alias) {
    lines.push(`                countSql += f" and ${alias}.{key}={dataDict[key]}"`);
} else {
    lines.push('                countSql += f" and {key}={dataDict[key]}"');
}
lines.push('                cond_count += 1');
lines.push('');

// 执行查询
lines.push('        # 执行查询');
lines.push('        try:');
lines.push('            rows = query_doris(countSql)');
lines.push('            cnt = rows[0]["cnt"] if rows else 0');
lines.push('            status = "✅ 有数据" if cnt > 0 else "❌ 无数据"');
lines.push('        except Exception as e:');
lines.push('            cnt = -1');
lines.push('            status = f"⚠️ 查询异常: {e}"');
lines.push('');
lines.push('        results.append({"name": dataDict["name"], "conditions": cond_count, "count": cnt, "status": status})');
lines.push('        print(f"{idx:>4}  {dataDict["name"]:<45} {cond_count:>4}  {cnt:>8}  {status}")');
lines.push('');
lines.push('    print("-" * 80)');
lines.push('');
lines.push('    # 汇总统计');
lines.push('    has_data = sum(1 for r in results if r["count"] > 0)');
lines.push('    no_data = sum(1 for r in results if r["count"] == 0)');
lines.push('    error = sum(1 for r in results if r["count"] < 0)');
lines.push('    print(f"\\n📊 汇总: 共 {total} 个标签, 有数据 {has_data} 个, 无数据 {no_data} 个, 异常 {error} 个")');
lines.push('');
lines.push('    # 无数据标签列表');
lines.push('    no_data_tags = [r["name"] for r in results if r["count"] == 0]');
lines.push('    if no_data_tags:');
lines.push('        print(f"\\n❌ 以下标签在 Doris 中无数据:")');
lines.push('        for tag in no_data_tags:');
lines.push('            print(f"   - {tag}")');
lines.push('');
lines.push('    return results');
lines.push('');
lines.push('');
lines.push('if __name__ == "__main__":');
lines.push('    check_tags()');

fs.writeFileSync(outFile, lines.join('\n'), 'utf-8');
console.log(`✅ 检查报告脚本已生成: ${path.resolve(outFile)}`);
console.log(`   共 ${results.length} 个图库标签`);
console.log(`   数据源表: ${sourceTable}`);
