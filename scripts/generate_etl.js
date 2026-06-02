/**
 * Doris → NebulaGraph ETL 脚本生成器 (Node.js 版)
 * 从 Excel 配置表自动生成 Python ETL 脚本
 * 
 * 默认数据源: 同目录下的 图库配置文件.xlsx
 * 
 * 用法:
 *   node generate_etl.js                                    # 使用默认Excel
 *   node generate_etl.js <excel_path> [--source CM_DEVICE] [--tag TAG_XXX] [-o output.py] [--list]
 */
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const args = process.argv.slice(2);
// 位置参数：不以 - 开头，且不是某个选项的值
const optionValues = new Set();
for (let i = 0; i < args.length; i++) {
    if (args[i].startsWith('-') && i + 1 < args.length && !args[i+1].startsWith('-')) {
        optionValues.add(args[i+1]);
    }
}
const positionalArgs = args.filter((a, i) => !a.startsWith('-') && !optionValues.has(a));
const excelPath = positionalArgs[0] || path.join(__dirname, '..', 'data', '图库配置文件.xlsx');
const listMode = args.includes('--list');
const sourceIdx = args.indexOf('--source');
const tagIdx = args.indexOf('--tag');
const outputIdx = args.indexOf('-o');
const targetSource = sourceIdx >= 0 ? args[sourceIdx + 1] : 'CM_DEVICE';
const targetTag = tagIdx >= 0 ? args[tagIdx + 1] : null;
const outputPath = outputIdx >= 0 ? args[outputIdx + 1] : null;

// 条件字段定义 (1-indexed列号, 字段名)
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

// 生成 Python 脚本
const now = new Date();
const timeStr = `${now.getFullYear()}/${now.getMonth()+1}/${now.getDate()} ${now.getHours()}:${String(now.getMinutes()).padStart(2,'0')}`;
const sourceLower = sourceTable.toLowerCase();
const outFile = outputPath || `hanler_${sourceLower}.py`;

const allConditionKeys = [];
const seenKeys = new Set();
for (const item of results) {
    for (const k of Object.keys(item)) {
        if (k !== 'name' && !seenKeys.has(k)) { allConditionKeys.push(k); seenKeys.add(k); }
    }
}

const lines = [];
lines.push('#!/usr/bin/env python3');
lines.push('# --*-- conding:utf-8 --*--');
lines.push(`# @Time : ${timeStr}`);
lines.push('# @Author : auto-gen');
lines.push(`# @File : hanler_${sourceLower}.py`);
lines.push('');
lines.push('from doris_to_nebula import  *');
lines.push('');
lines.push(`model_vertex_${sourceLower}=[`);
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
lines.push('if __name__ == "__main__":');
lines.push('    init_nebula_pool() ##初始化');
lines.push(`    for dataDict in model_vertex_${sourceLower}:`);
lines.push(`        baseSql = f''' 
                     select
                   	id,
                   	name,
                   	code,
                   	spec_id,
                   	nm_ip,
                   	nm_code,
                   	nm_name,
                   	region_id,
                   	leaf_region_id,
                   	'' as region_name,
                   	'' as leaf_region_name,
                   	network_role_id,
                   	device_type_id,
                   	longitude,
                   	latitude,
                   	facility_id,
                   	tml_id,
                   	sharding_id
                   from
                   	CM_DEVICE
                   where
                   	spec_id = {dataDict['spec_id']} 
                    '''`);
for (const field of allConditionKeys) {
    if (field === 'spec_id') continue;
    lines.push(`        if dataDict.get('${field}',''):`);
    lines.push(`            baseSql = baseSql + f''' and ${field}={dataDict['${field}']} '''`);
}
lines.push('');
lines.push(`        insertSql = f'''insert vertex {dataDict['name']} (ID, NAME, CODE, SPEC_ID, NM_IP, NM_CODE, NM_NAME, REGION_ID, LEAF_REGION_ID, REGION_NAME, LEAF_REGION_NAME,NETWORK_ROLE_ID, DEVICE_TYPE_ID, LONGITUDE, LATITUDE, FACILITY_ID, TML_ID, SHARDING_ID) VALUES  '''`);
lines.push('');
lines.push(`        insertSqlValue= '''  '{id}':('{id}','{name}','{code}',{spec_id},'{nm_ip}','{nm_code}','{nm_name}','{region_id}','{leaf_region_id}','{region_name}','{leaf_region_name}','{network_role_id}','{device_type_id}','{longitude}','{latitude}','{facility_id}','{tml_id}','{sharding_id}')  '''`);
lines.push('');
lines.push(`        handler_data(dataDict['name'], baseSql, insertSqlValue, insertSql)`);

fs.writeFileSync(outFile, lines.join('\n'), 'utf-8');
console.log(`✅ 脚本已生成: ${path.resolve(outFile)}`);
console.log(`   共 ${results.length} 个图库标签`);
console.log(`   数据源表: ${sourceTable}`);
console.log(`   条件字段: ${allConditionKeys.join(', ')}`);
