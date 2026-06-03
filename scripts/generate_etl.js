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
/**
 * 表级 SQL 模板配置
 * 按需扩展：为不同数据源表配置别名、JOIN、字段列表
 */
const TABLE_SQL_CONFIG = {
    CM_DEVICE: {
        alias: 'cd',
        from: 'cm_device cd',  // 表名在前，别名在后
        joins: [
            'left outer join rm_area ra on ra.id = cd.region_id',
            'left outer join rm_area ra1 on ra1.id = cd.leaf_region_id',
        ],
        selectFields: [
            'cd.id', 'cd.name', 'cd.code', 'cd.spec_id',
            'cd.nm_ip', 'cd.nm_code', 'cd.nm_name',
            'cd.region_id', 'cd.leaf_region_id',
            'cd.network_role_id', 'cd.device_type_id',
            'cd.longitude', 'cd.latitude',
            'cd.facility_id', 'cd.tml_id', 'cd.sharding_id',
            'cd.apply_net_id', 'cd.owner_net_id',
            'ra.name as region_name', 'ra1.name as leaf_region_name',
        ],
    },
    // 其他表后续按需添加
};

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
let sourceIdx = args.indexOf('--source'); if (sourceIdx < 0) sourceIdx = args.indexOf('-s');
let tagIdx = args.indexOf('--tag'); if (tagIdx < 0) tagIdx = args.indexOf('-t');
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

// 获取当前表的 SQL 配置
const upperSource = sourceTable.toUpperCase();
const sqlConfig = TABLE_SQL_CONFIG[upperSource] || null;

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

// 根据配置生成 baseSql
if (sqlConfig) {
    lines.push(`        baseSql = f''' `);
    lines.push(`                     select`);
    lines.push(`                    ${sqlConfig.selectFields.join(',\n                    ')}`);
    lines.push(`                   from`);
    lines.push(`                   \t${sqlConfig.from}`);
    for (const j of sqlConfig.joins) {
        lines.push(`                   \t${j}`);
    }
    lines.push(`                   where`);
    lines.push(`                   \t${sqlConfig.alias}.spec_id = {dataDict['spec_id']} `);
    lines.push(`                    '''`);
} else {
    lines.push(`        baseSql = f''' `);
    lines.push(`                     select`);
    lines.push(`                   \tid,`);
    lines.push(`                   \tname,`);
    lines.push(`                   \tcode,`);
    lines.push(`                   \tspec_id,`);
    lines.push(`                   \tnm_ip,`);
    lines.push(`                   \tnm_code,`);
    lines.push(`                   \tnm_name,`);
    lines.push(`                   \tregion_id,`);
    lines.push(`                   \tleaf_region_id,`);
    lines.push(`                   \t'' as region_name,`);
    lines.push(`                   \t'' as leaf_region_name,`);
    lines.push(`                   \tnetwork_role_id,`);
    lines.push(`                   \tdevice_type_id,`);
    lines.push(`                   \tlongitude,`);
    lines.push(`                   \tlatitude,`);
    lines.push(`                   \tfacility_id,`);
    lines.push(`                   \ttml_id,`);
    lines.push(`                   \tsharding_id,`);
    lines.push(`                   \tapply_net_id,`);
    lines.push(`                   \towner_net_id`);
    lines.push(`                   from`);
    lines.push(`                   \t${sourceTable}`);
    lines.push(`                   where`);
    lines.push(`                   \tspec_id = {dataDict['spec_id']} `);
    lines.push(`                    '''`);
}

// WHERE 条件拼接
for (const field of allConditionKeys) {
    if (field === 'spec_id') continue;
    if (sqlConfig) {
        const alias = sqlConfig.alias;
        const dbField = alias + '.' + field;
        lines.push(`        if dataDict.get('${field}',''):`);
        lines.push(`            baseSql = baseSql + f''' and ${dbField}={dataDict['${field}']} '''`);
    } else {
        lines.push(`        if dataDict.get('${field}',''):`);
        lines.push(`            baseSql = baseSql + f''' and ${field}={dataDict['${field}']} '''`);
    }
}

lines.push('');
lines.push(`        insertSql = f'''insert vertex {dataDict['name']} (ID, NAME, CODE, SPEC_ID, NM_IP, NM_CODE, NM_NAME, REGION_ID, LEAF_REGION_ID, REGION_NAME, LEAF_REGION_NAME, APPLY_NET_ID, OWNER_NET_ID, NETWORK_ROLE_ID, DEVICE_TYPE_ID, LONGITUDE, LATITUDE, FACILITY_ID, TML_ID, SHARDING_ID) VALUES  '''`);
lines.push('');
lines.push(`        insertSqlValue= '''  '{id}':('{id}','{name}','{code}',{spec_id},'{nm_ip}','{nm_code}','{nm_name}','{region_id}','{leaf_region_id}','{region_name}','{leaf_region_name}','{apply_net_id}','{owner_net_id}','{network_role_id}','{device_type_id}','{longitude}','{latitude}','{facility_id}','{tml_id}','{sharding_id}')  '''`);
lines.push('');
lines.push(`        handler_data(dataDict['name'], baseSql, insertSqlValue, insertSql)`);

fs.writeFileSync(outFile, lines.join('\n'), 'utf-8');
console.log(`✅ 脚本已生成: ${path.resolve(outFile)}`);
console.log(`   共 ${results.length} 个图库标签`);
console.log(`   数据源表: ${sourceTable}`);
console.log(`   条件字段: ${allConditionKeys.join(', ')}`);
