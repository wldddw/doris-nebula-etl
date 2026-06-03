/**
 * ETL 脚本执行器
 * 生成并运行 Python ETL/检查报告脚本
 * 
 * 用法:
 *   node run_etl.js <command> [选项]
 * 
 * 命令:
 *   etl <tag>      生成并运行指定标签的 ETL 导入脚本
 *   check [tag]    生成并运行数据检查报告（可选指定标签）
 *   list           列出所有标签
 * 
 * 选项:
 *   --runtime <path>   指定 Python 运行时目录（含 doris_to_nebula.py）
 *                      默认: 环境变量 DORIS_ETL_RUNTIME 或自动检测
 *   --dry-run          只生成脚本，不执行
 *   --source <name>    数据源表名（默认 CM_DEVICE）
 * 
 * 环境变量:
 *   DORIS_ETL_RUNTIME  Python 运行时目录路径
 */

const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');

const SCRIPTS_DIR = __dirname;
const SKILL_DIR = path.join(SCRIPTS_DIR, '..');
const DATA_DIR = path.join(SKILL_DIR, 'data');

const args = process.argv.slice(2);
const command = args[0] || 'list';

const dryRun = args.includes('--dry-run');
const runtimeIdx = args.indexOf('--runtime');
const sourceIdx = args.indexOf('--source');
const runtimeDir = runtimeIdx >= 0 ? args[runtimeIdx + 1] : (process.env.DORIS_ETL_RUNTIME || null);
const sourceName = sourceIdx >= 0 ? args[sourceIdx + 1] : 'CM_DEVICE';

function findRuntimeDir() {
    if (runtimeDir && fs.existsSync(path.join(runtimeDir, 'doris_to_nebula.py'))) {
        return runtimeDir;
    }
    // 自动检测常见路径
    const candidates = [
        'D:\\产品材料\\一张图文档\\图库导入\\dtc-data-etl-tool-product-master\\dtc-data-etl-tool-product\\doris-nebula-python\\doris-to-nebula',
        path.join(process.env.USERPROFILE || '', 'doris-to-nebula'),
    ];
    for (const dir of candidates) {
        if (fs.existsSync(path.join(dir, 'doris_to_nebula.py'))) {
            return dir;
        }
    }
    return null;
}

function runCommand(cmd) {
    console.log(`\n🚀 执行: ${cmd}\n`);
    try {
        const output = execSync(cmd, { encoding: 'utf-8', timeout: 600000, maxBuffer: 50 * 1024 * 1024 });
        if (output) console.log(output);
        return true;
    } catch (e) {
        console.error(`❌ 执行失败: ${e.message}`);
        if (e.stdout) console.log(e.stdout);
        if (e.stderr) console.error(e.stderr);
        return false;
    }
}

if (command === 'list') {
    execSync(`node "${path.join(SCRIPTS_DIR, 'generate_etl.js')}" --list`, { stdio: 'inherit' });
    process.exit(0);
}

if (command === 'etl') {
    const tag = args[1];
    if (!tag) {
        console.error('❌ 请指定标签名，例如: node run_etl.js etl TAG_CM_DEVICE_ROUTER');
        process.exit(1);
    }
    
    const outFile = path.join(SKILL_DIR, '..', '..', 'workspace', `hanler_${tag.toLowerCase().replace('tag_cm_device_', '')}.py`);
    
    // 生成脚本
    console.log(`📝 生成 ETL 脚本: ${tag}`);
    const genCmd = `node "${path.join(SCRIPTS_DIR, 'generate_etl.js')}" --tag ${tag} --source ${sourceName} -o "${outFile}"`;
    execSync(genCmd, { stdio: 'inherit' });
    
    if (dryRun) {
        console.log(`\n📄 脚本已生成（dry-run 模式，未执行）: ${outFile}`);
        process.exit(0);
    }
    
    // 检查运行时目录
    const rtDir = findRuntimeDir();
    if (!rtDir) {
        console.error('❌ 找不到 doris_to_nebula.py 运行时目录');
        console.error('   请设置环境变量 DORIS_ETL_RUNTIME 或使用 --runtime 参数');
        console.error(`\n📄 脚本已生成: ${outFile}`);
        process.exit(1);
    }
    
    // 复制辅助模块到运行时目录
    const helperSrc = path.join(SCRIPTS_DIR, 'doris_query_helper.py');
    // 复制生成的脚本到运行时目录执行
    const runFile = path.join(rtDir, path.basename(outFile));
    fs.copyFileSync(outFile, runFile);
    console.log(`📂 运行时目录: ${rtDir}`);
    
    // 执行
    const pyCmd = `cd "${rtDir}" && python "${path.basename(runFile)}"`;
    const success = runCommand(pyCmd);
    
    // 清理
    try { fs.unlinkSync(runFile); } catch {}
    process.exit(success ? 0 : 1);
}

if (command === 'check') {
    const tag = args[1] || null;
    const outFile = path.join(SKILL_DIR, '..', '..', 'workspace', tag ? `check_${tag.toLowerCase().replace('tag_cm_device_', '')}.py` : 'check_report_cm_device.py');
    
    // 生成脚本
    console.log(`📝 生成检查报告脚本${tag ? ': ' + tag : ''}`);
    let genCmd = `node "${path.join(SCRIPTS_DIR, 'generate_check_report.js')}" --source ${sourceName} -o "${outFile}"`;
    if (tag) genCmd += ` --tag ${tag}`;
    execSync(genCmd, { stdio: 'inherit' });
    
    if (dryRun) {
        console.log(`\n📄 脚本已生成（dry-run 模式，未执行）: ${outFile}`);
        process.exit(0);
    }
    
    // 检查运行时目录
    const rtDir = findRuntimeDir();
    if (!rtDir) {
        console.error('❌ 找不到 doris_to_nebula.py 运行时目录');
        console.error('   请设置环境变量 DORIS_ETL_RUNTIME 或使用 --runtime 参数');
        console.error(`\n📄 脚本已生成: ${outFile}`);
        process.exit(1);
    }
    
    // 复制辅助模块和脚本到运行时目录
    const helperSrc = path.join(SCRIPTS_DIR, 'doris_query_helper.py');
    const helperDst = path.join(rtDir, 'doris_query_helper.py');
    fs.copyFileSync(helperSrc, helperDst);
    const runFile = path.join(rtDir, path.basename(outFile));
    fs.copyFileSync(outFile, runFile);
    console.log(`📂 运行时目录: ${rtDir}`);
    
    // 执行
    const pyCmd = `cd "${rtDir}" && python "${path.basename(runFile)}"`;
    const success = runCommand(pyCmd);
    
    // 清理
    try { fs.unlinkSync(runFile); } catch {}
    try { fs.unlinkSync(helperDst); } catch {}
    process.exit(success ? 0 : 1);
}

console.error(`❌ 未知命令: ${command}`);
console.error('可用命令: etl <tag> | check [tag] | list');
process.exit(1);
