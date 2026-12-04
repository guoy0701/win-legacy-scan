// Node 服务里查进程（合成样例）：不少 npm 包在 Windows 上就是这么调 wmic 的
const { execSync } = require('child_process');
const out = execSync('wmic process where name="node.exe" get processid,commandline').toString();
console.log(out);
