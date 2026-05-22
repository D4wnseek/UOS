**UOS 三步操作说明**

1. 把整个 `weekly_report_delivery_lize` 文件夹复制到 `UOS`，并把两个原始数据文件也放进这个文件夹。

2. 打开终端，进入该目录后安装依赖：

```bash
cd /你的路径/weekly_report_delivery_lize
python3 -m pip install -r requirements.txt
```

3. 给启动脚本加执行权限并运行：

```bash
chmod +x run_weekly_report.sh
./run_weekly_report.sh
```

运行完成后，会在当前目录生成：

```bash
周报汇总-生成.xls
```

如果要指定输出文件名，用：

```bash
./run_weekly_report.sh ./周报汇总-测试.xls
```

补充说明：

- `UOS` 上使用 `run_weekly_report.sh`，不要用 `.bat`
- 文件夹里的 `.vendor` 是 Windows 环境依赖包，`UOS` 上按 `requirements.txt` 安装即可
- 脚本会自动识别目录里的电话和在线原始数据文件，支持 `xlsx` 和 `csv`
