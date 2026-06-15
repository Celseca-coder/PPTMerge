# PPT合并脚本简介
## Abstract
本人比较懒，不想手动合并，于是写了个脚本
## Method
**操作系统:** Windows
(linux或mac的请自行添加ww)
**具体方法**
1. 初始化`python3.9`环境
```python
conda create -n ppt_merge python=3.9 -y
```
2. 激活环境，运行以下命令安装相应python库
```python
pip install python-office -i https://mirrors.aliyun.com/pypi/simple/
pip install pywin32
```
3. 将待合并PPT放入一个指定文件夹里
4. 指定输出文件名
5. 一键生成pdf