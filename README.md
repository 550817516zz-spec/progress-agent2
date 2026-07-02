# 运行指南（第一次跑项目，照着做就行）

## 第一步：把这4个文件放进一个文件夹

确保文件夹结构长这样：

```
agent_project/
├── main.py
├── requirements.txt
├── .env.example
└── static/
    └── index.html
```

## 第二步：填入你的 API Key

1. 把 `.env.example` 这个文件改名成 `.env`（去掉 `.example`）
2. 用记事本打开 `.env`，把里面的 `把你的key粘贴到这里` 替换成你刚才在 DeepSeek 官网申请的那串 `sk-xxxx` 开头的key
3. 保存

## 第三步：用 PyCharm 打开这个文件夹

1. 打开 PyCharm → File → Open → 选中 `agent_project` 这个文件夹
2. 打开 PyCharm 下方的 Terminal（终端），会自动定位到这个文件夹

## 第四步：安装依赖（只需要做一次）

在 PyCharm 的终端里输入：

```
pip install -r requirements.txt
```

回车，等它跑完（可能要1-2分钟）。如果报错，把报错内容发给我。

## 第五步：启动项目

在终端继续输入：

```
uvicorn main:app --reload
```

看到类似这样的提示就说明成功了：

```
Uvicorn running on http://127.0.0.1:8000
```

## 第六步：打开浏览器

打开浏览器，访问：

```
http://127.0.0.1:8000
```

你会看到一个网页，里面有个输入框，粘贴你这周做的事情，点"生成报告"按钮就行。

---

## 如果出错了怎么办

- 提示 `command not found: uvicorn` → 说明依赖没装成功，回到第四步重新装一次
- 网页打开是空白或报错 → 看一下终端有没有红色报错文字，截图发给我
- 生成报告时显示"调用AI失败" → 大概率是 `.env` 里的 key 没填对，或者 DeepSeek 账户欠费/没绑定支付方式
