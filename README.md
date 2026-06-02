# Claude Skills

个人 Claude Skill 仓库，存放自定义技能文件。

## Skills 列表

| Skill | 功能 |
|---|---|
| [game-asset-upgrade-table](./skills/game-asset-upgrade-table/) | 游戏美术资源升级对照表生成，读取老游戏截图 + 期望效果图，自动生成标准化 xlsx |

## 使用方式

将 `skills/<skill-name>/` 目录复制到 Claude 本地 skills 插件目录，并在 `manifest.json` 中注册即可。
