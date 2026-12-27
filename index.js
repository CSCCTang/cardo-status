// cardo-status 的 Host 半：把包内 skill 注册到 ctx.skills。
// 依据《dsh 插件开发标准（现行版）》5.1、6.1。
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

import { PanelServer } from './panel/server.js'

export const name = 'cardo-status'
export const inject = ['skills', 'commands']

const skillDir = join(dirname(fileURLToPath(import.meta.url)), 'skills', 'cardo-status')

function skillBody(raw) {
  // 去掉 YAML frontmatter：模型侧只接正文
  return raw.replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n/, '')
}

/** 面板服务在 profile 里只有一个实例 */
const PANEL = Symbol.for('cardo-status.panel')

export function apply(ctx) {
  ctx.skills.register({
    name: 'cardo-status',
    description: "Cardo 现状分析流水线：材料归集、齐套检查、事实抽取与《现状分析报告》成文。",
    whenToUse: "用户要基于现状底稿与项目资料产出《现状分析报告》《输入材料补齐确认单》《数据缺口清单》时使用。",
    source: 'custom',
    content: skillBody(readFileSync(join(skillDir, 'SKILL.md'), 'utf8')),
    resourceBase: { kind: 'directory', path: skillDir },
  })
  // ---- 前端面板（只监听 127.0.0.1；起不来不影响 skill，只是没有入口）----
  ctx.effect(async () => {
    const panel = new PanelServer({ pkgName: 'cardo-status', label: 'Cardo 现状分析' })
    try {
      await panel.start()
      globalThis[PANEL] = panel
      ctx.logger?.info?.('[cardo-status] 面板已启动：' + panel.origin())
    } catch (error) {
      ctx.logger?.warn?.('[cardo-status] 面板未能启动：' + (error?.message ?? error))
    }
    return async () => {
      if (globalThis[PANEL] === panel) globalThis[PANEL] = undefined
      await panel.stop()
    }
  }, 'cardo-status: panel')

  // ---- slash 命令：/pkgname 打开面板（照 tcsensen）----
  ctx.effect(() => ctx.commands.register({
    name: 'cardo-status',
    description: '打开 现状分析 前端面板（只监听 127.0.0.1，链接 15 分钟内有效）',
    handler: async () => {
      const panel = globalThis[PANEL]
      if (panel === undefined) {
        return { kind: 'error', text: '现状分析 面板未启动（可能是端口占用）。插件本身可用，请用 skill 直接跑流水线。' }
      }
      const link = panel.issue()
      return {
        kind: 'success',
        text: [
          '现状分析 面板已生成（15 分钟内有效）：',
          '',
          `[打开 现状分析 面板](${link})`,
          '',
          '令牌只用于本次面板会话，不会被记录或转发。',
        ].join('\n'),
      }
    },
  }), 'cardo-status: command')

}
