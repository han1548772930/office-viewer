import config from './workbench-unified.playwright.config'

const server = config.webServer
if (!server || Array.isArray(server)) throw new Error('Expected a single workbench server')
export default { ...config, webServer: { ...server, command: server.command + ' --bypass-lock' } }
