import { theme, type ThemeConfig } from 'antdv-next'
import type { WorkbenchTheme } from './workbench-theme-model'

/** Popup menus use their popup surface border instead of Menu's navigation divider. */
export const WORKBENCH_CONTROL_THEME = {
  components: {
    Menu: { activeBarBorderWidth: 0 },
  },
} satisfies ThemeConfig

/** Ant derives interaction colors from the same public theme. Neutral alias
 * roles consume the complete gray palette, including custom surfaces. */
export function workbenchAntTheme(value: WorkbenchTheme, darkMode: boolean): ThemeConfig {
  const gray = value.gray
  return {
    ...WORKBENCH_CONTROL_THEME,
    algorithm: darkMode ? theme.darkAlgorithm : theme.defaultAlgorithm,
    token: {
      colorPrimary: value.primary[600], colorSuccess: value.green[600], colorWarning: value.orange[500],
      colorError: value.red[500], colorInfo: value.blue[600],
      blue: value.blue[600], purple: value.purple[600], cyan: value.jiqing[600], green: value.green[600],
      magenta: value.pink[600], pink: value.pink[600], red: value.red[600], orange: value.orange[500],
      yellow: value.yellow[400], volcano: value.orange[600], geekblue: value.indigo[600], lime: value.green[400], gold: value.yellow[500],
      colorBgBase: darkMode ? gray[1000] : gray[0], colorTextBase: darkMode ? gray[0] : gray[1000],
      colorBgContainer: darkMode ? gray[800] : gray[0], colorBgElevated: darkMode ? gray[700] : gray[0],
      colorBgLayout: darkMode ? gray[900] : gray[50], colorText: darkMode ? gray[50] : gray[900],
      colorTextSecondary: darkMode ? gray[300] : gray[500], colorTextTertiary: gray[400],
      colorTextQuaternary: darkMode ? gray[500] : gray[300], colorTextDisabled: darkMode ? gray[500] : gray[300],
      colorBorder: darkMode ? gray[500] : gray[200], colorBorderSecondary: darkMode ? gray[600] : gray[100],
      colorBorderDisabled: darkMode ? gray[600] : gray[200], colorBgContainerDisabled: darkMode ? gray[700] : gray[100],
      ...(!darkMode ? {
        colorPrimaryBg: value.primary[50], colorPrimaryBgHover: value.primary[100],
        colorPrimaryBorder: value.primary[200], colorPrimaryBorderHover: value.primary[300],
        colorPrimaryHover: value.primary[500], colorPrimaryActive: value.primary[700],
        colorPrimaryText: value.primary[600], colorPrimaryTextHover: value.primary[500], colorPrimaryTextActive: value.primary[700],
      } : {}),
    },
  }
}
