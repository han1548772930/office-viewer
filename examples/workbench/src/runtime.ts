import { FOffice, OfficeStudio } from '@office-studio/office-studio'
import { workspaceUnitLink } from './workspace-unit-route'

export const studio = new OfficeStudio({ bindServerIdentityOnFirstLogin: true,
  ole: { getLink: (unitId, type) => workspaceUnitLink(window.location.href, unitId, type) } })
export const officeAPI = FOffice.newAPI(studio)

if (import.meta.hot) import.meta.hot.dispose(() => studio.dispose())

