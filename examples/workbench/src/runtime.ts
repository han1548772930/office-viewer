import { FOffice, OfficeStudio } from '@office-studio/office-studio'
import { workspaceUnitLink } from './workspace-unit-route'
import { createWorkbenchPdfOcr } from './pdf-ocr-service'

export const studio = new OfficeStudio({ bindServerIdentityOnFirstLogin: true, pdfOcrFactory: createWorkbenchPdfOcr,
  pdfEditor: { commandRecording: new URL(window.location.href).searchParams.get('pdfRecording') === '1',
    mobileNavigation: new URL(window.location.href).searchParams.get('pdfNavigation') === 'mobile' },
  ole: { getLink: (unitId, type) => workspaceUnitLink(window.location.href, unitId, type) } })
export const officeAPI = FOffice.newAPI(studio)

if (import.meta.hot) import.meta.hot.dispose(() => studio.dispose())

