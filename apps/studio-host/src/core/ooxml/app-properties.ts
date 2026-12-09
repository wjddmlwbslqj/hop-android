import { escapeXml } from '../docx/xml';

/**
 * One builder for `docProps/app.xml` so the Word, Excel and PowerPoint exporters describe the producing
 * application identically (`HOP`, plus HOP's own version). The version string is NOT an Office build number:
 * ECMA-376 only asks for the form `XX.YYYY`, so HOP `0.5.4` is written as `00.0504`.
 */

const APP_NAME = 'HOP';
const EXTENDED_PROPERTIES_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';

export interface AppPropertiesExtras {
  /** Presentations only: `<Slides>`. */
  slides?: number;
}

/** `0.5.4` -> `00.0504` (`XX.YYYY`); null when the version is unknown or not `major.minor.patch`. */
export function formatAppVersion(version: string | undefined): string | null {
  const match = /^(\d{1,2})\.(\d{1,2})(?:\.(\d{1,2}))?/.exec(version ?? '');
  if (!match) return null;
  const pad = (value: string | undefined) => (value ?? '0').padStart(2, '0');
  return `${pad(match[1])}.${pad(match[2])}${pad(match[3])}`;
}

function currentHopVersion(): string | undefined {
  return typeof __HOP_VERSION__ === 'string' ? __HOP_VERSION__ : undefined;
}

export function buildAppPropertiesXml(extras: AppPropertiesExtras = {}, version: string | undefined = currentHopVersion()): string {
  const appVersion = formatAppVersion(version);
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<Properties xmlns="${EXTENDED_PROPERTIES_NS}">` +
    `<Application>${escapeXml(APP_NAME)}</Application>` +
    (extras.slides !== undefined ? `<Slides>${Math.max(0, Math.trunc(extras.slides))}</Slides>` : '') +
    (appVersion ? `<AppVersion>${appVersion}</AppVersion>` : '') +
    '</Properties>'
  );
}
