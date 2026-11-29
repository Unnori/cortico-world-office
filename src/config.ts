import type { ConfigGroup, ConfigProperty } from 'cortico/core/config-schema.ts';
import type { WorldSection } from 'cortico/world.ts';

export type ConverterPreference = 'auto' | 'libreoffice' | 'office' | 'wps' | 'none';

export interface OfficeConfigSection extends WorldSection {
  enabled: boolean;
  /**
   * 额外允许读写的目录（换行、逗号或分号分隔；相对路径以工作区为基准，支持绝对路径）。
   * 默认始终允许工作区目录，以及常见的 wecom-inbox/、wechat-inbox/ 收件目录。
   */
  allowedDirs: string;
  /**
   * 老版 .doc/.ppt 静默转换与可选 PDF 导出的本地后端偏好：
   * auto（自动探测 LibreOffice → Microsoft Office COM → WPS COM）、libreoffice、office、wps 或 none。
   */
  converter: ConverterPreference;
  /** 可选：自定义 LibreOffice soffice 可执行文件路径，留空则自动探测。 */
  sofficePath: string;
}

export const OFFICE_DEFAULTS: Readonly<OfficeConfigSection> = {
  enabled: false,
  allowedDirs: '',
  converter: 'auto',
  sofficePath: '',
};

export function officeDefaults(): OfficeConfigSection {
  return { ...OFFICE_DEFAULTS };
}

export function normalizeConverterPreference(value: unknown): ConverterPreference {
  return value === 'libreoffice' || value === 'office' || value === 'wps' || value === 'none'
    ? value
    : 'auto';
}

const CONFIG_FIELDS: Record<'allowedDirs' | 'converter' | 'sofficePath', { zh: ConfigProperty; en: ConfigProperty }> = {
  allowedDirs: {
    zh: {
      type: 'string',
      title: '额外允许读写的目录',
      description: '多个目录用换行、逗号或分号分隔（支持绝对路径或相对工作区路径）。默认已覆盖工作区及 wecom-inbox/、wechat-inbox/。',
      'x-hot': true,
    },
    en: {
      type: 'string',
      title: 'Extra allowed directories',
      description: 'Directories allowed for read/write (newline, comma, or semicolon separated; absolute or workspace-relative). Workspace, wecom-inbox/, and wechat-inbox/ are covered by default.',
      'x-hot': true,
    },
  },
  converter: {
    zh: {
      type: 'string',
      title: '本地文档转换器',
      description: '用于静默转换旧版 .doc/.ppt 及导出 PDF 预览。auto 按 LibreOffice → Word/PPT COM → WPS COM 探测；none 时仅走纯文本降级并跳过 PDF。',
      enum: ['auto', 'libreoffice', 'office', 'wps', 'none'],
      'x-hot': true,
    },
    en: {
      type: 'string',
      title: 'Local document converter',
      description: 'Used to silently convert legacy .doc/.ppt and export PDF previews. auto probes LibreOffice -> Office COM -> WPS COM; none uses text fallback and skips PDF.',
      enum: ['auto', 'libreoffice', 'office', 'wps', 'none'],
      'x-hot': true,
    },
  },
  sofficePath: {
    zh: {
      type: 'string',
      title: 'LibreOffice soffice 路径（可选）',
      description: '留空时自动在 PATH 与常见安装目录探测 soffice 可执行文件。',
      'x-path': { kind: 'file' },
      'x-hot': true,
    },
    en: {
      type: 'string',
      title: 'LibreOffice soffice path (optional)',
      description: 'Leave blank to auto-detect soffice from PATH and standard install directories.',
      'x-path': { kind: 'file' },
      'x-hot': true,
    },
  },
};

export function officeConfigGroups(language = 'zh'): ConfigGroup[] {
  const isZh = language.startsWith('zh');
  return [{
    id: 'world:office:general',
    owner: 'world:office',
    schema: {
      type: 'object',
      title: isZh ? '目录边界与本地转换' : 'Allowed directories & local converter',
      properties: {
        'worlds.office.allowedDirs': isZh ? CONFIG_FIELDS.allowedDirs.zh : CONFIG_FIELDS.allowedDirs.en,
        'worlds.office.converter': isZh ? CONFIG_FIELDS.converter.zh : CONFIG_FIELDS.converter.en,
        'worlds.office.sofficePath': isZh ? CONFIG_FIELDS.sofficePath.zh : CONFIG_FIELDS.sofficePath.en,
      },
    },
  }];
}
