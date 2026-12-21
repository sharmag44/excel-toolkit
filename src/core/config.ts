import type { ToolkitConfig } from "./types.js";

const DEFAULT_CONFIG: ToolkitConfig = {
  security: {
    maxFileSize: 50 * 1024 * 1024, // 50 MB
    maxUncompressedSize: 500 * 1024 * 1024, // 500 MB
    maxRows: 500_000,
    maxColumns: 500,
    sanitizeCsvFormulas: true,
  },
};

let currentConfig: ToolkitConfig = {
  security: { ...DEFAULT_CONFIG.security },
};

export function configure(partial: { security?: Partial<ToolkitConfig["security"]> }): ToolkitConfig {
  if (partial.security) {
    currentConfig = {
      ...currentConfig,
      security: {
        ...currentConfig.security,
        ...partial.security,
      },
    };
  }
  return getConfig();
}

export function getConfig(): ToolkitConfig {
  return {
    security: { ...currentConfig.security },
  };
}

export function resetConfig(): void {
  currentConfig = {
    security: { ...DEFAULT_CONFIG.security },
  };
}
