import type { T } from "./i18n";

/**
 * Oversætter en fejl fra motoren til en forståelig overskrift (da/en) ud fra koden og HTTP-status (#3).
 * Motorens egen besked vises som detalje, fordi den indeholder fx adresse eller serverens svar.
 */
export function describeError(t: T, code?: string, status?: number): string | undefined {
  switch (code) {
    case "UPSTREAM_HTTP":
      if (status === 401 || status === 403) return t("err_auth");
      if (status === 404) return t("err_notFound");
      if (status === 413) return t("err_context");
      if (status === 429) return t("err_rateLimit");
      if (status && status >= 500) return t("err_server");
      return t("err_http");
    case "UPSTREAM_UNREACHABLE":
      return t("err_unreachable");
    case "UPSTREAM_TIMEOUT":
      return t("err_timeout");
    case "LNA_BLOCKED":
      return t("lnaTitle");
    case "UPSTREAM_PROTOCOL":
      return t("err_protocol");
    case "NO_MODEL":
      return t("err_noModel");
    case "POLICY":
      return t("err_policy");
    case "CONTEXT_OVERFLOW":
      return t("err_context");
    case "NO_VISION":
      return t("err_noVision");
    default:
      return undefined;
  }
}
