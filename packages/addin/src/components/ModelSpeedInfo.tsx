import { Button, Caption1, Text, makeStyles, tokens } from "@fluentui/react-components";
import { ArrowReset20Regular } from "@fluentui/react-icons";
import { speedFor, type ModelSpeed } from "@miai/shared";
import { useI18n } from "../i18n";
import { speedLine } from "../speedText";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalXS },
  head: { display: "flex", alignItems: "center", justifyContent: "space-between", gap: tokens.spacingHorizontalS },
  value: { fontWeight: tokens.fontWeightSemibold },
  muted: { color: tokens.colorNeutralForeground3 },
});

interface Props {
  /** Den aktive endpoints adresse. */
  baseUrl: string;
  /** Modellen, der vises for: standardmodellen eller serverens første. */
  model: string;
  /** Alle gemte målinger. */
  speeds: ModelSpeed[];
  onReset: () => void;
}

/**
 * Modellens målte hastighed under Indstillinger → Modeller (#100): tokens pr. sekund og tid til
 * første ord som glidende gennemsnit over brugerens egne kørsler. Målingerne bliver på maskinen
 * og kan nulstilles her.
 */
export function ModelSpeedInfo({ baseUrl, model, speeds, onReset }: Props) {
  const { t, lang } = useI18n();
  const s = useStyles();
  const speed = speedFor(speeds, baseUrl, model);
  const line = speedLine(t, lang, speed);

  return (
    <div className={s.root} data-testid="model-speed">
      <div className={s.head}>
        <Text weight="semibold">{t("speedTitle")}</Text>
        <Button size="small" appearance="subtle" icon={<ArrowReset20Regular />} onClick={onReset} disabled={speeds.length === 0}>
          {t("speedReset")}
        </Button>
      </div>
      {line ? (
        <>
          <Caption1>
            <span className={s.value}>{line}</span>
            {speed?.speedSamples ? ` – ${t("speedSamples", { n: speed.speedSamples })}` : ""}
          </Caption1>
          {speed?.estimated && <Caption1>{t("speedEstimatedHint")}</Caption1>}
        </>
      ) : (
        <Caption1>{t("speedNone", { model })}</Caption1>
      )}
      <Caption1 className={s.muted}>{t("speedLocal")}</Caption1>
    </div>
  );
}
