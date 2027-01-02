import * as React from "react";
import { Button, Dropdown, Input, Option, Spinner, Text } from "@fluentui/react-components";
import { CopyRegular, PlayRegular } from "@fluentui/react-icons";
import type { ScriptOption } from "../scriptGenerators";
import { highlightScript } from "../syntaxHighlighting";
import { VstoTooltip } from "./VstoTooltip";
import { useStyles } from "./styles";

export type ScriptOptionItem = { label: string; value: ScriptOption };

export function ScriptSection({
  options,
  selectedFormula,
  generatedScript,
  generatedScriptOption,
  tableAlias,
  working,
  busy,
  onFormulaChange,
  onTableAliasChange,
  onGenerate,
  onCopy,
}: {
  options: ScriptOptionItem[];
  selectedFormula: ScriptOption | undefined;
  generatedScript: string;
  generatedScriptOption: ScriptOption | undefined;
  tableAlias: string;
  working: boolean;
  busy: boolean;
  onFormulaChange: (option: ScriptOption | undefined) => void;
  onTableAliasChange: (alias: string) => void;
  onGenerate: (option: ScriptOption, label: string) => void;
  onCopy: () => void;
}): React.JSX.Element {
  const styles = useStyles();
  const selectedOption = options.find((option) => option.value === selectedFormula);

  return (
    <section className={styles.section} aria-label="Script and formula generation">
      <Text className={styles.hint}>
        Select a cell in an Excel table, choose a script type, then generate it. Output is shown
        here and does not change the workbook. For update and merge scripts, mark key columns with a
        WHERE prefix or replace the TODO match-key placeholder before running the script.
      </Text>
      <div className={styles.formulaSelectionRow}>
        <Dropdown
          className={styles.formulaDropdown}
          aria-label="Script type"
          placeholder="Select a script type"
          value={selectedOption?.label ?? ""}
          selectedOptions={selectedFormula ? [selectedFormula] : []}
          onOptionSelect={(_, data) => {
            onFormulaChange(options.find((option) => option.value === data.optionValue)?.value);
          }}
          disabled={working || options.length === 0}
        >
          {options.map((option) => (
            <Option key={option.value} value={option.value}>
              {option.label}
            </Option>
          ))}
        </Dropdown>
        <VstoTooltip
          title="Table Alias"
          description="Used as the table name in generated scripts. Start with a letter or underscore and use only letters, numbers, and underscores."
        >
          <Input
            className={styles.tableAliasInput}
            aria-label="Table alias"
            value={tableAlias}
            onChange={(_, data) => onTableAliasChange(data.value)}
            placeholder="Table alias"
            disabled={working}
          />
        </VstoTooltip>
        <Button
          appearance="primary"
          icon={<PlayRegular />}
          disabled={working || !selectedOption}
          onClick={() => {
            if (selectedOption) onGenerate(selectedOption.value, selectedOption.label);
          }}
        >
          Generate
        </Button>
      </div>
      {busy && <Spinner label="Generating script" />}
      {generatedScript && (
        <div className={styles.scriptResult}>
          <div className={styles.scriptActions}>
            <Button icon={<CopyRegular />} disabled={working} onClick={onCopy}>
              Copy
            </Button>
          </div>
          <pre className={styles.scriptPreview}>
            {highlightScript(generatedScript, generatedScriptOption).map((token, index) => (
              <span key={index} style={token.color ? { color: token.color } : undefined}>
                {token.text}
              </span>
            ))}
          </pre>
        </div>
      )}
    </section>
  );
}
