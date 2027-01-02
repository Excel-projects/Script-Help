import * as React from "react";
import { Tab, TabList } from "@fluentui/react-components";
import { useStyles } from "./styles";

export type View = "worksheets" | "data" | "formulas" | "help";

export function Navigation({
  view,
  onViewChange,
}: {
  view: View;
  onViewChange: (view: View) => void;
}): React.JSX.Element {
  const styles = useStyles();

  return (
    <TabList
      className={styles.navigation}
      aria-label="Script Tools features"
      selectedValue={view}
      onTabSelect={(_, data) => {
        if (
          data.value === "worksheets" ||
          data.value === "data" ||
          data.value === "formulas" ||
          data.value === "help"
        ) {
          onViewChange(data.value);
        }
      }}
    >
      <Tab className={styles.navigationTab} value="data">
        Transform
      </Tab>
      <Tab className={styles.navigationTab} value="formulas">
        Script
      </Tab>
      <Tab className={styles.navigationTab} value="worksheets">
        Manage
      </Tab>
      <Tab className={styles.navigationTab} value="help">
        Help
      </Tab>
    </TabList>
  );
}
