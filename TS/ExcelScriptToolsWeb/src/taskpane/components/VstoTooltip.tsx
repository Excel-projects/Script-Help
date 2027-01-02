import * as React from "react";
import { Text, Tooltip } from "@fluentui/react-components";

export function VstoTooltip({
  title,
  description,
  children,
}: {
  title: string;
  description: string;
  children: React.ReactElement;
}): React.JSX.Element {
  return (
    <Tooltip
      content={
        <>
          <Text weight="semibold">{title}</Text>
          <br />
          {description}
        </>
      }
      relationship="description"
    >
      {children}
    </Tooltip>
  );
}
