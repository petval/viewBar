import * as React from 'react';
import {
  createDOMRenderer,
  FluentProvider,
  RendererProvider,
  Theme
} from '@fluentui/react-components';

export interface IFluentBoundaryProps {
  targetDocument: Document;
  theme: Theme;
  children?: React.ReactNode;
}

/**
 * Provides Griffel DOM renderer and Fluent v9 theme context scoped to the host document.
 */
export function FluentBoundary(props: IFluentBoundaryProps): React.ReactElement {
  const renderer = React.useMemo(
    () => createDOMRenderer(props.targetDocument),
    [props.targetDocument]
  );

  return (
    <RendererProvider renderer={renderer} targetDocument={props.targetDocument}>
      <FluentProvider theme={props.theme} targetDocument={props.targetDocument}>
        {props.children}
      </FluentProvider>
    </RendererProvider>
  );
}
