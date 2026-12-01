import * as React from 'react';
import {
  makeStyles,
  mergeClasses,
  shorthands,
  Spinner,
  tokens,
  Tooltip
} from '@fluentui/react-components';
import { EyeOffRegular } from '@fluentui/react-icons';
import * as strings from 'ViewBarApplicationCustomizerStrings';

import { IViewItem } from '../models/IViewBarModels';

export interface IViewBarProps {
  views: readonly IViewItem[];
  activeViewId?: string;
}

const useStyles = makeStyles({
  bar: {
    display: 'flex',
    flexWrap: 'wrap',
    alignItems: 'center',
    gap: '6px',
    width: '100%',
    boxSizing: 'border-box',
    paddingTop: '6px',
    paddingBottom: '6px',
    paddingLeft: '20px',
    paddingRight: '20px',
    maxHeight: '76px',
    overflowY: 'auto',
    overflowX: 'hidden',
    backgroundColor: tokens.colorNeutralBackground1,
    borderBottomWidth: '1px',
    borderBottomStyle: 'solid',
    borderBottomColor: tokens.colorNeutralStrokeSubtle
  },
  pill: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px',
    height: '28px',
    boxSizing: 'border-box',
    paddingTop: '0px',
    paddingBottom: '0px',
    paddingLeft: '12px',
    paddingRight: '8px',
    borderRadius: tokens.borderRadiusCircular,
    ...shorthands.border('1px', 'solid', tokens.colorNeutralStroke2),
    backgroundColor: tokens.colorNeutralBackground2,
    color: tokens.colorNeutralForeground1,
    fontFamily: tokens.fontFamilyBase,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase200,
    fontWeight: tokens.fontWeightRegular,
    textDecorationLine: 'none',
    whiteSpace: 'nowrap',
    flexShrink: 0,
    cursor: 'pointer',
    transitionProperty: 'background-color, border-color',
    transitionDuration: '120ms',
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground2Hover,
      ...shorthands.borderColor(tokens.colorNeutralStroke1Hover),
      color: tokens.colorNeutralForeground1,
      textDecorationLine: 'none'
    },
    ':active': {
      backgroundColor: tokens.colorNeutralBackground2Pressed
    },
    ':focus-visible': {
      outlineStyle: 'solid',
      outlineWidth: '2px',
      outlineColor: tokens.colorStrokeFocus2,
      outlineOffset: '1px'
    }
  },
  pillActive: {
    backgroundColor: tokens.colorBrandBackground2,
    ...shorthands.borderColor(tokens.colorBrandStroke1),
    color: tokens.colorNeutralForeground1,
    fontWeight: tokens.fontWeightSemibold,
    ':hover': {
      backgroundColor: tokens.colorBrandBackground2Hover,
      ...shorthands.borderColor(tokens.colorBrandStroke1),
      color: tokens.colorNeutralForeground1
    }
  },
  pillHidden: {
    ...shorthands.borderStyle('dashed')
  },
  title: {
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    maxWidth: '220px'
  },
  hiddenIcon: {
    display: 'inline-flex',
    alignItems: 'center',
    color: tokens.colorNeutralForeground3
  },
  badge: {
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    minWidth: '24px',
    height: '18px',
    paddingTop: '0px',
    paddingBottom: '0px',
    paddingLeft: '5px',
    paddingRight: '5px',
    boxSizing: 'border-box',
    borderRadius: tokens.borderRadiusCircular,
    backgroundColor: tokens.colorNeutralBackground4,
    color: tokens.colorNeutralForeground2,
    fontSize: tokens.fontSizeBase100,
    fontWeight: tokens.fontWeightSemibold,
    lineHeight: '1',
    fontVariantNumeric: 'tabular-nums'
  },
  badgeActive: {
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand
  },
  badgeError: {
    backgroundColor: tokens.colorPaletteRedBackground2,
    color: tokens.colorPaletteRedForeground2
  }
});

function formatCountAriaLabel(count: number, isCapped: boolean): string {
  if (isCapped) {
    return strings.ItemsCountCappedAriaLabel;
  }
  return strings.ItemsCountAriaLabel.replace('{0}', String(count));
}

export function ViewBar(props: IViewBarProps): React.ReactElement {
  const styles = useStyles();

  return (
    <nav aria-label={strings.ViewBarAriaLabel} className={styles.bar}>
      {props.views.map((view: IViewItem): React.ReactElement => {
        const isActive: boolean = view.id === props.activeViewId;
        const pillClassName: string = mergeClasses(
          styles.pill,
          isActive && styles.pillActive,
          view.hidden && styles.pillHidden
        );
        const badgeClassName: string = mergeClasses(
          styles.badge,
          isActive && view.countStatus !== 'error' && styles.badgeActive,
          view.countStatus === 'error' && styles.badgeError
        );

        let badgeContent: React.ReactNode;
        if (view.countStatus === 'loading') {
          badgeContent = (
            <span className={badgeClassName}>
              <Spinner size="extra-tiny" aria-label={strings.CountLoadingAriaLabel} />
            </span>
          );
        } else if (view.countStatus === 'error') {
          badgeContent = (
            <Tooltip content={strings.CountErrorTooltip} relationship="description">
              <span className={badgeClassName} aria-label={strings.CountErrorTooltip}>
                !
              </span>
            </Tooltip>
          );
        } else {
          const count: number = view.count ?? 0;
          const isCapped: boolean = Boolean(view.isCapped);
          const displayCount: string = isCapped ? '100+' : String(count);
          badgeContent = (
            <span className={badgeClassName} aria-label={formatCountAriaLabel(count, isCapped)}>
              {displayCount}
            </span>
          );
        }

        return (
          <a
            key={view.id}
            href={view.navigationUrl}
            className={pillClassName}
            aria-current={isActive ? 'page' : undefined}
          >
            {view.hidden && (
              <Tooltip content={strings.HiddenViewTooltip} relationship="label">
                <span className={styles.hiddenIcon} aria-label={strings.HiddenViewTooltip}>
                  <EyeOffRegular fontSize={14} />
                </span>
              </Tooltip>
            )}
            <span className={styles.title}>{view.title}</span>
            {badgeContent}
          </a>
        );
      })}
    </nav>
  );
}
