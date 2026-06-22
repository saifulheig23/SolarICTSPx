import * as React from 'react';
import { ApplicationCustomizerContext } from '@microsoft/sp-application-base';
import styles from './LeftNav.module.scss';

export interface ILeftNavProps {
  context: ApplicationCustomizerContext;
  portalUrl: string;
  departments: string[];
  siteUrl: string;
  onCollapseChange: (collapsed: boolean) => void;
}

interface ILeftNavState {
  userName: string;
  expandedDept: boolean;
  currentPath: string;
  collapsed: boolean;
}

/* Department badge config */
const DEPT_CONFIG: Record<string, { abbr: string; color: string; bg: string }> = {
  HR:                  { abbr: 'HR', color: '#fff', bg: '#0078d4' },
  IT:                  { abbr: 'IT', color: '#fff', bg: '#0078d4' },
  Finance:             { abbr: 'FN', color: '#fff', bg: '#8764b8' },
  Commercial:          { abbr: 'CM', color: '#fff', bg: '#107c10' },
  'Engineering & Ops': { abbr: 'OP', color: '#fff', bg: '#d83b01' },
  'R&D':               { abbr: 'RD', color: '#fff', bg: '#00b294' },
};

/* Top-level nav items */
const TOP_NAV = [
  { label: 'Home',                  icon: '⊞',  url: '/' },
  { label: 'Our Company',           icon: '🏢', url: '/sites/intranet/company' },
];

const BOTTOM_NAV = [
  { label: 'Projects',              icon: '📊', url: '/sites/intranet/projects' },
  { label: 'Policies & Procedures', icon: '📋', url: '/sites/intranet/policies' },
  { label: 'Employee Services',     icon: '👤', url: '/sites/intranet/employees' },
  { label: 'Helpdesk',              icon: '🎫', url: '/sites/it/helpdesk' },
  { label: 'Recycle bin',           icon: '🗑️', url: '/sites/intranet/_layouts/15/RecycleBin.aspx' },
];

export default class LeftNav extends React.Component<ILeftNavProps, ILeftNavState> {
  constructor(props: ILeftNavProps) {
    super(props);
    this.state = {
      userName: '',
      expandedDept: true,
      currentPath: window.location.pathname,
      collapsed: false,
    };
  }

  public componentDidMount(): void {
    const user = this.props.context.pageContext.user;
    this.setState({ userName: user.displayName || '' });
  }

  private _toggleCollapse(): void {
    const next = !this.state.collapsed;
    this.setState({ collapsed: next });
    this.props.onCollapseChange(next);
  }

  private _isActive(url: string): boolean {
    return this.state.currentPath.toLowerCase().indexOf(url.toLowerCase()) === 0;
  }

  public render(): React.ReactElement<ILeftNavProps> {
    const { departments } = this.props;
    const { expandedDept, collapsed } = this.state;

    return (
      <nav
        className={styles.nav + (collapsed ? ' ' + styles.collapsed : '')}
        role="navigation"
        aria-label="Solar ICT site navigation"
      >
        {/* ── Logo ── */}
        <div className={styles.logoRow}>
          <div className={styles.logoIcon}>☀️</div>
          {!collapsed && <span className={styles.logoText}>SolarICT</span>}
          <button
            className={styles.collapseBtn}
            onClick={() => this._toggleCollapse()}
            title={collapsed ? 'Expand' : 'Collapse'}
          >
            {collapsed ? '›' : '‹'}
          </button>
        </div>

        {/* ── Top nav ── */}
        {TOP_NAV.map(item => (
          <a
            key={item.url}
            href={item.url}
            className={styles.navItem + (this._isActive(item.url) ? ' ' + styles.active : '')}
            title={collapsed ? item.label : undefined}
          >
            <span className={styles.icon}>{item.icon}</span>
            {!collapsed && <span>{item.label}</span>}
          </a>
        ))}

        {/* ── Departments ── */}
        <button
          className={styles.navItem + ' ' + styles.deptHeader}
          onClick={() => this.setState(p => ({ expandedDept: !p.expandedDept }))}
          title={collapsed ? 'Departments' : undefined}
        >
          <span className={styles.icon}>📂</span>
          {!collapsed && (
            <>
              <span className={styles.deptLabel}>Departments</span>
              <span className={styles.chevron}>{expandedDept ? '▾' : '▸'}</span>
            </>
          )}
        </button>

        {expandedDept && departments.map(dept => {
          const cfg = DEPT_CONFIG[dept] || { abbr: dept.substring(0, 2).toUpperCase(), color: '#fff', bg: '#666' };
          return (
            <a
              key={dept}
              href={'/sites/' + dept.toLowerCase().replace(/[^a-z0-9]/g, '')}
              className={styles.deptItem}
              title={collapsed ? dept : undefined}
            >
              <span
                className={styles.deptBadge}
                style={{ background: cfg.bg, color: cfg.color }}
              >
                {cfg.abbr}
              </span>
              {!collapsed && <span className={styles.deptName}>{dept}</span>}
            </a>
          );
        })}

        {/* ── Bottom nav ── */}
        <div className={styles.bottomNav}>
          {BOTTOM_NAV.map(item => (
            <a
              key={item.url}
              href={item.url}
              className={styles.navItem + (this._isActive(item.url) ? ' ' + styles.active : '')}
              title={collapsed ? item.label : undefined}
            >
              <span className={styles.icon}>{item.icon}</span>
              {!collapsed && <span>{item.label}</span>}
            </a>
          ))}

          {/* Edit link — shown for site owners */}
          <a href={this.props.siteUrl + '?Mode=Edit'} className={styles.navItem} title={collapsed ? 'Edit' : undefined}>
            <span className={styles.icon}>✏️</span>
            {!collapsed && <span>Edit</span>}
          </a>
        </div>
      </nav>
    );
  }
}
