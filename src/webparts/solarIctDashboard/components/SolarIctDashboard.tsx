import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from './SolarIctDashboard.module.scss';

export interface ISolarIctDashboardProps {
  title: string;
  portalUrl: string;
  showWelcome: boolean;
  departments: string[];
  context: WebPartContext;
  isDarkTheme: boolean;
  userDisplayName: string;
}

/* ══════════════════════════════════════════════
   Mock data — replace with SP list/Graph calls
══════════════════════════════════════════════ */

const ANNOUNCEMENTS = [
  { title: 'System Maintenance on Sunday', date: 'May 10', icon: '⚙️' },
  { title: 'New HR Policy Updates',        date: 'May 08', icon: '📋' },
  { title: 'Quarterly Town Hall – May 20', date: 'May 05', icon: '🎙️' },
];

const QUICK_LINKS = [
  { label: 'Company Directory', icon: '👥', url: '/sites/intranet/people' },
  { label: 'Org Chart',         icon: '🗂️', url: '/sites/hr/orgchart' },
  { label: 'Policies',          icon: '🛡️', url: '/sites/intranet/policies' },
  { label: 'Forms Center',      icon: '📝', url: '/sites/intranet/forms' },
  { label: 'IT Helpdesk',       icon: '🎫', url: '/sites/it/helpdesk' },
];

const EMPLOYEES = [
  { name: 'Alice Johnson',  title: 'HR Manager',           initials: 'AJ', color: '#0078d4' },
  { name: 'Michael Chen',   title: 'IT Developer',         initials: 'MC', color: '#107c10' },
  { name: 'Priya Sharma',   title: 'Commercial Manager',   initials: 'PS', color: '#d83b01' },
  { name: 'David Williams', title: 'Operations Manager',   initials: 'DW', color: '#8764b8' },
];

const LEAVE_REQUESTS = [
  { name: 'John Doe',     type: 'Annual Leave',  dates: 'May 15 – May 20', status: 'Approved',    statusColor: '#107c10' },
  { name: 'Sarah Ahmed',  type: 'Medical Leave', dates: 'May 12 – May 14', status: 'Pending',     statusColor: '#d83b01' },
  { name: 'James Wilson', type: 'Annual Leave',  dates: 'May 22 – May 24', status: 'Approved',    statusColor: '#107c10' },
];

const HELPDESK_TICKETS = [
  { id: '#INC-1025', desc: 'VPN not connecting',          status: 'Open',        statusColor: '#d83b01' },
  { id: '#INC-1024', desc: 'Software installation request',status: 'In Progress', statusColor: '#0078d4' },
  { id: '#INC-1023', desc: 'Email not syncing',           status: 'Resolved',    statusColor: '#107c10' },
];

const IT_CHART_DATA = [
  { label: 'Access',   count: 45,  color: '#0078d4' },
  { label: 'Software', count: 40,  color: '#00b294' },
  { label: 'Hardware', count: 30,  color: '#107c10' },
  { label: 'Network',  count: 25,  color: '#8764b8' },
  { label: 'Others',   count: 16,  color: '#d83b01' },
];
const IT_TOTAL = IT_CHART_DATA.reduce((s, d) => s + d.count, 0);

const PROJECTS = [
  { name: 'Intranet Redesign',       pct: 75, color: '#0078d4' },
  { name: 'HR System Upgrade',       pct: 40, color: '#107c10' },
  { name: 'Mobile App Development',  pct: 60, color: '#d83b01' },
  { name: 'Office 365 Migration',    pct: 90, color: '#00b294' },
];

const NEWS = [
  { title: 'SolarICT Achieves ISO 27001 Certification', date: 'May 10', summary: 'We are proud to announce our ISO 27001 certification...', color: '#0f172a' },
  { title: 'New Office Space Inaugurated',              date: 'May 08', summary: 'A new office space is now open for all employees...', color: '#0369a1' },
  { title: 'Q2 Business Review Completed',              date: 'May 06', summary: 'Great teamwork and results were shared during the review...', color: '#0e7490' },
  { title: 'Employee Wellness Program Launched',        date: 'May 04', summary: 'New program to support mental and physical wellbeing...', color: '#065f46' },
];

const BIRTHDAYS = [
  { name: 'Sophia Brown', role: 'Finance Analyst', initials: 'SB', color: '#8764b8' },
  { name: 'Daniel Kim',   role: 'IT Engineer',     initials: 'DK', color: '#0078d4' },
];

const DEPT_META: Record<string, { icon: string; color: string; desc: string; url: string }> = {
  'HR':                  { icon: '👥', color: '#0078d4', desc: 'Manage employee information, benefits, leave and more.', url: '/sites/hr' },
  'IT':                  { icon: '🖥️', color: '#0078d4', desc: 'IT services, systems, requests, and technical support.',   url: '/sites/it' },
  'Finance':             { icon: '💼', color: '#8764b8', desc: 'Financial reports, budgeting, expenses and compliance.',    url: '/sites/finance' },
  'Commercial':          { icon: '📈', color: '#107c10', desc: 'Sales, marketing, clients, contracts and opportunities.',   url: '/sites/commercial' },
  'Engineering & Ops':   { icon: '⚙️', color: '#d83b01', desc: 'Projects, processes, quality and operational excellence.', url: '/sites/engineering' },
  'R&D':                 { icon: '🔬', color: '#00b294', desc: 'Research, innovation, patents and publications.',           url: '/sites/rnd' },
};

/* ══════════════════════════════════════════════
   Donut chart (pure CSS conic-gradient)
══════════════════════════════════════════════ */
function buildConicGradient(): string {
  let deg = 0;
  const stops: string[] = [];
  IT_CHART_DATA.forEach(d => {
    const span = (d.count / IT_TOTAL) * 360;
    stops.push(d.color + ' ' + deg.toFixed(1) + 'deg ' + (deg + span).toFixed(1) + 'deg');
    deg += span;
  });
  return 'conic-gradient(' + stops.join(', ') + ')';
}

/* ══════════════════════════════════════════════
   Section header helper
══════════════════════════════════════════════ */
function SectionHeader({ title, viewAllUrl }: { title: string; viewAllUrl?: string }): React.ReactElement {
  return (
    <div className={styles.sectionHeader}>
      <span className={styles.sectionTitle}>{title}</span>
      {viewAllUrl && <a href={viewAllUrl} className={styles.viewAll}>View all</a>}
    </div>
  );
}

/* ══════════════════════════════════════════════
   Main component
══════════════════════════════════════════════ */
export default class SolarIctDashboard extends React.Component<ISolarIctDashboardProps, { now: Date }> {
  private _timer: ReturnType<typeof setInterval>;

  constructor(props: ISolarIctDashboardProps) {
    super(props);
    this.state = { now: new Date() };
  }

  public componentDidMount(): void {
    this._timer = setInterval(() => this.setState({ now: new Date() }), 60000);
  }

  public componentWillUnmount(): void {
    clearInterval(this._timer);
  }

  private _greeting(): string {
    const h = this.state.now.getHours();
    return h < 12 ? 'Good morning' : h < 17 ? 'Good afternoon' : 'Good evening';
  }

  public render(): React.ReactElement<ISolarIctDashboardProps> {
    const { departments, userDisplayName } = this.props;

    return (
      <div className={styles.page}>

        {/* ════════════ TWO-COLUMN LAYOUT ════════════ */}
        <div className={styles.layout}>

          {/* ── MAIN COLUMN ── */}
          <div className={styles.mainCol}>

            {/* HERO */}
            <div className={styles.hero}>
              <div className={styles.heroContent}>
                <div className={styles.heroEyebrow}>SolarICT Intranet</div>
                <h1 className={styles.heroTitle}>Welcome to SolarICT</h1>
                <p className={styles.heroSub}>Together we build innovative solutions and create value.</p>
                <a href="/sites/intranet" className={styles.heroCta}>Learn more →</a>
              </div>
              <div className={styles.heroImg}>
                <div className={styles.heroImgPlaceholder}>
                  <div className={styles.heroImgOverlay}>
                    <span className={styles.heroImgIcon}>☀️</span>
                    <span className={styles.heroImgTeam}>👥 Team Collaboration</span>
                  </div>
                </div>
              </div>
            </div>

            {/* OUR DEPARTMENTS */}
            <div className={styles.card}>
              <SectionHeader title="Our Departments" />
              <div className={styles.deptGrid}>
                {departments.map(dept => {
                  const m = DEPT_META[dept] || { icon: '🏢', color: '#0078d4', desc: '', url: '#' };
                  return (
                    <div key={dept} className={styles.deptCard}>
                      <div className={styles.deptCardHeader} style={{ background: m.color }}>
                        <span className={styles.deptCardIcon}>{m.icon}</span>
                        <span className={styles.deptCardName}>{dept === 'Engineering & Ops' ? 'Operations' : dept}</span>
                      </div>
                      <div className={styles.deptCardBody}>
                        <p className={styles.deptCardDesc}>{m.desc}</p>
                        <a href={m.url} className={styles.deptCardLink} style={{ color: m.color }}>
                          Go to {dept === 'Engineering & Ops' ? 'Operations' : dept} site →
                        </a>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* DATA WIDGETS ROW 1 */}
            <div className={styles.widgetRow}>

              {/* Employee Directory */}
              <div className={styles.widget}>
                <SectionHeader title="Employee Directory" viewAllUrl="/sites/intranet/people" />
                <table className={styles.table}>
                  <tbody>
                    {EMPLOYEES.map(e => (
                      <tr key={e.name} className={styles.tableRow}>
                        <td className={styles.tdAvatar}>
                          <div className={styles.avatar} style={{ background: e.color }}>{e.initials}</div>
                        </td>
                        <td>
                          <div className={styles.empName}>{e.name}</div>
                          <div className={styles.empTitle}>{e.title}</div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Leave Requests */}
              <div className={styles.widget}>
                <SectionHeader title="Leave Requests" viewAllUrl="/sites/hr/leave" />
                <div className={styles.leaveList}>
                  {LEAVE_REQUESTS.map((r, i) => (
                    <div key={i} className={styles.leaveItem}>
                      <div className={styles.leaveAvatar}>
                        <div className={styles.avatar} style={{ background: '#0078d4', fontSize: '11px' }}>
                          {r.name.split(' ').map(n => n[0]).join('')}
                        </div>
                      </div>
                      <div className={styles.leaveInfo}>
                        <div className={styles.leaveName}>{r.name}</div>
                        <div className={styles.leaveType}>{r.type}</div>
                        <div className={styles.leaveDates}>{r.dates}</div>
                      </div>
                      <span className={styles.statusBadge} style={{ background: r.statusColor + '18', color: r.statusColor, border: '1px solid ' + r.statusColor + '44' }}>
                        {r.status}
                      </span>
                    </div>
                  ))}
                </div>
              </div>

              {/* Helpdesk Tickets */}
              <div className={styles.widget}>
                <SectionHeader title="Helpdesk Tickets" viewAllUrl="/sites/it/helpdesk" />
                <div className={styles.ticketList}>
                  {HELPDESK_TICKETS.map((t, i) => (
                    <div key={i} className={styles.ticketItem}>
                      <div className={styles.ticketId}>{t.id}</div>
                      <div className={styles.ticketDesc}>{t.desc}</div>
                      <span className={styles.statusBadge} style={{ background: t.statusColor + '18', color: t.statusColor, border: '1px solid ' + t.statusColor + '44' }}>
                        {t.status}
                      </span>
                    </div>
                  ))}
                </div>
              </div>

            </div>

            {/* DATA WIDGETS ROW 2 */}
            <div className={styles.widgetRow}>

              {/* IT Tickets Chart */}
              <div className={styles.widget}>
                <SectionHeader title="IT Tickets by Category" />
                <div className={styles.chartWrap}>
                  <div className={styles.donut} style={{ background: buildConicGradient() }}>
                    <div className={styles.donutHole}>
                      <div className={styles.donutTotal}>{IT_TOTAL}</div>
                      <div className={styles.donutLabel}>Tickets</div>
                    </div>
                  </div>
                  <div className={styles.chartLegend}>
                    {IT_CHART_DATA.map(d => (
                      <div key={d.label} className={styles.legendItem}>
                        <span className={styles.legendDot} style={{ background: d.color }} />
                        <span className={styles.legendText}>{d.label} ({d.count})</span>
                      </div>
                    ))}
                  </div>
                </div>
              </div>

              {/* Projects Overview */}
              <div className={styles.widget + ' ' + styles.widgetWide}>
                <SectionHeader title="Projects Overview" viewAllUrl="/sites/intranet/projects" />
                <div className={styles.projectList}>
                  {PROJECTS.map(p => (
                    <div key={p.name} className={styles.projectItem}>
                      <div className={styles.projectName}>{p.name}</div>
                      <div className={styles.progressBar}>
                        <div className={styles.progressFill} style={{ width: p.pct + '%', background: p.color }} />
                      </div>
                      <div className={styles.projectPct} style={{ color: p.color }}>{p.pct}%</div>
                    </div>
                  ))}
                </div>
              </div>

            </div>

            {/* COMPANY NEWS */}
            <div className={styles.card}>
              <SectionHeader title="Company News" viewAllUrl="/sites/intranet/news" />
              <div className={styles.newsGrid}>
                {NEWS.map((n, i) => (
                  <a key={i} href="/sites/intranet/news" className={styles.newsCard}>
                    <div className={styles.newsImg} style={{ background: n.color }}>
                      <span className={styles.newsImgLogo}>☀️ SolarICT</span>
                    </div>
                    <div className={styles.newsBody}>
                      <div className={styles.newsDate}>{n.date}</div>
                      <div className={styles.newsTitle}>{n.title}</div>
                      <div className={styles.newsSummary}>{n.summary}</div>
                    </div>
                  </a>
                ))}
              </div>
            </div>

          </div>{/* end mainCol */}

          {/* ── SIDEBAR ── */}
          <div className={styles.sideCol}>

            {/* Announcements */}
            <div className={styles.sideCard}>
              <SectionHeader title="Announcements" viewAllUrl="/sites/intranet/news" />
              <div className={styles.annoList}>
                {ANNOUNCEMENTS.map((a, i) => (
                  <div key={i} className={styles.annoItem}>
                    <span className={styles.annoIcon}>{a.icon}</span>
                    <div>
                      <div className={styles.annoTitle}>{a.title}</div>
                      <div className={styles.annoDate}>{a.date}</div>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            {/* Quick Links */}
            <div className={styles.sideCard}>
              <SectionHeader title="Quick Links" />
              <div className={styles.quickList}>
                {QUICK_LINKS.map((l, i) => (
                  <a key={i} href={l.url} className={styles.quickItem}>
                    <span className={styles.quickIcon}>{l.icon}</span>
                    <span>{l.label}</span>
                  </a>
                ))}
              </div>
            </div>

            {/* Today's Birthdays */}
            <div className={styles.sideCard}>
              <SectionHeader title="Today's Birthdays" />
              <div className={styles.bDayList}>
                {BIRTHDAYS.map((b, i) => (
                  <div key={i} className={styles.bDayItem}>
                    <div className={styles.bDayAvatar} style={{ background: b.color }}>{b.initials}</div>
                    <div>
                      <div className={styles.bDayName}>{b.name}</div>
                      <div className={styles.bDayRole}>{b.role}</div>
                    </div>
                    <span className={styles.bDayEmoji}>🎂</span>
                  </div>
                ))}
              </div>
            </div>

            {/* Greeting card */}
            <div className={styles.greetCard}>
              <div className={styles.greetIcon}>☀️</div>
              <div className={styles.greetText}>{this._greeting()}, {userDisplayName || 'there'}!</div>
              <div className={styles.greetSub}>Have a productive day.</div>
            </div>

          </div>{/* end sideCol */}
        </div>
      </div>
    );
  }
}
