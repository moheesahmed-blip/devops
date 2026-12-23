// Builds Mohees-DevOps-Report.docx. Edit STUDENT below, then run: node build-report.cjs
// Figures named m*.png are from Mohees's own deployment (./screenshots); fig*.png are the two shared diagrams.
const fs = require('fs');
const path = require('path');
const REPORT = path.join(__dirname, '..', 'devops', 'report');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ImageRun, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, Footer, PageNumber, TableOfContents, LevelFormat,
} = require(path.join(REPORT, 'node_modules', 'docx'));

const STUDENT = {
  name: 'Mohees Ahmeed',
  reg: 'SP23-BSE-060',
  // One or two true sentences about what you personally did on the project.
  contribution: 'I set up the separate GitHub account and repository, the Jenkins administrator account, the SonarQube token and the registry credentials for the second deployment, and I directed the deployment, the builds and the tests with the help of an AI assistant.',
};

const ACCENT = '0B6E4F';
const runs = (t, o = {}) => t.split(/(\*\*[^*]+\*\*|`[^`]+`)/).filter(Boolean).map((s) => {
  if (s.startsWith('**')) return new TextRun({ ...o, text: s.slice(2, -2), bold: true });
  if (s.startsWith('`')) return new TextRun({ ...o, text: s.slice(1, -1), font: 'Consolas', size: 19 });
  return new TextRun({ ...o, text: s, ...(s.startsWith('[') ? { highlight: 'yellow' } : {}) });
});
const P = (t) => new Paragraph({ children: runs(t), spacing: { after: 140, line: 276 } });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const B = (t) => new Paragraph({ children: runs(t), numbering: { reference: 'bullets', level: 0 }, spacing: { after: 70 } });
const code = (lines) => lines.map((l, i) => new Paragraph({
  children: [new TextRun({ text: l || ' ', font: 'Consolas', size: 17 })],
  shading: { type: ShadingType.CLEAR, fill: 'EEF5F1', color: 'auto' },
  spacing: { before: i ? 0 : 80, after: i === lines.length - 1 ? 160 : 0 }, keepLines: true, keepNext: i < lines.length - 1,
}));
const line = { style: BorderStyle.SINGLE, size: 4, color: 'C5D3CC' };
function table(head, rows, widths) {
  const row = (cells, h) => new TableRow({
    tableHeader: h, cantSplit: true,
    children: cells.map((c, i) => new TableCell({
      width: { size: widths[i], type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 100, right: 100 },
      borders: { top: line, bottom: line, left: line, right: line },
      shading: h ? { type: ShadingType.CLEAR, fill: ACCENT, color: 'auto' } : undefined,
      children: [new Paragraph({ children: runs(c, h ? { bold: true, color: 'FFFFFF', size: 20 } : { size: 20 }) })],
    })),
  });
  return [new Table({ width: { size: 9026, type: WidthType.DXA }, columnWidths: widths, rows: [...(head ? [row(head, true)] : []), ...rows.map((r) => row(r, false))] }),
    new Paragraph({ spacing: { after: 120 }, children: [] })];
}
let figs = 0;
function fig(file, caption, maxH = 330) {
  const data = fs.readFileSync(file.startsWith('m') ? path.join(__dirname, 'screenshots', file) : path.join(REPORT, 'screenshots', file));
  const w = data.readUInt32BE(16), h = data.readUInt32BE(20);
  const s = Math.min(1, 600 / w, maxH / h);
  figs += 1;
  return [
    new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 120, after: 60 }, children: [new ImageRun({ type: 'png', data, transformation: { width: Math.round(w * s), height: Math.round(h * s) } })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [new TextRun({ text: `Figure ${figs}. `, bold: true, size: 19 }), new TextRun({ text: caption, size: 19 })] }),
  ];
}
const center = (text, o, after = 200) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after }, children: [new TextRun({ text, ...o })] });

const cover = [
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 300, after: 160 }, children: [new ImageRun({ type: 'png', data: fs.readFileSync(path.join(REPORT, 'assets', 'comsats-logo.png')), transformation: { width: 130, height: 130 } })] }),
  center('COMSATS University Islamabad', { bold: true, size: 30 }, 500),
  center('From Commit to Cluster', { bold: true, size: 56, color: ACCENT }, 160),
  center('How the DevForge Notes platform is built, checked, released and watched', { size: 26 }, 160),
  center('DevOps semester project: individual report on a shared project', { size: 24, color: '555555' }, 500),
  ...table(null, [
    ['**Student**', STUDENT.name],
    ['**Registration number**', STUDENT.reg],
    ['**Course**', 'DevOps for Cloud Computing (CSC418)'],
    ['**Instructor**', 'Muhammad Ibrahim'],
    ['**Shared project with**', 'Mustafa Riaz (SP23-BSE-035)'],
    ['**Project repository**', 'github.com/moheesahmed-blip/devops (based on leekonjk/devops-blog-website)'],
    ['**Live site**', 'http://3.239.187.137'],
    ['**Date**', 'December 2026'],
  ], [2800, 6226]),
];

const body = [
  new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Contents')] }),
  new TableOfContents('Contents', { hyperlink: true, headingStyleRange: '1-2' }),

  H1('1. About this report'),
  P('This is my individual report on a **shared project**. With the instructor\'s permission, Mustafa Riaz and I use the same project and settings, and each of us writes our own report. The application, the pipeline and the Terraform and Ansible code come from the shared project, and its Git history is kept, so earlier commits show Mustafa\'s name.'),
  P('For this report I had the whole platform **deployed a second time**, with the help of an AI assistant, on 22 and 23 December 2026: four new servers, a separate GitHub repository, a separate image registry and a separate Jenkins and SonarQube. My servers run in Mustafa\'s AWS account. The results and screenshots are from this second deployment unless the text says "earlier in the shared project". The two diagrams (Figures 2 and 5) come from the shared project and apply to both. Terminal figures show the real output of the commands, saved as text and drawn as images.'),
  ...table(null, [['**My contribution**', STUDENT.contribution], ['**Use of AI**', 'As the instructor allowed, I used an AI assistant to run the commands for the second deployment and its tests, to capture the screenshots and to draft this report.']], [2400, 6626]),
  P('Instead of describing the tools one at a time, I follow a single change on its journey: from a commit, through the pipeline, into the cluster, and on to the graphs that show how it behaves.'),

  H1('2. The system in one page'),
  P('DevForge Notes is a technical blog with three tiers: an Astro frontend that renders pages on the server, a Node.js API, and a PostgreSQL 16 database. The application is ordinary on purpose. The part that interests me is everything around it that lets a change go live safely.'),
  ...fig('m21-live-website.png', 'The website running on my cluster at 3.239.187.137. The articles are the shared project\'s sample content.', 300),
  ...fig('fig02-architecture.png', 'The platform. The numbers follow a change from git push (1) to deployment (4), visitors (5) and monitoring (6).', 400),
  ...table(['Server', 'Job', 'If it stops'], [
    ['1. CI and security', 'Jenkins, SonarQube, Trivy, Selenium', 'No new releases, but the website keeps running'],
    ['2. K3s master', 'Cluster control plane, NGINX Ingress, app pods', 'The site goes offline: this is the single point of failure'],
    ['3. K3s worker', 'More room for app pods and the database', 'Pods move to the master; the database waits for its volume'],
    ['4. Observability', 'Prometheus, Grafana, Logstash', 'The site keeps running, but nobody can see how it is doing'],
  ], [2200, 3700, 3126]),
  P('The last column explains the split. The tools that build and watch the site are kept apart from the servers that run it, so a heavy build cannot slow visitors down.'),

  H1('3. The ground it runs on'),
  H2('3.1 Terraform decides what exists'),
  P('Terraform describes the network, three firewalls (security groups) and four EC2 servers. The benefit is not only speed. Because the servers are written down, `terraform plan` can answer a question that is hard to answer by hand: does reality still match what we think we built?'),
  P('That question mattered earlier in the shared project. A routine plan once proposed to **destroy and recreate all four servers**, because the configuration asked for the newest Ubuntu image and a newer one had been published. Reading the plan before applying it prevented the loss. The configuration now ignores image changes on servers that already exist. The lesson is that the plan is a safety check, not a formality.'),
  P('Because the ground is code, my deployment needed no new design. With a new project name and its own state, `terraform apply` added 13 resources and changed or destroyed none, so the first deployment was not touched.'),
  ...fig('m02-terraform-output.png', 'Terraform outputs for my deployment: the addresses of the four servers and the service URLs.'),
  H2('3.2 Ansible decides how it is set up'),
  P('Terraform leaves four empty Ubuntu machines. One Ansible playbook with five plays turns them into a CI server, a two-node cluster and a monitoring server. Its key property is **idempotence**: each task describes a desired state, so running it twice is safe. Passwords and tokens are generated once on the servers and are never overwritten or stored in Git.'),
  ...fig('m07-ansible-recap.png', 'The playbook run on my four servers: no failed or unreachable servers.', 260),

  H1('4. The journey of a change'),
  P('Most of the early work was committed straight to `main`. Later changes start on a branch and are merged through a pull request. Once a change is on `main`, no further human decision is needed: Jenkins checks GitHub every two minutes and does the rest. Polling is used because the firewall blocks GitHub from calling Jenkins directly.'),
  ...fig('fig09a-pipeline-flow.png', 'The 11 pipeline stages. The heavy borders mark the quality and security checks. The diagram was drawn when there were 110 unit tests; build #3 ran 119.', 360),
  H2('4.1 The order is deliberate'),
  P('The stages run from cheap to expensive. There is no reason to build images for code that fails its tests, or to start a browser for an image with a known critical flaw.'),
  ...table(['Question', 'Answered by', 'What stops the release'], [
    ['Does the code work?', '`node:test`, `astro check`, build', 'Any failing test, type error or build error'],
    ['Is the code safe and clean?', 'SonarQube', 'A scanner error. The quality gate result is reviewed in SonarQube'],
    ['Are the dependencies safe?', 'Trivy file scan', 'Nothing: this scan only reports'],
    ['Is the image safe?', 'Trivy image scan', 'A critical flaw with a known fix in the frontend or backend'],
    ['Do the parts work together?', 'Selenium on a temporary copy of all three tiers', 'Any failed page or browser check'],
    ['Did it really go live?', '`kubectl rollout status`', 'New pods not becoming ready in time'],
  ], [2700, 3200, 3126]),
  ...fig('m11-jenkins-build3.png', 'Jenkins build #3 on my CI server: all stages passed in 2 min 48 s.', 400),
  ...fig('m13-tests.png', 'Test results in build #3: 119 of 119 backend tests passed, and so did the HTTP and browser checks.'),
  H2('4.2 One image, one commit'),
  P('Every image is tagged with the first seven characters of its Git commit. The images are built once per run, scanned, pushed and then deployed under that tag. The browser test uses its own temporary copy, built from the same commit. So any running frontend or backend pod can be traced to its source code, and going back means asking for an older tag.'),
  P('The database is the exception in my deployment: its pod runs the tag `latest`, because the deploy step replaces the tag only for the frontend and backend. Figure 8 shows this, and Section 8 lists it as a gap.'),
  ...fig('m12-image-tags.png', 'The three images in my registry, and the image each pod is running. The tag 8b89252 is the commit.'),
  H2('4.3 Two failed builds before a good one'),
  P('My builds #1 and #2 passed every test and then failed while pushing images: the registry answered "denied". My token was the obvious suspect, but the login had succeeded and the image layers had uploaded. The logs showed a pattern. In build #1 the brand-new database package was refused; in build #2 that same package was accepted and the brand-new backend package was refused; in build #3 everything was accepted. Nothing was changed between the builds.'),
  P('I think the most likely cause is a short delay in the registry after it creates a new package. I have not proven this, and the frontend package was accepted the first time. The improvement I would make is to retry a failed push automatically. The failures did no harm, because the pipeline skips deployment when an earlier stage fails.'),
  ...fig('m14-first-push-denied.png', 'The image pushes in builds #1 to #3.'),
  H2('4.4 What the security checks taught us'),
  P('Earlier in the shared project, the first SonarQube scan failed, with 13 security hotspots and no test coverage. The findings were fixed and tests were added. Two points stand out:'),
  B('**A green result can be wrong.** One scan passed after reading only 289 lines of CSS, because the scanner and the old server were incompatible and the JavaScript was skipped. After the server was upgraded, 4,685 lines were scanned.'),
  B('**Scanners do not find everything.** Two flaws were found only by reading the code: an address filter that could be bypassed with IPv6, and a login limit that trusted a header the visitor controls.'),
  P('On my server the quality gate passed, with 5,100 lines of code, 59.0% coverage and no security issues. It also reported **two open reliability issues**: regular expressions in `site-url.ts` and `make-post-images.mjs` that could become slow on certain long inputs. I consider the risk low, because the first reads the site\'s own configured address and the second is a script that developers run by hand. They are still open, which shows that a passed gate does not mean there is nothing left to fix.'),
  ...fig('m09-sonarqube.png', 'SonarQube on my CI server: gate passed, 2 reliability issues, 59.0% coverage.', 380),
  ...fig('m10-sonarqube-issues.png', 'The two open issues, both about slow regular expressions.', 380),

  H1('5. Running it: Kubernetes'),
  P('The cluster uses K3s, a small Kubernetes distribution that fits on low-cost servers. The object types were chosen to match how each tier behaves:'),
  ...table(['Tier', 'Kubernetes object', 'Reason'], [
    ['Frontend', 'Deployment, 2 to 16 pods', 'Keeps no data, so pods can be added or replaced freely'],
    ['Backend', 'Deployment, 1 pod', 'Private to the cluster; the frontend talks to it by Service name'],
    ['Database', 'StatefulSet with a volume', 'Needs a stable identity and must keep its data after a restart'],
  ], [1500, 3000, 4526]),
  P('A readiness probe on the frontend checks the backend and the database too, so a pod gets visitors only when the whole chain works. This is what makes updates invisible: old pods leave only after new ones are ready. A network policy lets only the backend open a connection to the database.'),
  ...fig('m05-kubectl.png', 'Both nodes ready, and the application pods running shortly after the first deployment.'),
  H2('5.1 Going back'),
  P('Rollback was rehearsed earlier in the shared project, on the first cluster; I did not repeat it on mine. Returning to the previous release took 23.8 seconds, and all 97 requests sent during the drill were answered. `kubectl rollout undo` is the emergency step; the permanent fix is a `git revert` that goes through the pipeline.'),

  H1('6. Watching it, and acting on what we see'),
  P('Prometheus collects numbers from 10 targets, Grafana draws them, and Filebeat sends pod logs to Logstash. Metrics show **that** something is wrong; logs help explain **why**. For me, the best example of their value is the autoscaling experiment.'),
  ...fig('m08-prometheus-targets.png', 'Prometheus on my monitoring server. All 10 targets were up; the page shows the first of them.', 380),
  H2('6.1 The autoscaling experiment'),
  P('The frontend may grow from 2 to 16 pods, with a target of 50% CPU. That limit was raised from 6 earlier in the shared project, after a load test showed that 6 pods were not enough. On my cluster I tested the same load, 50 clients for two minutes, from two places:'),
  ...table(['', 'From the laptop', 'From inside AWS'], [
    ['Requests answered', '2,233, all with status 200', '93,458, all with status 200'],
    ['Requests per second', '17.6', '777.3'],
    ['Median response time', '2.32 s', '0.04 s'],
    ['Highest CPU seen', '50% of the request', '443% of the request'],
    ['Frontend pods', 'Stayed at 2', 'Grew from 2 to 16'],
  ], [2600, 3213, 3213]),
  P('The first test looked like a slow website, but the details say otherwise. Of an average 2.73 seconds per request, 2.32 were spent downloading the page. The laptop\'s internet connection was the bottleneck, so the servers were never under pressure and had no reason to scale. **I learned to check what a test really measures before drawing a conclusion from it.**'),
  P('My second test removed that limit by running from the CI server in the same network. Kubernetes went from 2 to 6, 12 and then 16 pods in under a minute.'),
  ...fig('m19-hpa-scaling.png', 'The second test: the autoscaler adds pods in steps, up to 16.', 370),
  ...fig('m22-prometheus-replicas.png', 'The same event in Prometheus: from 2 to 16 pods, and back down after the load ended.', 380),
  ...fig('m20-load-test-aws.png', 'The load test report from inside AWS.', 360),
  P('CPU was still at 156% when 16 pods were running, so the limit was reached again. The site stayed fast at this load, but a heavier one would need a higher limit or larger servers. A percentage here is relative to the CPU each pod **requests** (100m), not to the whole server, which is why it can go above 100%.'),

  H1('7. Checks on the running site'),
  P('I made these checks on 23 December 2026, after build #3 had deployed my site.'),
  ...fig('m15-security-check.png', 'Health, privacy and page checks on my site.'),
  P('The first answer shows that the frontend can reach the backend and the database. The second is intended: the admin API answers "not found" to strangers, so its existence is not revealed, and the security headers are present. The third shows the home page loading. Its 7.2 seconds were measured from the laptop, whose slow connection is described in Section 6.'),
  P('Both failed builds, the two open code issues and the misleading first load test are in this report on purpose. They are part of what I learned from the second deployment.'),

  H1('8. Limits and next steps'),
  new Paragraph({ children: runs('The platform meets the goals of the project, but it is not yet what a company would run. The most important gaps I see are:'), keepNext: true, spacing: { after: 140 } }),
  ...table(['Gap', 'Risk', 'Next step'], [
    ['The site is served over plain HTTP', 'Traffic, including the admin login, is not encrypted', 'A domain name and a certificate from cert-manager'],
    ['One master node and one database', 'Losing either takes the site down', 'A managed database, or replicas and tested backups'],
    ['Alerts are shown but not sent', 'A night-time failure is seen only in the morning', 'Alertmanager with e-mail'],
    ['The Trivy file scan only reports', 'A known dependency flaw can be released', 'Fix the open findings, then make the scan a gate'],
    ['The database pod uses the tag latest', 'Its exact version cannot be read from the tag', 'Use the commit tag, as for the other two images'],
    ['A refused image push fails the build', 'A temporary registry fault blocks a release', 'Retry the push a few times before failing'],
    ['Each set of servers costs about $0.18 an hour', 'Spending continues when nobody uses it', '`terraform destroy` after grading'],
  ], [2900, 3100, 3026]),

  H1('9. Conclusion'),
  P('My main conclusion is that the tools matter less than the way they are connected. Git records the intention, the pipeline tests it, Kubernetes replaces the old version without stopping the site, and monitoring shows whether the change helped. The clearest evidence is not that every check was green, but what happened when one was not: a refused image push was traced through three build logs, a slow load test turned out to be measuring the wrong thing, and a passed quality gate still left two issues worth reading. For me, building the platform a second time also tested its main promise: what is written as code can be built again.'),
];

const page = { margin: { top: 1300, bottom: 1300, left: 1440, right: 1440 }, size: { width: 11906, height: 16838 } };
const heading = (id, name, size, level) => ({ id, name, basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: 'Cambria', size, bold: true, color: ACCENT }, paragraph: { spacing: { before: level ? 240 : 360, after: 120 }, keepNext: true, outlineLevel: level } });
const doc = new Document({
  features: { updateFields: true }, creator: STUDENT.name, title: 'From Commit to Cluster: DevOps project report',
  styles: { default: { document: { run: { font: 'Cambria', size: 22 } } }, paragraphStyles: [heading('Heading1', 'Heading 1', 32, 0), heading('Heading2', 'Heading 2', 25, 1)] },
  numbering: { config: [{ reference: 'bullets', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
  sections: [{ properties: { page }, children: cover }, {
    properties: { page: { ...page, pageNumbers: { start: 1 } } }, children: body,
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: ['Page ', PageNumber.CURRENT], size: 18 })] })] }) },
  }],
});
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(path.join(__dirname, 'Mohees-DevOps-Report.docx'), buf);
  const todo = Object.values(STUDENT).filter((v) => v.startsWith('[')).length;
  console.log(`Wrote Mohees-DevOps-Report.docx: ${figs} figures, ${todo} fields still to fill`);
});
