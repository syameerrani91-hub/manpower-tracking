import React, { useState } from 'react';
import { Card, Badge } from './ui.jsx';
import { runQC } from '../lib/qc.js';

const GOTO = { info: 'project', signoff: 'project', logos: 'project', ids: 'data', dupes: 'data', thickness: 'data', results: 'data', calc: 'data', class: 'data', verify: 'data', compare: 'compare', approval: 'compare', photos: 'photos', photoAssign: 'photos' };

export default function QCPanel({ project: p, setView }) {
  const [type, setType] = useState(p.finalCreated && p.activeType === 'FR' ? 'FR' : 'PR');
  const [show, setShow] = useState('all');
  const qc = runQC(p, type);
  const label = Object.fromEntries(qc.checks);
  const [open, setOpen] = useState({});
  const items = qc.issues.filter((i) => i.level !== 'accepted' && (show === 'all' || i.level === show));
  const accepted = qc.issues.filter((i) => i.level === 'accepted');
  const groups = {};
  for (const i of items) (groups[i.check] = groups[i.check] || []).push(i);
  const LIMIT = 5;
  const order = ['error', 'warning', 'pass'];

  return (
    <div className="page">
      <div className="page-head">
        <div><h1>QC Validation</h1><p className="muted">Automatic checks run before any report is generated. QC never corrects technical data - it only reports. Missing information prints as "Pending Verification".</p></div>
        <div className="tabs big">
          <button className={type === 'PR' ? 'on' : ''} onClick={() => setType('PR')}>Preliminary Report</button>
          <button className={type === 'FR' ? 'on' : ''} onClick={() => setType('FR')}>Final Report</button>
        </div>
      </div>
      <div className="stats">
        <button className={`stat ok ${show === 'pass' ? 'sel' : ''}`} onClick={() => setShow(show === 'pass' ? 'all' : 'pass')}><div className="stat-v">{qc.passed}</div><div className="stat-l">Checks passed</div></button>
        <button className={`stat warn ${show === 'warning' ? 'sel' : ''}`} onClick={() => setShow(show === 'warning' ? 'all' : 'warning')}><div className="stat-v">{qc.warnings}</div><div className="stat-l">Warnings</div></button>
        <button className={`stat err ${show === 'error' ? 'sel' : ''}`} onClick={() => setShow(show === 'error' ? 'all' : 'error')}><div className="stat-v">{qc.errors}</div><div className="stat-l">Errors requiring correction</div></button>
        <div className={`stat ${qc.errors ? 'err' : 'ok'}`}><div className="stat-v">{qc.errors ? 'DRAFT only' : 'Ready'}</div><div className="stat-l">{type} issue status</div></div>
      </div>
      {Object.entries(groups).sort((a, b) => order.indexOf(worst(a[1])) - order.indexOf(worst(b[1]))).map(([check, list]) => (
        <Card key={check} className={`qc-card qc-card-${worst(list)}`} title={<span><span className={`qc-ico qc-ico-${worst(list)}`}>{icon(worst(list))}</span>{label[check] || check} {worst(list) !== 'pass' && <span className="muted small">({list.length})</span>}</span>} actions={GOTO[check] && worst(list) !== 'pass' && <button className="btn small" onClick={() => setView(GOTO[check])}>Fix →</button>}>
          <ul className="qc-list">
            {sortLevel(list).slice(0, open[check] ? undefined : LIMIT).map((i, k) => <li key={k} className={`qc-${i.level}`}><Badge kind={i.level === 'error' ? 'red' : i.level === 'warning' ? 'amber' : 'green'}>{i.level === 'pass' ? 'PASS' : i.level.toUpperCase()}</Badge> {i.message}</li>)}
          </ul>
          {list.length > LIMIT && <button className="btn small ghost mt" onClick={() => setOpen({ ...open, [check]: !open[check] })}>{open[check] ? 'Show fewer' : `Show all ${list.length}`}</button>}
        </Card>
      ))}
      {accepted.length > 0 && show === 'all' && (
        <details className="qc-accepted">
          <summary><span className="qc-ico qc-ico-pass">✔</span> Accepted by user ({accepted.length}) <span className="muted small">- differences you reviewed and accepted with a note; shown for audit only</span></summary>
          <ul className="qc-list">
            {accepted.map((i, k) => <li key={k} className="qc-accepted-i"><Badge kind="grey">ACCEPTED</Badge> {i.message}</li>)}
          </ul>
        </details>
      )}
      {!items.length && <div className="empty">Nothing to show.</div>}
    </div>
  );
}

const sortLevel = (l) => [...l].sort((a, b) => (a.level === 'error' ? 0 : 1) - (b.level === 'error' ? 0 : 1));
const worst = (l) => (l.some((i) => i.level === 'error') ? 'error' : l.some((i) => i.level === 'warning') ? 'warning' : 'pass');
const icon = (l) => (l === 'error' ? '✖' : l === 'warning' ? '▲' : '✔');
