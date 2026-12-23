import * as React from 'react';
import { DefaultButton, Icon, PrimaryButton, SearchBox } from '@fluentui/react';
import { DEFLECTION_KNOWLEDGE_BASE, IDeflectionItem } from '../domain/ticketDeflection';
import styles from './ServiceDesk.module.scss';

export interface SolutionsViewProps {
  initialArticleId?: string;
  onReportIssue: () => void;
}

export default function SolutionsView({ initialArticleId, onReportIssue }: SolutionsViewProps): React.ReactElement {
  const [selectedTopic, setSelectedTopic] = React.useState<string>('All Topics');
  const [query, setQuery] = React.useState('');
  const [selectedId, setSelectedId] = React.useState<string | undefined>(initialArticleId);

  React.useEffect(() => {
    if (initialArticleId) setSelectedId(initialArticleId);
  }, [initialArticleId]);

  const topics = React.useMemo(() => {
    const distinct = Array.from(new Set(DEFLECTION_KNOWLEDGE_BASE.map(item => item.category)));
    return ['All Topics', ...distinct];
  }, []);

  const filtered = React.useMemo(() => {
    const q = query.trim().toLowerCase();
    return DEFLECTION_KNOWLEDGE_BASE.filter(item => {
      const topicOk = selectedTopic === 'All Topics' || item.category === selectedTopic;
      const queryOk = !q || `${item.title} ${item.category} ${item.summary} ${item.keywords.join(' ')}`.toLowerCase().includes(q);
      return topicOk && queryOk;
    });
  }, [selectedTopic, query]);

  const activeArticle: IDeflectionItem | undefined = DEFLECTION_KNOWLEDGE_BASE.find(i => i.id === selectedId);

  return (
    <div className={styles.solutionsSplit}>
      {/* Left Topics Sidebar */}
      <aside className={styles.solutionsSidebar} aria-label="Knowledge Base Topics">
        <div className={styles.solutionsSidebarTitle}>Topics</div>
        <div className={styles.solutionsTopicList}>
          {topics.map(topic => {
            const count = topic === 'All Topics'
              ? DEFLECTION_KNOWLEDGE_BASE.length
              : DEFLECTION_KNOWLEDGE_BASE.filter(i => i.category === topic).length;
            const active = selectedTopic === topic;
            return (
              <button
                key={topic}
                type="button"
                className={`${styles.solutionsTopicBtn} ${active ? styles.solutionsTopicBtnActive : ''}`}
                onClick={() => { setSelectedTopic(topic); setSelectedId(undefined); }}
              >
                <span>{topic}</span>
                <span className={styles.solutionsTopicCount}>{count}</span>
              </button>
            );
          })}
        </div>
      </aside>

      {/* Right Articles List or Article Detail */}
      <div className={styles.solutionsMain}>
        {activeArticle ? (
          <div className={styles.solutionDetailCard}>
            <div className={styles.solutionDetailToolbar}>
              <DefaultButton
                text="Back to Solutions"
                iconProps={{ iconName: 'ChevronLeft' }}
                onClick={() => setSelectedId(undefined)}
              />
              <PrimaryButton
                text="Still need help? Report an Issue"
                iconProps={{ iconName: 'IncidentTriangle' }}
                onClick={onReportIssue}
                styles={{ root: { backgroundColor: '#f05a00', borderColor: '#f05a00' }, rootHovered: { backgroundColor: '#d94f00', borderColor: '#d94f00' } }}
              />
            </div>

            <div className={styles.solutionDetailBody}>
              <span className={styles.solutionTopicPill}>{activeArticle.category}</span>
              <h3>{activeArticle.title}</h3>
              <p className={styles.solutionSummary}>{activeArticle.summary}</p>
              <div className={styles.solutionStepsBox}>
                <h4>Step-by-Step Resolution</h4>
                <ol>
                  {activeArticle.steps.map((step, idx) => (
                    <li key={idx}>{step}</li>
                  ))}
                </ol>
              </div>
              {activeArticle.actionLink && (
                <div style={{ marginTop: 14 }}>
                  <a
                    href={activeArticle.actionLink.url}
                    target="_blank"
                    rel="noopener noreferrer"
                    className={styles.solutionExternalLink}
                  >
                    {activeArticle.actionLink.text}
                  </a>
                </div>
              )}
            </div>
          </div>
        ) : (
          <div className={styles.solutionsTableCard}>
            <div className={styles.solutionsTableBar}>
              <SearchBox
                placeholder="Search solutions and troubleshooting guides..."
                ariaLabel="Search solutions"
                value={query}
                onChange={(_, val) => setQuery(val || '')}
              />
              <span className={styles.solutionsCountLabel}>{filtered.length} article{filtered.length === 1 ? '' : 's'}</span>
            </div>

            <table className={styles.solutionsTable} role="table" aria-label="Knowledge Base Articles">
              <thead>
                <tr>
                  <th>Title</th>
                  <th>Topic</th>
                  <th style={{ width: 110 }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {filtered.map(item => (
                  <tr key={item.id} onClick={() => setSelectedId(item.id)} className={styles.solutionsTableRow}>
                    <td>
                      <div className={styles.solutionRowTitle}>
                        <Icon iconName={item.iconName} style={{ color: '#003893' }} />
                        <span>{item.title}</span>
                      </div>
                      <div className={styles.solutionRowSummary}>{item.summary}</div>
                    </td>
                    <td><span className={styles.solutionTopicPill}>{item.category}</span></td>
                    <td>
                      <DefaultButton text="Read" onClick={e => { e.stopPropagation(); setSelectedId(item.id); }} />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
