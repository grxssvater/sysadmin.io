export interface IDeflectionItem {
  id: string;
  category: string;
  iconName: string;
  title: string;
  summary: string;
  steps: string[];
  actionLink?: {
    text: string;
    url: string;
  };
  primaryKeywords: string[];
  keywords: string[];
}

// Fictional troubleshooting content for this portfolio sample.
export const DEFLECTION_KNOWLEDGE_BASE: IDeflectionItem[] = [{
  id: 'display-connection',
  category: 'Hardware',
  iconName: 'TVMonitor',
  title: 'Check an external display connection',
  summary: 'Check the cable and input source before filing a display request.',
  steps: ['Check that both ends of the cable are connected.', 'Select the matching input on the display.'],
  primaryKeywords: ['display', 'monitor'],
  keywords: ['cable', 'hdmi', 'screen']
}];

export function findMatchingDeflection(subject: string, description: string): IDeflectionItem | undefined {
  const combined = `${subject || ''} ${description || ''}`.toLowerCase().trim();
  if (combined.length < 4) return undefined;

  let bestItem: IDeflectionItem | undefined;
  let bestScore = 0;

  for (const item of DEFLECTION_KNOWLEDGE_BASE) {
    let score = 0;
    for (const primary of item.primaryKeywords) {
      if (combined.includes(primary.toLowerCase())) {
        score += 10;
      }
    }
    for (const keyword of item.keywords) {
      if (combined.includes(keyword.toLowerCase())) {
        score += 2;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestItem = item;
    }
  }

  return bestItem;
}
