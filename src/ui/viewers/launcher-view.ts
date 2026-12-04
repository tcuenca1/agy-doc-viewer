import type { RecentDocumentEntry } from '../../shared/types.js';
import { t } from '../i18n.js';

export interface LauncherViewOptions {
  recent: RecentDocumentEntry[];
  allowedRoots: string[];
  onOpenPath: (filePath: string) => void;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KiB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MiB`;
}

export function renderLauncherView(
  stage: HTMLElement,
  controls: HTMLElement,
  options: LauncherViewOptions,
): void {
  controls.innerHTML = '';
  stage.innerHTML = '';

  const s = t();
  const wrapper = document.createElement('div');
  wrapper.className = 'launcher';

  const hero = document.createElement('div');
  hero.className = 'launcher-hero';
  hero.innerHTML = `
    <h1>${s.launcherHeading}</h1>
    <p class="muted">${s.launcherDesc}</p>
  `;
  wrapper.appendChild(hero);

  const form = document.createElement('form');
  form.className = 'launcher-form';

  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'launcher-input';
  input.placeholder = s.launcherPlaceholder;
  input.setAttribute('aria-label', s.launcherInputLabel);

  const submitBtn = document.createElement('button');
  submitBtn.type = 'submit';
  submitBtn.className = 'action-btn action-btn-primary';
  submitBtn.textContent = s.launcherOpenBtn;

  form.append(input, submitBtn);
  form.addEventListener('submit', (event) => {
    event.preventDefault();
    const trimmed = input.value.trim();
    if (trimmed) {
      options.onOpenPath(trimmed);
    }
  });
  wrapper.appendChild(form);

  const pills = document.createElement('div');
  pills.className = 'format-pills';
  for (const ext of ['.pdf', '.docx', '.pptx', '.png', '.jpg', '.jpeg', '.webp', '.svg']) {
    const pill = document.createElement('span');
    pill.className = 'format-pill';
    pill.textContent = ext;
    pills.appendChild(pill);
  }
  wrapper.appendChild(pills);

  const recentSection = document.createElement('section');
  const heading = document.createElement('h3');
  heading.style.margin = '4px 0 8px';
  heading.style.fontSize = '13px';
  heading.textContent = s.recentHeading;
  recentSection.appendChild(heading);

  if (options.recent.length === 0) {
    const empty = document.createElement('p');
    empty.className = 'muted';
    empty.textContent = s.noRecent;
    recentSection.appendChild(empty);
  } else {
    const list = document.createElement('div');
    list.className = 'recent-list';

    for (const item of options.recent) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'recent-item';

      const info = document.createElement('div');
      info.className = 'recent-item-info';

      const nameEl = document.createElement('span');
      nameEl.className = 'recent-item-name';
      nameEl.textContent = item.displayName || item.fileName;

      const isUploadedMedia =
        item.path.includes('.user_uploaded') ||
        /^media_\d+_[a-f0-9]+\./i.test(item.fileName);

      const pathEl = document.createElement('span');
      pathEl.className = 'recent-item-path';
      pathEl.textContent = isUploadedMedia
        ? `${s.attachedFile} · ${formatBytes(item.sizeBytes)}`
        : `${item.path} · ${formatBytes(item.sizeBytes)}`;
      btn.title = item.path;

      info.append(nameEl, pathEl);

      const badge = document.createElement('span');
      badge.className = 'badge';
      badge.textContent = item.kind.toUpperCase();

      btn.append(info, badge);
      btn.addEventListener('click', () => options.onOpenPath(item.path));
      list.appendChild(btn);
    }
    recentSection.appendChild(list);
  }
  wrapper.appendChild(recentSection);

  if (options.allowedRoots.length > 0) {
    const footer = document.createElement('p');
    footer.className = 'muted';
    footer.style.fontSize = '11px';
    footer.textContent = s.allowedRootsLabel(options.allowedRoots.join(', '));
    wrapper.appendChild(footer);
  }

  stage.appendChild(wrapper);
}
