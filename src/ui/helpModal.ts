import { $ } from '../utils/dom';

export function openHelpModal(): void {
  $('helpModal').classList.remove('hidden');
  document.body.classList.add('overflow-hidden');
}

export function closeHelpModal(): void {
  $('helpModal').classList.add('hidden');
  document.body.classList.remove('overflow-hidden');
}

export function bindHelpModalEvents(): void {
  $('btnOpenHelpModal').addEventListener('click', openHelpModal);
  $('btnCloseHelpModal').addEventListener('click', closeHelpModal);
  $('btnConfirmHelpModal').addEventListener('click', closeHelpModal);
  $('helpModal').addEventListener('click', e => {
    if (e.target === $('helpModal')) closeHelpModal();
  });
}
