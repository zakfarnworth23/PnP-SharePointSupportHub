import * as React from 'react';
import { TextField } from '@fluentui/react/lib/TextField';
import styles from './Helpdesk.module.scss';
import type { IStaffMember } from '../services/HelpdeskService';
import { LinkText } from '../components/LinkText';
import { Avatar } from './shared';

/** The people named with @ in some text. */
export function findMentions(text: string, people: IStaffMember[]): IStaffMember[] {
  return people.filter(person => text.toLowerCase().indexOf(`@${person.name.toLowerCase()}`) !== -1);
}

/** Splits text into parts, where every second part is an @name. */
export function splitMentions(text: string, people: IStaffMember[]): string[] {
  // Longest first, so that Sam Reid-Jones isn't taken for Sam Reid.
  const tags: string[] = findMentions(text, people).map(p => `@${p.name.toLowerCase()}`).sort((a, b) => b.length - a.length);
  const lower: string = text.toLowerCase();
  const parts: string[] = [''];
  let at: number = 0;
  while (at < text.length) {
    const tag: string | undefined = tags.filter(t => lower.substring(at, at + t.length) === t)[0];
    if (tag) {
      parts.push(text.substring(at, at + tag.length), '');
      at += tag.length;
    } else {
      parts[parts.length - 1] += text[at++];
    }
  }
  return parts;
}

/** Shows text with the @names in bold, and web addresses as links. */
export const MentionText: React.FC<{ text: string; people: IStaffMember[] }> = ({ text, people }) => (
  <LinkText text={text} render={words => splitMentions(words, people).map((part, i) => i % 2 ? <strong key={i} className={styles.mention}>{part}</strong> : part)} />
);

export interface IMentionFieldProps {
  label: string;
  placeholder: string;
  value: string;
  disabled: boolean;
  people: IStaffMember[];
  onChange: (value: string) => void;
}

/** A text box that offers the team's names after typing @. */
export const MentionField: React.FC<IMentionFieldProps> = ({ label, placeholder, value, disabled, people, onChange }) => {
  const [typed, setTyped] = React.useState<{ start: number; end: number; text: string }>();
  const [active, setActive] = React.useState(0);
  const box = React.useRef<HTMLDivElement>(null);
  const listId: string = React.useId();
  // Where to put the cursor once a chosen name is in the box. Done before anything else can be typed.
  const caret = React.useRef<number>();
  React.useLayoutEffect(() => {
    if (caret.current !== undefined) {
      const input = box.current?.querySelector('textarea');
      input?.focus();
      input?.setSelectionRange(caret.current, caret.current);
      caret.current = undefined;
    }
  }, [value]);

  const matches: IStaffMember[] = typed
    ? people.filter(p => p.name.toLowerCase().split(/\s+/).concat(p.name.toLowerCase()).some(part => part.indexOf(typed.text.toLowerCase()) === 0)).slice(0, 6)
    : [];
  const open: boolean = matches.length > 0;

  const look = (text: string, caret: number): void => {
    const found = /(?:^|\s)@([^@\n]{0,40})$/.exec(text.substring(0, caret));
    setTyped(found ? { start: caret - found[1].length - 1, end: caret, text: found[1] } : undefined);
    setActive(0);
  };

  const choose = (person: IStaffMember): void => {
    if (!typed) {
      return;
    }
    const before: string = `${value.substring(0, typed.start)}@${person.name} `;
    onChange(before + value.substring(typed.end).replace(/^ /, ''));
    setTyped(undefined);
    caret.current = before.length;
  };

  const onKeyDown = (event: React.KeyboardEvent): void => {
    if (!open) {
      return;
    }
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      setActive((active + (event.key === 'ArrowDown' ? 1 : matches.length - 1)) % matches.length);
    } else if (event.key === 'Enter' || event.key === 'Tab') {
      choose(matches[active]);
    } else if (event.key === 'Escape') {
      setTyped(undefined);
    } else {
      return;
    }
    event.preventDefault();
    event.stopPropagation();
  };

  return (
    <div ref={box} className={styles.mentionBox}>
      <TextField multiline rows={4} borderless resizable={false} maxLength={4000} value={value} disabled={disabled} ariaLabel={label} placeholder={placeholder}
        aria-autocomplete="list" aria-controls={open ? listId : undefined} aria-activedescendant={open ? `${listId}-${active}` : undefined}
        onKeyDown={onKeyDown} onBlur={() => window.setTimeout(() => setTyped(undefined), 150)}
        onChange={(event, text) => { onChange(text || ''); look(text || '', (event.target as HTMLTextAreaElement).selectionStart); }} />
      {open && (
        <ul id={listId} role="listbox" aria-label="People to mention" className={styles.mentionList}>
          {matches.map((person, index) => (
            <li key={person.id} id={`${listId}-${index}`} role="option" aria-selected={index === active}
              onMouseDown={event => { event.preventDefault(); choose(person); }} onMouseEnter={() => setActive(index)}>
              <Avatar name={person.name} small />{person.name}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
};
