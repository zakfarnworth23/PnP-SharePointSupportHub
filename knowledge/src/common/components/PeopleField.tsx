import * as React from 'react';
import { Label } from '@fluentui/react/lib/Label';
import { TagPicker, type ITag } from '@fluentui/react/lib/Pickers';
import type { IPerson, ISupportHubService } from '../services/ISupportHubService';

// Only addresses are saved with a request, so names are looked up, once for each page.
const known: Record<string, Promise<string>> = {};
function findName(service: ISupportHubService, address: string): Promise<string> {
  if (!known[address]) {
    known[address] = service.searchPeople(address)
      .then(people => people.filter(person => person.email.toLowerCase() === address.toLowerCase())[0]?.name || address, () => address);
  }
  return known[address];
}

/** The names of people from their addresses, which are shown until the names have loaded. */
export function useNames(service: ISupportHubService, addresses: string[]): (address: string) => string {
  const [names, setNames] = React.useState<Record<string, string>>({});
  const all: string = addresses.join(';');
  React.useEffect(() => {
    let current: boolean = true;
    addresses.forEach(address => {
      findName(service, address).then(name => { if (current) { setNames(previous => ({ ...previous, [address]: name })); } }, () => undefined);
    });
    return () => { current = false; };
  }, [service, all]);
  return address => names[address] || address;
}

/** Sam Reid, Alex Morgan and Jo Ellis */
export const listNames = (names: string[]): string =>
  names.length < 2 ? names.join('') : `${names.slice(0, -1).join(', ')} and ${names[names.length - 1]}`;

export interface IPeopleFieldProps {
  service: ISupportHubService;
  /** Email addresses. */
  value: string[];
  /** Addresses that can't be chosen, because they get the emails anyway. */
  exclude?: string[];
  disabled?: boolean;
  /** Above it. CC unless it says something else. */
  label?: string;
  /** How many people can be chosen. */
  limit?: number;
  errorMessage?: string;
  /** For when it opens after a click. */
  autoFocus?: boolean;
  /** Leaves out the label above it, for when there is one beside it. */
  hideLabel?: boolean;
  /** The second value has the people themselves, for those who were chosen here. */
  onChange: (value: string[], people: IPerson[]) => void;
}

/** Chooses people in the organisation to copy in, by typing their name. */
export const PeopleField: React.FC<IPeopleFieldProps> = ({ service, value, exclude = [], label = 'CC', limit, errorMessage, disabled, autoFocus, hideLabel, onChange }) => {
  const id: string = React.useId();
  const nameOf = useNames(service, value);
  const found = React.useRef<Record<string, IPerson>>({});
  const search = async (text: string, chosen?: ITag[]): Promise<ITag[]> => {
    if (text.trim().length < 2) {
      return [];
    }
    const taken: string[] = exclude.map(address => address.toLowerCase()).concat((chosen || []).map(tag => String(tag.key)));
    const people = await service.searchPeople(text.trim()).catch(() => []);
    people.forEach(person => { found.current[person.email.toLowerCase()] = person; });
    return people.filter(person => taken.indexOf(person.email.toLowerCase()) === -1).map(person => ({ key: person.email.toLowerCase(), name: `${person.name} (${person.email})` }));
  };
  return (
    <div>
      {!hideLabel && <Label htmlFor={id} required={limit === 1}>{label}</Label>}
      <TagPicker
        selectedItems={value.map(address => ({ key: address, name: nameOf(address) }))}
        onResolveSuggestions={search}
        resolveDelay={300}
        getTextFromItem={tag => tag.name}
        pickerSuggestionsProps={{ noResultsFoundText: 'Nobody found', loadingText: 'Looking…' }}
        inputProps={{ id, 'aria-label': label, placeholder: value.length ? undefined : 'Type a name', autoFocus }}
        removeButtonAriaLabel="Remove"
        disabled={disabled}
        itemLimit={limit}
        onChange={tags => {
          const chosen: string[] = (tags || []).map(tag => String(tag.key));
          onChange(chosen, chosen.map(address => found.current[address]).filter(Boolean));
        }}
      />
      {errorMessage && <div role="alert" style={{ marginTop: 4, fontSize: 12, color: 'var(--hub-error, #a4262c)' }}>{errorMessage}</div>}
    </div>
  );
};
