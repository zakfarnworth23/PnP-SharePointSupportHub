import * as React from 'react';
import { Label } from '@fluentui/react/lib/Label';
import { TagPicker, type ITag } from '@fluentui/react/lib/Pickers';
import type { ISupportHubService } from '../services/ISupportHubService';

export interface IPeopleFieldProps {
  service: ISupportHubService;
  label: string;
  /** Email addresses. */
  value: string[];
  /** Addresses that can't be chosen, because they get the emails anyway. */
  exclude?: string[];
  disabled?: boolean;
  onChange: (value: string[]) => void;
}

/** Chooses people in the organisation to copy in, by typing their name. */
export const PeopleField: React.FC<IPeopleFieldProps> = ({ service, label, value, exclude = [], disabled, onChange }) => {
  const id: string = React.useId();
  // Only addresses are saved, so a name is only known for someone who has just been chosen.
  const [names, setNames] = React.useState<Record<string, string>>({});
  const search = async (text: string, chosen?: ITag[]): Promise<ITag[]> => {
    if (text.trim().length < 2) {
      return [];
    }
    const taken: string[] = exclude.map(address => address.toLowerCase()).concat((chosen || []).map(tag => String(tag.key)));
    const people = await service.searchPeople(text.trim()).catch(() => []);
    return people.filter(person => taken.indexOf(person.email.toLowerCase()) === -1).map(person => ({ key: person.email.toLowerCase(), name: `${person.name} (${person.email})` }));
  };
  return (
    <div>
      <Label htmlFor={id}>{label}</Label>
      <TagPicker
        selectedItems={value.map(address => ({ key: address, name: names[address] || address }))}
        onResolveSuggestions={search}
        resolveDelay={300}
        getTextFromItem={tag => tag.name}
        pickerSuggestionsProps={{ noResultsFoundText: 'Nobody found', loadingText: 'Looking…', suggestionsHeaderText: 'People' }}
        inputProps={{ id, 'aria-label': label, placeholder: value.length ? undefined : 'Type a name' }}
        removeButtonAriaLabel="Remove"
        disabled={disabled}
        onChange={tags => {
          setNames(previous => (tags || []).reduce((all, tag) => ({ ...all, [tag.key]: tag.name.replace(/ \([^()]*\)$/, '') }), previous));
          onChange((tags || []).map(tag => String(tag.key)));
        }}
      />
    </div>
  );
};
