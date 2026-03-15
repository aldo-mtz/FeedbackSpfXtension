import * as React from 'react';
import type { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/attachments';
import '@pnp/sp/site-users/web';
import {
  IconButton,
  Panel,
  PanelType,
  TextField,
  NormalPeoplePicker,
  type IPersonaProps,
  type IBasePickerSuggestionsProps,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  DefaultButton
} from '@fluentui/react';
import launcherLogoUrl from '../assets/sovereignlogo_s.png';

export interface IFeedbackPanelProps {
  sp: SPFI;
}

const assignedToStorageKey: string = 'spfx.feedback.assignedTo';

const defaultStickyCategories: Array<{ name: string; color: string; order: number }> = [
  { name: 'General', color: '#FFF59D', order: 1 },
  { name: 'Issue', color: '#FFCCBC', order: 2 },
  { name: 'Question', color: '#BBDEFB', order: 3 },
  { name: 'Idea', color: '#C8E6C9', order: 4 },
  { name: 'Blocked', color: '#E1BEE7', order: 5 }
];

interface IUserPersona extends IPersonaProps {
  userId: number;
}

interface ICategoryOption {
  key: string;
  text: string;
  color: string;
}

const peoplePickerSuggestionsProps: IBasePickerSuggestionsProps = {
  suggestionsHeaderText: 'Suggested people',
  noResultsFoundText: 'No people found'
};

export default function FeedbackPanel(props: IFeedbackPanelProps): React.ReactElement {
  const [isOpen, setIsOpen] = React.useState<boolean>(false);
  const [feedbackText, setFeedbackText] = React.useState<string>('');
  const [assignedToPeople, setAssignedToPeople] = React.useState<IUserPersona[]>([]);
  const [isSaving, setIsSaving] = React.useState<boolean>(false);
  const [errorMessage, setErrorMessage] = React.useState<string>('');
  const [successMessage, setSuccessMessage] = React.useState<string>('');
  const [isLauncherLogoBroken, setIsLauncherLogoBroken] = React.useState<boolean>(false);
  const [categoryOptions, setCategoryOptions] = React.useState<ICategoryOption[]>([]);
  const [categoryColorMap, setCategoryColorMap] = React.useState<Record<string, string>>({});
  const [selectedCategoryKey, setSelectedCategoryKey] = React.useState<string | undefined>(undefined);
  const [pastedImages, setPastedImages] = React.useState<File[]>([]);
  const [imagePreviewUrls, setImagePreviewUrls] = React.useState<string[]>([]);
  const [feedbackVisible, setFeedbackVisible] = React.useState<boolean>(false);
  const hasSubmitted: boolean = successMessage.length > 0;
  const escapeODataValue = (value: string): string => value.replace(/'/g, "''");

  const normalizeHexColor = (colorValue: string): string | undefined => {
    const normalized: string = colorValue.trim();
    const hexValue: string = normalized.charAt(0) === '#' ? normalized : `#${normalized}`;
    return /^#[0-9a-fA-F]{6}$/.test(hexValue) ? hexValue.toUpperCase() : undefined;
  };

  const toReadableStickyTone = (baseHexColor: string): string => {
    const safeHexColor: string | undefined = normalizeHexColor(baseHexColor);
    if (!safeHexColor) {
      return '#FFFFFF';
    }

    const red: number = parseInt(safeHexColor.substring(1, 3), 16);
    const green: number = parseInt(safeHexColor.substring(3, 5), 16);
    const blue: number = parseInt(safeHexColor.substring(5, 7), 16);

    // Blend with white so custom colors remain readable with dark text.
    const blendedRed: number = Math.round((red * 0.32) + (255 * 0.68));
    const blendedGreen: number = Math.round((green * 0.32) + (255 * 0.68));
    const blendedBlue: number = Math.round((blue * 0.32) + (255 * 0.68));

    return `rgb(${blendedRed}, ${blendedGreen}, ${blendedBlue})`;
  };

  const selectedCategoryColor: string | undefined = selectedCategoryKey ? categoryColorMap[selectedCategoryKey] : undefined;
  const selectedCategoryLabel: string = selectedCategoryKey || 'None';
  const panelBackgroundColor: string = selectedCategoryColor ? toReadableStickyTone(selectedCategoryColor) : '#FFFFFF';

  React.useEffect(() => {
    return () => {
      imagePreviewUrls.forEach((url) => URL.revokeObjectURL(url));
    };
  }, [imagePreviewUrls]);

  React.useEffect(() => {
    const checkFeedbackAccess = async (): Promise<void> => {
      try {
        const currentUser = await props.sp.web.currentUser.select('Id')();
        const matchingItems = await props.sp.web.lists
          .getByTitle('UATUsers')
          .items
          .filter(`UserId eq ${currentUser.Id} and FeedbackEnabled eq 1`)
          .select('Id')
          .top(1)();
        setFeedbackVisible(matchingItems.length > 0);
      } catch (error) {
        console.warn('Could not check feedback access.', error);
        setFeedbackVisible(false);
      }
    };

    checkFeedbackAccess().catch((error) => {
      console.warn('Feedback access check failed.', error);
    });
  }, [props.sp]);

  React.useEffect(() => {
    const loadCategories = async (): Promise<void> => {
      try {
        const items: Array<{ Title: string; CategoryColor?: string; SortOrder?: number }> = await props.sp.web.lists
          .getByTitle('UATFeedbackCategories')
          .items
          .select('Title', 'CategoryColor', 'SortOrder')
          .orderBy('SortOrder', true)
          .top(5)();

        const cleaned = items
          .map((item) => ({
            name: (item.Title || '').trim(),
            color: normalizeHexColor(item.CategoryColor || ''),
            order: typeof item.SortOrder === 'number' ? item.SortOrder : 999
          }))
          .filter((item) => item.name.length > 0 && !!item.color)
          .sort((left, right) => left.order - right.order)
          .slice(0, 5);

        const source = cleaned.length > 0
          ? cleaned.map((item) => ({ name: item.name, color: item.color as string }))
          : defaultStickyCategories.map((item) => ({ name: item.name, color: item.color }));

        const options: ICategoryOption[] = source.map((item) => ({
          key: item.name,
          text: item.name,
          color: item.color
        }));

        const colorMap: Record<string, string> = source.reduce((accumulator, item) => {
          accumulator[item.name] = item.color;
          return accumulator;
        }, {} as Record<string, string>);

        setCategoryOptions(options);
        setCategoryColorMap(colorMap);
      } catch (error) {
        const fallbackOptions: ICategoryOption[] = defaultStickyCategories.map((item) => ({
          key: item.name,
          text: item.name,
          color: item.color
        }));
        const fallbackColorMap: Record<string, string> = defaultStickyCategories.reduce((accumulator, item) => {
          accumulator[item.name] = item.color;
          return accumulator;
        }, {} as Record<string, string>);

        setCategoryOptions(fallbackOptions);
        setCategoryColorMap(fallbackColorMap);
        console.warn('Could not load UATFeedbackCategories. Using fallback category palette.', error);
      }
    };

    loadCategories().catch((error) => {
      console.warn('Category load failed.', error);
    });
  }, [props.sp]);

  React.useEffect(() => {
    const restoreLastAssignedTo = async (): Promise<void> => {
      const savedValue: string = sessionStorage.getItem(assignedToStorageKey) || '';
      if (!savedValue) {
        return;
      }

      try {
        const escapedValue: string = escapeODataValue(savedValue);
        const users = await props.sp.web.siteUsers
          .filter(`Title eq '${escapedValue}' or Email eq '${escapedValue}'`)
          .select('Id', 'Title', 'Email')();

        if (users.length > 0) {
          const restoredUser = users[0];
          setAssignedToPeople([
            {
              userId: restoredUser.Id,
              id: String(restoredUser.Id),
              text: restoredUser.Title,
              secondaryText: restoredUser.Email
            }
          ]);
        }
      } catch (error) {
        console.warn('Could not restore previous AssignedTo session value.', error);
      }
    };

    restoreLastAssignedTo().catch((error) => {
      console.warn('Restore AssignedTo session flow failed.', error);
    });
  }, [props.sp]);

  const onPaste = (event: React.ClipboardEvent<HTMLDivElement>): void => {
    const clipboardItems: DataTransferItemList = event.clipboardData.items;
    const newFiles: File[] = [];
    const newPreviewUrls: string[] = [];

    for (let i: number = 0; i < clipboardItems.length; i++) {
      const item: DataTransferItem = clipboardItems[i];
      if (item.kind === 'file' && item.type.indexOf('image/') === 0) {
        const pastedFile: File | null = item.getAsFile();
        if (pastedFile) {
          newFiles.push(pastedFile);
          newPreviewUrls.push(URL.createObjectURL(pastedFile));
        }
      }
    }

    if (newFiles.length > 0) {
      event.preventDefault();
      setPastedImages((previous) => previous.concat(newFiles));
      setImagePreviewUrls((previous) => previous.concat(newPreviewUrls));
      setErrorMessage('');
      setSuccessMessage('');
    }
  };

  const removeImage = (indexToRemove: number): void => {
    setPastedImages((previous) => previous.filter((_, index) => index !== indexToRemove));

    setImagePreviewUrls((previous) => {
      const removedUrl: string | undefined = previous[indexToRemove];
      if (removedUrl) {
        URL.revokeObjectURL(removedUrl);
      }
      return previous.filter((_, index) => index !== indexToRemove);
    });
  };

  const clearForm = (): void => {
    imagePreviewUrls.forEach((url) => URL.revokeObjectURL(url));
    setFeedbackText('');
    setPastedImages([]);
    setImagePreviewUrls([]);
    setSelectedCategoryKey(undefined);
    setErrorMessage('');
    setSuccessMessage('');
  };

  const getSafeFileName = (name: string): string => {
    return name.replace(/[^a-zA-Z0-9_.-]/g, '_');
  };

  const searchPeople = async (filterText: string): Promise<IPersonaProps[]> => {
    const normalizedText: string = filterText.trim();
    if (!normalizedText) {
      return [];
    }

    const escapedText: string = escapeODataValue(normalizedText);
    const users = await props.sp.web.siteUsers
      .filter(`startswith(Title, '${escapedText}') or startswith(Email, '${escapedText}')`)
      .select('Id', 'Title', 'Email')
      .top(8)();

    return users.map((user) => ({
      userId: user.Id,
      id: String(user.Id),
      text: user.Title,
      secondaryText: user.Email
    } as IUserPersona));
  };

  const submitFeedback = async (): Promise<void> => {
    setIsSaving(true);
    setErrorMessage('');
    setSuccessMessage('');

    try {
      const now: number = Date.now();
      const pageUrl: string = window.location.href;
      const pageTitle: string = document.title;
      const title: string = feedbackText.trim().length > 0 ? feedbackText.trim() : 'Screenshot Feedback';
      const selectedPerson: IUserPersona | undefined = assignedToPeople[0];

      const itemPayload: Record<string, string | number> = {
        Title: title,
        PageURL: pageUrl,
        PageTitle: pageTitle
      };

      if (selectedCategoryKey) {
        itemPayload.Category = selectedCategoryKey;
      }

      if (selectedPerson) {
        itemPayload.AssignedToId = selectedPerson.userId;
        sessionStorage.setItem(assignedToStorageKey, selectedPerson.secondaryText || selectedPerson.text || '');
      }

      const itemAddResult = await props.sp.web.lists.getByTitle('UATFeedback').items.add(itemPayload);

      for (let i: number = 0; i < pastedImages.length; i++) {
        const currentImage: File = pastedImages[i];
        const originalName: string = currentImage.name && currentImage.name.length > 0
          ? currentImage.name
          : 'pasted-image.png';
        const uniqueName: string = `${now}-${i}-${getSafeFileName(originalName)}`;

        await itemAddResult.item.attachmentFiles.add(uniqueName, currentImage);
      }

      clearForm();
      setSuccessMessage('Feedback submitted successfully.');
    } catch (error) {
      console.error('Failed to submit feedback.', error);
      setErrorMessage('Could not submit feedback. Please try again.');
    } finally {
      setIsSaving(false);
    }
  };

  if (!feedbackVisible) {
    return null as unknown as React.ReactElement;
  }

  return (
    <>
      <button
        type="button"
        title="Open feedback panel"
        aria-label="Open feedback panel"
        onClick={() => {
          if (!isOpen) {
            setSuccessMessage('');
            setErrorMessage('');
          }
          setIsOpen((prev) => !prev);
        }}
        style={{
          position: 'fixed',
          right: 20,
          bottom: 20,
          zIndex: 1000,
          width: 58,
          height: 58,
          borderRadius: '50%',
          border: '1px solid rgba(0, 0, 0, 0.08)',
          backgroundColor: '#ffffff',
          boxShadow: '0 8px 22px rgba(0, 0, 0, 0.22)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: 0,
          cursor: 'pointer'
        }}
      >
        {!isLauncherLogoBroken ? (
          <img
            src={launcherLogoUrl}
            alt="Sovereign logo"
            onError={() => setIsLauncherLogoBroken(true)}
            style={{
              width: 42,
              height: 42,
              objectFit: 'contain',
              display: 'block'
            }}
          />
        ) : (
          <span style={{ fontSize: 14, fontWeight: 700, color: '#005a9e' }}>FB</span>
        )}
      </button>

      <Panel
        isOpen={isOpen}
        onDismiss={() => setIsOpen(false)}
        type={PanelType.custom}
        customWidth="460px"
        headerText="Submit feedback"
        isLightDismiss
        isBlocking={false}
        styles={{
          overlay: {
            backgroundColor: 'transparent'
          },
          header: {
            paddingTop: 16,
            paddingLeft: 18,
            paddingRight: 18
          },
          content: {
            paddingLeft: 18,
            paddingRight: 18,
            paddingTop: 0
          },
          main: {
            width: 'min(460px, calc(100vw - 24px))',
            maxWidth: 'calc(100vw - 24px)',
            minHeight: 0,
            height: 'auto',
            maxHeight: 'calc(100vh - 110px)',
            position: 'fixed',
            right: 12,
            bottom: 84,
            top: 'auto',
            left: 'auto',
            borderRadius: 12,
            backgroundColor: panelBackgroundColor,
            overflow: 'hidden',
            boxShadow: '0 16px 48px rgba(0, 0, 0, 0.38), 0 2px 8px rgba(0, 0, 0, 0.18)'
          },
          contentInner: {
            paddingTop: 0,
            paddingBottom: 14
          }
        }}
      >
        {hasSubmitted ? (
          <MessageBar messageBarType={MessageBarType.success} isMultiline={false}>
            {successMessage}
          </MessageBar>
        ) : (
          <>
            <div onPaste={onPaste}>
              <div style={{ marginBottom: 8 }}>
                <div style={{ marginBottom: 4, fontWeight: 600, fontSize: 12 }}>Assigned to</div>
                <NormalPeoplePicker
                  onResolveSuggestions={(filterText) => searchPeople(filterText)}
                  onEmptyResolveSuggestions={() => Promise.resolve([])}
                  selectedItems={assignedToPeople}
                  onChange={(items) => {
                    const safeItems: IPersonaProps[] = (items || []).filter((item): item is IPersonaProps => !!item);
                    const pickedItems: IUserPersona[] = (safeItems.map((item) => {
                      const typedItem = item as IUserPersona;
                      if (typeof typedItem.userId === 'number') {
                        return typedItem;
                      }

                      const fallbackId = typeof item.id === 'string' ? parseInt(item.id, 10) : NaN;
                      return {
                        ...item,
                        userId: isNaN(fallbackId) ? 0 : fallbackId,
                        id: item.id || ''
                      } as IUserPersona;
                    })).filter((item) => item.userId > 0);
                    setAssignedToPeople(pickedItems.slice(0, 1));
                    if (pickedItems.length > 0) {
                      const selected = pickedItems[0];
                      sessionStorage.setItem(assignedToStorageKey, selected.secondaryText || selected.text || '');
                    } else {
                      sessionStorage.removeItem(assignedToStorageKey);
                    }
                  }}
                  itemLimit={1}
                  disabled={isSaving}
                  inputProps={{
                    placeholder: 'Search person by name or email'
                  }}
                  pickerSuggestionsProps={peoplePickerSuggestionsProps}
                />
              </div>

              <TextField
                label="Your feedback"
                multiline
                autoAdjustHeight
                rows={4}
                value={feedbackText}
                onChange={(_, newValue) => {
                  setFeedbackText(newValue || '');
                  if (successMessage) {
                    setSuccessMessage('');
                  }
                }}
                placeholder="Write your feedback. You can paste screenshots with Ctrl+V."
                disabled={isSaving}
              />

              <div style={{ marginTop: 8 }}>
                <div style={{ marginBottom: 6, fontWeight: 600, fontSize: 12 }}>Category (optional)</div>
                <div
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: 10,
                    flexWrap: 'wrap'
                  }}
                >
                  <div
                    role="radiogroup"
                    aria-label="Category"
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: 0,
                      border: '1px solid rgba(0, 0, 0, 0.12)',
                      backgroundColor: 'rgba(255, 255, 255, 0.55)',
                      overflow: 'hidden'
                    }}
                  >
                    {categoryOptions.map((option) => {
                      const isSelected: boolean = selectedCategoryKey === option.key;

                      return (
                        <button
                          key={option.key}
                          type="button"
                          role="radio"
                          aria-checked={isSelected}
                          aria-label={option.text}
                          title={option.text}
                          disabled={isSaving}
                          onClick={() => {
                            setSelectedCategoryKey(option.key);
                          }}
                          style={{
                            width: 54,
                            height: 28,
                            border: 'none',
                            borderRight: '1px solid rgba(0, 0, 0, 0.08)',
                            backgroundColor: option.color,
                            cursor: isSaving ? 'default' : 'pointer',
                            boxShadow: isSelected ? 'inset 0 0 0 2px #323130' : 'none'
                          }}
                        />
                      );
                    })}
                  </div>

                  <div
                    style={{
                      minWidth: 92,
                      fontSize: 13,
                      color: '#323130',
                      fontWeight: 600
                    }}
                  >
                    {selectedCategoryLabel}
                  </div>
                </div>
              </div>
            </div>

            {imagePreviewUrls.length > 0 && (
              <div style={{ marginTop: 10 }}>
                <div style={{ marginBottom: 6, fontWeight: 600 }}>Screenshots</div>
                <div
                  style={{
                    display: 'grid',
                    gridTemplateColumns: 'repeat(auto-fill, minmax(90px, 1fr))',
                    gap: 8
                  }}
                >
                  {imagePreviewUrls.map((previewUrl, index) => (
                    <div
                      key={previewUrl}
                      style={{
                        position: 'relative',
                        border: '1px solid #e1dfdd',
                        borderRadius: 4,
                        overflow: 'hidden',
                        height: 90
                      }}
                    >
                      <img
                        src={previewUrl}
                        alt={`Pasted screenshot ${index + 1}`}
                        style={{ width: '100%', height: '100%', objectFit: 'cover' }}
                      />
                      <IconButton
                        iconProps={{ iconName: 'Cancel' }}
                        title="Remove image"
                        ariaLabel="Remove image"
                        disabled={isSaving}
                        onClick={() => removeImage(index)}
                        styles={{
                          root: {
                            position: 'absolute',
                            top: -6,
                            right: -6,
                            width: 24,
                            height: 24,
                            borderRadius: '50%',
                            backgroundColor: '#ffffff'
                          },
                          icon: {
                            fontSize: 12
                          }
                        }}
                      />
                    </div>
                  ))}
                </div>
              </div>
            )}

            {errorMessage && (
              <div style={{ color: '#a4262c', marginTop: 10 }}>
                {errorMessage}
              </div>
            )}

            <div style={{ marginTop: 12, display: 'flex', gap: 8, alignItems: 'center' }}>
              <PrimaryButton
                text={isSaving ? 'Submitting...' : 'Submit'}
                onClick={submitFeedback}
                disabled={isSaving}
              />
              <DefaultButton
                text="Clear"
                onClick={clearForm}
                disabled={isSaving}
              />
              <DefaultButton
                text="Close"
                onClick={() => setIsOpen(false)}
                disabled={isSaving}
                styles={{ root: { marginLeft: 'auto' } }}
              />
            </div>

            <div
              style={{
                marginTop: 8,
                fontSize: 11,
                color: '#605e5c',
                whiteSpace: 'nowrap',
                overflow: 'hidden',
                textOverflow: 'ellipsis'
              }}
            >
              StickyNote UAT developed by{' '}
              <a
                href="https://sovereignsp.com"
                target="_blank"
                rel="noopener noreferrer"
                style={{ color: '#005a9e', textDecoration: 'none', fontWeight: 600 }}
              >
                SovereignSP.com
              </a> for SharePoint Hackathon 2026. 
            </div>
          </>
        )}
      </Panel>
    </>
  );
}
