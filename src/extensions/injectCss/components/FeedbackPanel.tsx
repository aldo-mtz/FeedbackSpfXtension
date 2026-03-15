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

export interface IFeedbackPanelProps {
  sp: SPFI;
}

const launcherLogoUrl: string = 'https://ausej.sharepoint.com/sites/TestingAldo/SiteAssets/sovereignlogo_s.png';
const assignedToStorageKey: string = 'spfx.feedback.assignedTo';

interface IUserPersona extends IPersonaProps {
  userId: number;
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
  const [pastedImages, setPastedImages] = React.useState<File[]>([]);
  const [imagePreviewUrls, setImagePreviewUrls] = React.useState<string[]>([]);
  const [feedbackVisible, setFeedbackVisible] = React.useState<boolean>(false);
  const hasSubmitted: boolean = successMessage.length > 0;
  const escapeODataValue = (value: string): string => value.replace(/'/g, "''");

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
        <img
          src={launcherLogoUrl}
          alt="Sovereign logo"
          style={{
            width: 42,
            height: 42,
            objectFit: 'contain',
            display: 'block'
          }}
        />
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
            overflow: 'hidden',
            boxShadow: '0 16px 40px rgba(0, 0, 0, 0.22)'
          },
          contentInner: {
            paddingBottom: 20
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
              <div style={{ marginBottom: 10 }}>
                <div style={{ marginBottom: 6, fontWeight: 600, fontSize: 12 }}>Assigned to</div>
                <NormalPeoplePicker
                  onResolveSuggestions={(filterText) => searchPeople(filterText)}
                  onEmptyResolveSuggestions={() => Promise.resolve([])}
                  selectedItems={assignedToPeople}
                  onChange={(items) => {
                    const pickedItems: IUserPersona[] = ((items || []).map((item) => {
                      const typedItem = item as IUserPersona;
                      if (typeof typedItem.userId === 'number') {
                        return typedItem;
                      }

                      const fallbackId = typeof item.id === 'string' ? parseInt(item.id, 10) : NaN;
                      return {
                        ...item,
                        userId: isNaN(fallbackId) ? 0 : fallbackId,
                        id: item.id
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
                rows={5}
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
            </div>

            {imagePreviewUrls.length > 0 && (
              <div style={{ marginTop: 12 }}>
                <div style={{ marginBottom: 8, fontWeight: 600 }}>Screenshots</div>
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
              <div style={{ color: '#a4262c', marginTop: 12 }}>
                {errorMessage}
              </div>
            )}

            <div style={{ marginTop: 16, display: 'flex', gap: 8, alignItems: 'center' }}>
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
          </>
        )}
      </Panel>
    </>
  );
}
