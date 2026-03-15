/**
 * CreateSharePointLists.js
 *
 * Run this script from the browser console while on any page of the target
 * SharePoint site. It will create the two lists required by the Feedback
 * Extension and add all columns to their default views.
 *
 * Lists created:
 *   - UATFeedback  : stores submitted feedback items
 *   - UATUsers     : controls which users can see the feedback button
 *   - UATFeedbackCategories : defines category names and sticky-note colors
 */
(async () => {
  const webUrl = _spPageContextInfo.webAbsoluteUrl;
  console.log('Target site:', webUrl);

  const ctxRes = await fetch(`${webUrl}/_api/contextinfo`, {
    method: 'POST',
    headers: { 'Accept': 'application/json;odata=verbose' }
  });
  const digest = (await ctxRes.json()).d.GetContextWebInformation.FormDigestValue;

  const headers = {
    'Accept': 'application/json;odata=verbose',
    'Content-Type': 'application/json;odata=verbose',
    'X-RequestDigest': digest
  };

  async function createList(title, description) {
    const res = await fetch(`${webUrl}/_api/web/lists`, {
      method: 'POST',
      headers,
      body: JSON.stringify({
        __metadata: { type: 'SP.List' },
        BaseTemplate: 100,
        Title: title,
        Description: description
      })
    });
    const data = await res.json();
    if (data.error) throw new Error(`List "${title}": ${data.error.message.value}`);
    console.log(`✓ List "${title}" created`);
  }

  async function addField(listTitle, schemaXml) {
    const res = await fetch(
      `${webUrl}/_api/web/lists/getbytitle('${listTitle}')/fields/createFieldAsXml`,
      {
        method: 'POST',
        headers,
        body: JSON.stringify({
          parameters: {
            __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
            SchemaXml: schemaXml,
            Options: 8 // AddFieldInternalNameHint
          }
        })
      }
    );
    const data = await res.json();
    if (data.error) throw new Error(`Field on "${listTitle}": ${data.error.message.value}`);
    const name = schemaXml.match(/StaticName="([^"]+)"/)?.[1];
    console.log(`  ✓ Field "${name}" added`);
  }

  async function addFieldsToDefaultView(listTitle, fieldNames) {
    const viewRes = await fetch(
      `${webUrl}/_api/web/lists/getbytitle('${listTitle}')/defaultview?$select=Id`,
      { headers: { 'Accept': 'application/json;odata=verbose' } }
    );
    const viewData = await viewRes.json();
    if (viewData.error) throw new Error(`Default view for "${listTitle}": ${viewData.error.message.value}`);
    const viewId = viewData.d.Id;

    for (const fieldName of fieldNames) {
      const res = await fetch(
        `${webUrl}/_api/web/lists/getbytitle('${listTitle}')/views('${viewId}')/viewfields/addviewfield('${fieldName}')`,
        { method: 'POST', headers }
      );
      const data = await res.json();
      if (data.error) throw new Error(`Adding "${fieldName}" to view of "${listTitle}": ${data.error.message.value}`);
      console.log(`  ✓ "${fieldName}" added to default view`);
    }
  }

  async function addListItem(listTitle, values) {
    const res = await fetch(
      `${webUrl}/_api/web/lists/getbytitle('${listTitle}')/items`,
      {
        method: 'POST',
        headers,
        body: JSON.stringify({
          __metadata: { type: 'SP.Data.GenericListItem' },
          ...values
        })
      }
    );

    const data = await res.json();
    if (data.error) throw new Error(`Insert item in "${listTitle}": ${data.error.message.value}`);
  }

  try {
    // ── UATFeedback ──────────────────────────────────────────────────
    // Stores feedback submitted by users through the feedback panel.
    await createList('UATFeedback', 'Feedback items submitted via the StickyNote UAT extension.');
    await addField('UATFeedback',
      '<Field Type="Text" DisplayName="PageURL" StaticName="PageURL" Name="PageURL" MaxLength="255" />');
    await addField('UATFeedback',
      '<Field Type="Text" DisplayName="PageTitle" StaticName="PageTitle" Name="PageTitle" MaxLength="255" />');
    await addField('UATFeedback',
      '<Field Type="Text" DisplayName="Category" StaticName="Category" Name="Category" MaxLength="80" />');
    await addField('UATFeedback',
      '<Field Type="User" DisplayName="AssignedTo" StaticName="AssignedTo" Name="AssignedTo" UserSelectionMode="0" List="UserInfo" ShowField="ImnName" />');
    await addFieldsToDefaultView('UATFeedback', ['PageURL', 'PageTitle', 'Category', 'AssignedTo']);

    // ── UATUsers ─────────────────────────────────────────────────────
    // Controls which users can see the feedback button.
    // Add a user and set FeedbackEnabled = Yes to grant access.
    await createList('UATUsers', 'Controls which users can see the StickyNote UAT button.');
    await addField('UATUsers',
      '<Field Type="User" DisplayName="UserId" StaticName="UserId" Name="UserId" UserSelectionMode="0" List="UserInfo" ShowField="ImnName" />');
    await addField('UATUsers',
      '<Field Type="Boolean" DisplayName="FeedbackEnabled" StaticName="FeedbackEnabled" Name="FeedbackEnabled"><Default>0</Default></Field>');
    await addFieldsToDefaultView('UATUsers', ['UserId', 'FeedbackEnabled']);

    // ── UATFeedbackCategories ───────────────────────────────────────
    // Defines up to 5 category labels and sticky-note colors.
    await createList('UATFeedbackCategories', 'Defines category names and sticky-note colors for StickyNote UAT.');
    await addField('UATFeedbackCategories',
      '<Field Type="Text" DisplayName="CategoryColor" StaticName="CategoryColor" Name="CategoryColor" MaxLength="7" />');
    await addField('UATFeedbackCategories',
      '<Field Type="Number" DisplayName="SortOrder" StaticName="SortOrder" Name="SortOrder" Min="0" Decimals="0"><Default>0</Default></Field>');
    await addFieldsToDefaultView('UATFeedbackCategories', ['CategoryColor', 'SortOrder']);

    await addListItem('UATFeedbackCategories', { Title: 'General', CategoryColor: '#FFF59D', SortOrder: 1 });
    await addListItem('UATFeedbackCategories', { Title: 'Issue', CategoryColor: '#FFCCBC', SortOrder: 2 });
    await addListItem('UATFeedbackCategories', { Title: 'Question', CategoryColor: '#BBDEFB', SortOrder: 3 });
    await addListItem('UATFeedbackCategories', { Title: 'Idea', CategoryColor: '#C8E6C9', SortOrder: 4 });
    await addListItem('UATFeedbackCategories', { Title: 'Blocked', CategoryColor: '#E1BEE7', SortOrder: 5 });

    console.log('');
    console.log('✓ All done! All lists and views are ready.');
    console.log('→ Add users to UATUsers and set FeedbackEnabled = Yes to grant access.');
  } catch (err) {
    console.error('✗ Error:', err.message);
  }
})();
