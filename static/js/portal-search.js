function bindPortalSearch(input, onInput, onSubmit = onInput) {
    const form = input.form;
    const clearButton = form.querySelector('.portal-search-clear');

    function update() {
        clearButton.hidden = input.value.length === 0;
        onInput();
    }

    input.addEventListener('input', update);
    form.addEventListener('submit', (event) => {
        event.preventDefault();
        onSubmit();
    });
    clearButton.addEventListener('click', () => {
        input.value = '';
        clearButton.hidden = true;
        input.focus();
        onSubmit();
    });

    clearButton.hidden = input.value.length === 0;
    return clearButton;
}
