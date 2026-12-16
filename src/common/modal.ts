import { Components } from "gd-sprest-bs";

/**
 * Modal
 */
export class Modal {
    private static _modal: Components.IModal = null;
    private static _onCloseEvent: Function = null;

    // Modal Body
    private static _elBody: HTMLElement = null;
    static get BodyElement(): HTMLElement { return this._elBody; }

    // Modal Footer
    private static _elFooter: HTMLElement = null;
    static get FooterElement(): HTMLElement { return this._elFooter; }

    // Modal Header
    private static _elHeader: HTMLElement = null;
    static get HeaderElement(): HTMLElement { return this._elHeader; }

    // Modal Header
    private static _elHeaderTitle: HTMLElement = null;
    static get HeaderTitleElement(): HTMLElement { return this._elHeaderTitle; }

    // Hides the footer if it's empty
    private static _hideEmptyFooter: boolean = true;
    static get HideEmptyFooter(): boolean { return this._hideEmptyFooter; }

    // Hides the header if it's empty
    private static _hideEmptyHeader: boolean = false;
    static get HideEmptyHeader(): boolean { return this._hideEmptyHeader; }

    // Constructor
    constructor() {
        // Render the canvas
        Modal.render();
    }

    // Clears the canvas form
    static clear() {
        // Clear the header, body and footer
        this.setHeader("");
        this.setBody("");
        this.setFooter("");

        // Set the default properties
        this.setAutoClose(false);
        this.setBackdrop(true);
        this.setCloseButtonVisibility(true);
        this.setCloseEvent(null);
        this.setHideEmptyFooter(true);
        this.setHideEmptyHeader(false);
        this.setFocus(false);
        this.setIsCentered(true);
        this.setKeyboard(true);
        this.setScrollable(false);
        this.setType(Components.ModalTypes.Large);

        // Ensure the header, body and footer are visible
        this._elBody.classList.remove("d-none");
        this._elFooter.classList.remove("d-none");
        this._elHeader.classList.remove("d-none");
    }

    // Hides the modal
    static hide() {
        // Hide the modal
        this._modal.hide();

        // Call the close event
        this._onCloseEvent ? this._onCloseEvent() : null;
    }

    // Renders the canvas
    private static render() {
        // Create the element
        let el = document.createElement("div");
        el.id = "core-modal";

        // Ensure the body exists
        if (document.body) {
            // Append the element
            document.body.appendChild(el);
        } else {
            // Create an event
            window.addEventListener("load", () => {
                // Append the element
                document.body.appendChild(el);
            });
        }

        // Render the modal
        this._modal = Components.Modal({
            el,
            type: Components.ModalTypes.Large,
            options: {
                autoClose: false,
                backdrop: true,
                centered: true,
                keyboard: true
            },
            onRenderBody: el => { this._elBody = el; },
            onRenderFooter: el => { this._elFooter = el; },
            onRenderHeader: el => {
                this._elHeader = el.querySelector(".modal-header");
                this._elHeaderTitle = el.querySelector(".modal-title");
            },
            onClose: () => {
                // Call the close event
                this._onCloseEvent ? this._onCloseEvent() : null;
            }
        });
    }

    // Sets the auto close flag
    static setAutoClose(value: boolean) { this._modal.setAutoClose(value); }

    // Sets the backdrop option
    static setBackdrop(value: boolean) { this._modal.setBackdrop(value); }

    // Sets the body
    static setBody(content) {
        // Clear the body
        while (this._elBody.firstChild) { this._elBody.removeChild(this._elBody.firstChild); }

        // See if content exists
        if (content) {
            // See if this is text
            if (typeof (content) == "string") {
                // Set the html
                this._elBody.innerHTML = content;
            } else {
                // Append the element
                this._elBody.appendChild(content);
            }
        }
    }

    // Sets the close button visibility
    static setCloseButtonVisibility(showFl: boolean) { this._modal.setCloseButtonVisibility(showFl); }

    // Sets the close event
    static setCloseEvent(event) {
        // Set the event in its own thread
        setTimeout(() => { this._onCloseEvent = event; }, 10);
    }

    // Sets the flag to hide the empty footer
    static setHideEmptyFooter(value: boolean) { this._hideEmptyFooter = value; }

    // Sets the flag to hide the empty header
    static setHideEmptyHeader(value: boolean) { this._hideEmptyHeader = value; }

    // Sets the focus option
    static setFocus(value: boolean) { this._modal.setFocus(value); }

    // Sets the footer
    static setFooter(content) {
        // Clear the body
        while (this._elFooter.firstChild) { this._elFooter.removeChild(this._elFooter.firstChild); }

        // See if content exists
        if (content) {
            // See if this is text
            if (typeof (content) == "string") {
                // Set the html
                this._elFooter.innerHTML = content;
            } else {
                // Append the element
                this._elFooter.appendChild(content);
            }
        }
    }

    // Sets the header
    static setHeader(content) {
        // Clear the body
        while (this._elHeaderTitle.firstChild) { this._elHeaderTitle.removeChild(this._elHeaderTitle.firstChild); }

        // See if content exists
        if (content) {
            // See if this is text
            if (typeof (content) == "string") {
                // Set the html
                this._elHeaderTitle.innerHTML = content;
            } else {
                // Append the element
                this._elHeaderTitle.appendChild(content);
            }
        }
    }

    // Sets the center option
    static setIsCentered(value: boolean) { this._modal.setIsCentered(value); }

    // Sets the keyboard option
    static setKeyboard(value: boolean) { this._modal.setKeyboard(value); }

    // Sets the scrollable option
    static setScrollable(value: boolean) { this._modal.setScrollable(value); }

    // Sets the modal type
    static setType(type) { this._modal.setType(type); }

    // Shows the modal
    static show() {
        // See if we are hiding the header
        if (this.HideEmptyHeader && this.HeaderElement.innerText.trim().length == 0) {
            // Hide the header
            this.HeaderElement.classList.add("d-none");
        }

        // See if we are hiding the footer
        if (this.HideEmptyFooter && this.FooterElement.innerText.trim().length == 0) {
            // Hide the footer
            this.FooterElement.classList.add("d-none");
        }

        // Show the modal
        this._modal.show();
    }
}

// Create an instance of the modal
new Modal();