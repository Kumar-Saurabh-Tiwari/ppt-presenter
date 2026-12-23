import { ChangeDetectorRef, Component, ElementRef, HostListener, ViewChild } from '@angular/core';
import { init } from 'pptx-preview';
import JSZip from 'jszip';

type PptxPreviewer = ReturnType<typeof init>;

@Component({
  selector: 'app-root',
  templateUrl: './app.html',
  styleUrl: './app.scss',
  imports: [],
})
export class App {
  @ViewChild('pptContainer') pptContainer?: ElementRef<HTMLDivElement>;
  @ViewChild('presenterShell') presenterShell?: ElementRef<HTMLElement>;

  fileName = '';
  isLoaded = false;
  isLoading = false;
  error = '';
  currentSlide = 1;
  slideCount = 0;
  zoom = 100;
  slideTexts: string[] = [];
  showTextFallback = true;
  private previewer?: PptxPreviewer;

  constructor(private readonly changeDetector: ChangeDetectorRef) {}

  async onFileSelected(event: Event): Promise<void> {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;

    if (!/\.pptx$/i.test(file.name)) {
      this.error = 'Please choose a .pptx presentation file.';
      return;
    }

    this.error = '';
    this.isLoading = true;
    this.fileName = file.name;

    try {
      await new Promise((resolve) => setTimeout(resolve));
      await this.renderFile(await file.arrayBuffer());
    } catch (cause) {
      console.error('Presentation preview failed', cause);
      this.isLoaded = false;
      this.error =
        'This presentation could not be previewed. The file may use features unsupported by the in-browser viewer.';
      this.changeDetector.detectChanges();
    } finally {
      this.isLoading = false;
      input.value = '';
    }
  }

  private async renderFile(buffer: ArrayBuffer): Promise<void> {
    this.isLoaded = true;
    this.changeDetector.detectChanges();
    if (!this.pptContainer) throw new Error('Viewer not ready');
    this.previewer?.destroy();
    this.pptContainer.nativeElement.replaceChildren();
    this.slideTexts = await this.extractSlideTexts(buffer);

    const width = 960;
    const height = 540;
    this.previewer = init(this.pptContainer.nativeElement, {
      width,
      height,
      mode: 'slide',
    });
    await this.previewer.preview(buffer);
    this.slideCount = this.previewer.slideCount;
    if (this.slideCount < 1) {
      throw new Error('No slides were returned by the preview library');
    }
    this.currentSlide = 1;
  }

  private async extractSlideTexts(buffer: ArrayBuffer): Promise<string[]> {
    const zip = await JSZip.loadAsync(buffer);
    const slideFiles = Object.keys(zip.files)
      .filter((path) => /^ppt\/slides\/slide\d+\.xml$/i.test(path))
      .sort((a, b) => {
        const slideNumber = (path: string) => Number(path.match(/slide(\d+)\.xml$/i)?.[1] ?? 0);
        return slideNumber(a) - slideNumber(b);
      });

    const slides: string[] = [];
    for (const path of slideFiles) {
      const xml = await zip.file(path)?.async('text');
      if (!xml) {
        slides.push('');
        continue;
      }

      const document = new DOMParser().parseFromString(xml, 'application/xml');
      const texts = Array.from(document.getElementsByTagNameNS('*', 't'))
        .map((node) => node.textContent?.trim() ?? '')
        .filter(Boolean);
      slides.push(texts.join('\n'));
    }
    return slides;
  }

  previous(): void {
    if (!this.previewer || this.currentSlide <= 1) return;
    this.previewer.renderPreSlide();
    this.currentSlide = Math.max(1, this.currentSlide - 1);
  }

  next(): void {
    if (!this.previewer || this.currentSlide >= this.slideCount) return;
    this.previewer.renderNextSlide();
    this.currentSlide = Math.min(this.slideCount, this.currentSlide + 1);
  }

  goToSlide(slide: number): void {
    if (!this.previewer || slide < 1 || slide > this.slideCount) return;
    this.previewer.renderSingleSlide(slide - 1);
    this.currentSlide = slide;
  }

  changeZoom(delta: number): void {
    this.zoom = Math.min(150, Math.max(50, this.zoom + delta));
  }

  async toggleFullscreen(): Promise<void> {
    if (document.fullscreenElement) {
      await document.exitFullscreen();
      return;
    }
    await this.presenterShell?.nativeElement.requestFullscreen();
  }

  @HostListener('document:keydown', ['$event'])
  onKeydown(event: KeyboardEvent): void {
    if (!this.isLoaded) return;
    if (event.key === 'ArrowRight' || event.key === 'PageDown' || event.key === ' ') {
      event.preventDefault();
      this.next();
    } else if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
      event.preventDefault();
      this.previous();
    } else if (event.key === 'Home') {
      this.goToSlide(1);
    } else if (event.key === 'End') {
      this.goToSlide(this.slideCount);
    } else if (event.key.toLowerCase() === 'f') {
      void this.toggleFullscreen();
    }
  }
}
