import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import styles from './FeaturedSplitCard.module.scss';
import type { IFeaturedSplitCardProps } from './IFeaturedSplitCardProps';

export default class FeaturedSplitCard extends React.Component<IFeaturedSplitCardProps, {}> {
  public render(): React.ReactElement<IFeaturedSplitCardProps> {
    const {
      leftTag,
      leftTitle,
      leftDescription,
      imageUrl,
      rightTag,
      rightTitle,
      rightDescription,
      imageAltText,
      hasTeamsContext
    } = this.props;

    return (
      <section className={`${styles.featuredSplitCard} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.card}>
          {/* Columna Izquierda */}
          <div className={styles.leftColumn}>
            {leftTag && <p className={styles.tag}>{leftTag}</p>}
            {leftTitle && <h2 className={styles.leftTitle}>{leftTitle}</h2>}
            {leftDescription && <p className={styles.leftDescription}>{leftDescription}</p>}
          </div>

          {/* Imagen Central */}
          <div className={styles.imageColumn}>
            {imageUrl ? (
              <img src={imageUrl} alt={leftTag || imageAltText} />
            ) : (
              <div className={styles.imagePlaceholder}>
                <Icon iconName="Photo2" />
              </div>
            )}
          </div>

          {/* Columna Derecha */}
          <div className={styles.rightColumn}>
            {rightTag && <p className={styles.tag}>{rightTag}</p>}
            {rightTitle && <h3 className={styles.rightTitle}>{rightTitle}</h3>}
            {rightDescription && <p className={styles.rightDescription}>{rightDescription}</p>}
          </div>
        </div>
      </section>
    );
  }
}